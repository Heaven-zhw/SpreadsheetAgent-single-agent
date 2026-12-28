import os
import json
import requests
import traceback
import tempfile
import re
import time
import shutil
from pathlib import Path


class ScreenshotServiceUnavailable(RuntimeError):
    """External screenshot transport failed; do not treat this as model evidence."""


_archived_images = {}


def archive_image_observations(data):
    """Store duplicate trace images once; never change the in-memory model input."""
    directory = os.getenv('SPREADSHEET_TRACE_IMAGE_STORE')
    if not directory:
        return data
    if isinstance(data, list):
        return [archive_image_observations(item) for item in data]
    if not isinstance(data, dict):
        return data
    image = data.get('image_url')
    url = image.get('url', '') if isinstance(image, dict) else ''
    if data.get('type') == 'image_url' and url.startswith(('data:image/png;base64,', 'data:image/jpeg;base64,')):
        import base64
        import hashlib
        import io
        from pathlib import Path
        from PIL import Image
        digest = hashlib.sha256(url.encode()).hexdigest()
        cache_key = (directory, digest)
        if cache_key not in _archived_images:
            folder = Path(directory).resolve()
            folder.mkdir(parents=True, exist_ok=True)
            content = base64.b64decode(url.split(',', 1)[1])
            is_png = url.startswith('data:image/png;')
            target = folder / (digest + ('.png' if is_png else '.jpg'))
            if not target.exists():
                if is_png:
                    # Lossless compression is for disk artifacts only. The model
                    # still receives the original uncompressed transport PNG.
                    with Image.open(io.BytesIO(content)) as pixels:
                        encoded = io.BytesIO()
                        pixels.save(encoded, format='PNG', compress_level=6)
                        content = encoded.getvalue()
                with tempfile.NamedTemporaryFile(dir=folder, delete=False) as stream:
                    temporary = stream.name
                    stream.write(content)
                os.replace(temporary, target)
            _archived_images[cache_key] = str(target)
        return dict(data, image_url=dict(image, url=_archived_images[cache_key], storage='local_artifact'))
    return {key: archive_image_observations(value) for key, value in data.items()}


def save_json_atomic(data, path):
    """Replace a JSON file only after its complete contents reach disk."""
    path = os.fspath(path)
    os.makedirs(os.path.dirname(os.path.abspath(path)), exist_ok=True)
    temporary = None
    try:
        with tempfile.NamedTemporaryFile(mode='w', encoding='utf-8',
                                         dir=os.path.dirname(os.path.abspath(path)),
                                         suffix='.tmp', delete=False) as stream:
            temporary = stream.name
            json.dump(archive_image_observations(data), stream, ensure_ascii=False, indent=2)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temporary, path)
    finally:
        if temporary and os.path.exists(temporary):
            os.unlink(temporary)


def load_checkpoints(out_dir, dataset):
    """Load legacy final results, then override them with per-task checkpoints."""
    results = {}
    legacy = os.path.join(out_dir, f'{dataset}.jsonl')
    if os.path.isfile(legacy):
        with open(legacy, encoding='utf-8') as stream:
            for line in stream:
                try:
                    result = json.loads(line)
                    if isinstance(result, dict) and 'id' in result:
                        results[str(result['id'])] = result
                except ValueError:
                    print(f'Ignoring invalid legacy result in {legacy}')
    directory = os.path.join(out_dir, 'checkpoints', dataset)
    if os.path.isdir(directory):
        for name in os.listdir(directory):
            if not name.endswith('.json'):
                continue
            path = os.path.join(directory, name)
            try:
                with open(path, encoding='utf-8') as stream:
                    result = json.load(stream)
                if not isinstance(result, dict) or str(result.get('id')) + '.json' != name:
                    raise ValueError('Checkpoint task ID does not match filename')
                results[str(result['id'])] = result
            except (OSError, ValueError) as error:
                # Do not fall back to an older result when its latest checkpoint is bad.
                results.pop(name[:-5], None)
                print(f'Ignoring invalid checkpoint {path}: {error}')
    return results


def save_checkpoint(result, out_dir, dataset, task_id):
    save_json_atomic(result, os.path.join(out_dir, 'checkpoints', dataset,
                                        f'{task_id}.json'))

def load_jsonl(path):
    if path.endswith('.json'):
        with open(path, 'r') as f:
            return json.load(f)
    elif path.endswith('.jsonl'):
        with open(path, 'r') as f:
            return [json.loads(line) for line in f.readlines()]
    else:
        raise ValueError(f"Unsupported file format: {path}")

def save_jsonl(data, path):
    if path.endswith('.json'):
        with open(path, 'w') as f:
            json.dump(archive_image_observations(data), f, ensure_ascii=False, indent=4)
    elif path.endswith('.jsonl'):
        with open(path, 'w') as f:
            for item in data:
                f.write(json.dumps(archive_image_observations(item), ensure_ascii=False) + '\n')
    else:
        raise ValueError(f"Unsupported path: {path}")

python_tool = {
    "type": "function",
    "function": {
        "name": "execute_python",
        "description": "When you send a message containing Python code to python, it will be executed in a stateful Jupyter notebook environment. python will respond with the output of the execution or time out after 60.0 seconds. The drive at '/mnt/data' can be used to save and persist user files. Internet access for this session is disabled.",
        "parameters": {
            "type": "object",
            "properties": {
                "code": {
                    "type": "string",
                    "description": "The Python code to execute",
                }
            },
            "required": ["code", "question"]
        },
    }
}

python_tool['function']['parameters']['properties']['question'] = {
    'type': 'string', 'description': 'The immediate task-related information or operation needed.'}
python_tool['function']['description'] = (
    'Execute Python in a stateful Docker/Jupyter session. Best for exact cell values and '
    'coordinates, searching large or regular tables, inspecting merged ranges/styles, '
    'filtering, counting, numerical reasoning and editing/saving Excel. Use openpyxl for '
    'irregular headers or layout-sensitive edits; do not assume the first row is a header. '
    'Print the relevant observations/results. question states the local goal; code performs it. '
    'Visual appearance may require an image. Do not print the entire large workbook.')

def python_execution_failed(output):
    return bool('Traceback' in output or re.search(r'(?m)^\s*[\w.]*(?:Error|Exception):', output)
                or '[Execution timed out' in output)


def concise_python_output(output, limit=1400):
    """Keep user-code frames AND final exception; do not bury them in library frames."""
    text = re.sub(r'\x1b\[[0-9;]*m', '', str(output))
    text = '\n'.join(line for line in text.splitlines() if line.strip())
    if len(text) <= limit:
        return text
    head = limit // 2 if python_execution_failed(text) else limit // 3
    return (text[:head] + '\n[Middle omitted; full output in trace.]\n' + text[-(limit-head):])


def execute_python(arguments, **kwargs):
    try:
        arguments = json.loads(arguments) if isinstance(arguments, str) else arguments
        question = arguments['question']
        client = kwargs.get('client', None)
        if not client:
            raise ValueError("Client is required to execute Python code.")
        code = arguments['code']
        mode = kwargs.get('grounding_mode', 'off')
        if mode != 'off':
            from .sheet_ground import inject_grounding, collect_bindings
            code = inject_grounding(code, mode, kwargs.get('bindings'))
        exec_result = client.execute(code)
        if mode != 'off':
            exec_result = collect_bindings(exec_result, kwargs.get('events', []), 'exploration')
            from .ecv import collect_binding_access
            exec_result = collect_binding_access(exec_result, kwargs.get('events', []), 'exploration')
    except Exception as e:
        exec_result = traceback.format_exc()
    raw_result = str(exec_result)
    failed = python_execution_failed(raw_result)
    if failed:
        # Return library API facts with errors, never repair/replace model code.
        import inspect
        import difflib
        from openpyxl.worksheet.worksheet import Worksheet
        from openpyxl.workbook.workbook import Workbook
        for cls in (Worksheet, Workbook):
            methods = re.findall(rf'{cls.__name__}\.([\w]+)\(\)|'
                                 rf"'{cls.__name__}' object has no attribute '([\w]+)'", raw_result)
            for match in methods[-1:]:
                name = next(part for part in match if part)
                candidates = [name] if hasattr(cls, name) else difflib.get_close_matches(name, dir(cls), n=1)
                for candidate in candidates:
                    try:
                        raw_result += f'\nAPI reference: {cls.__name__}.{candidate}{inspect.signature(getattr(cls, candidate))}\n'
                    except (ValueError, TypeError):
                        pass
    limit = 1400 if failed else 6000
    observation = concise_python_output(raw_result, limit) if failed else raw_result
    if not failed and len(raw_result) > limit:
        observation = (raw_result[:limit // 3] + '\n[Middle omitted from model observation; full output in trace. '
                       'Request a smaller range if needed.]\n' + raw_result[-2 * limit // 3:])
    return dict(role='tool', content=json.dumps(
        dict(question=arguments.get('question') if isinstance(arguments, dict) else None,
             observation=observation, status='error' if failed else 'ok',
             abbreviated=len(raw_result) > limit), ensure_ascii=False), raw_output=raw_result)

convert_excel_to_image_tool = {
    "type": "function",
    "function": {
        "name": "convert_excel_to_image",
        "description": "Extracts an image from a specified spreadsheet file.",
        "parameters": {
            "type": "object",
            "properties": {
                "path": {
                    "type": "string",
                    "description": "The file path to the Excel file."
                },
                "sheet_name": {
                    "type": "string",
                    "description": "The name of the sheet from which to extract the image."
                },
                "range": {
                    "type": "string",
                    "description": "The cell range to search for the image (e.g., 'A1:D20'). Use to limit extraction to a specific area. Images smaller than 8192×16384 pixels are supported, so keep the range within reasonable bounds."
                }
            },
            "required": ["path", "sheet_name", "range"]
        }
    }
}

def get_excel_image(path, sheet_name, _range=None, url='127.0.0.1:8007'):
    base = url if url.startswith(('http://', 'https://')) else f'http://{url}'
    endpoint = base.rstrip('/') + '/excel2img'
    # excel2img concatenates sheet + range without escaping apostrophes. Supply
    # the qualified Excel reference ourselves; the input workbook is untouched.
    export_range = _range
    if _range and '!' not in _range:
        export_range = "'" + sheet_name.replace("'", "''") + "'!" + _range
    # Reopen the upload for each attempt. Never retry a consumed file stream.
    # Ignore proxy environment variables for this explicitly configured tool service.
    with requests.Session() as session:
        session.trust_env = False
        for attempt in range(3):
            try:
                with open(path, 'rb') as stream:
                    resp = session.post(endpoint, files=dict(file=stream),
                                        data=dict(page=sheet_name, _range=export_range), timeout=(5, 90))
                if resp.status_code in (502, 503, 504):
                    raise requests.ConnectionError(f'Screenshot HTTP {resp.status_code}: {resp.text[:500]}')
                if not resp.ok:
                    # A bad sheet/range or Excel export error belongs to this action.
                    return dict(error=f'Screenshot HTTP {resp.status_code}: {resp.text[:2000]}',
                                error_kind='render_error')
                try:
                    payload = resp.json()
                except ValueError as error:
                    raise ScreenshotServiceUnavailable(f'{endpoint} returned invalid JSON') from error
                if not isinstance(payload, dict):
                    raise ScreenshotServiceUnavailable(f'{endpoint} returned a non-object response')
                if not payload.get('error') and not payload.get('image_base64'):
                    raise ScreenshotServiceUnavailable(f'{endpoint} returned no image_base64 field')
                return payload
            except (requests.ConnectionError, requests.Timeout) as error:
                if attempt == 2:
                    raise ScreenshotServiceUnavailable(
                        f'Screenshot service unavailable at {endpoint} after 3 attempts: {error}. '
                        'Restore the configured screenshot service; then resume this run.') from error
                time.sleep(attempt + 1)

# Get the repository directory
repo_dir = os.path.abspath(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

def stage_workbook(source, folder):
    """Copy only a workbook, never its sibling answers, structures or other cases."""
    source, folder = Path(source), Path(folder)
    folder.mkdir(parents=True, exist_ok=True)
    # The executor may run under a different UID.
    folder.chmod(0o755)
    target = folder / source.name
    shutil.copy2(source, target)
    target.chmod(0o644)
    return target


def resolve_tool_path(path, mount_dir):
    """Resolve only an explicitly mounted input/output path."""
    from pathlib import Path
    for host, container in sorted(mount_dir.items(), key=lambda item: -len(item[1])):
        prefix = container.rstrip('/')
        if path == prefix or path.startswith(prefix + '/'):
            root = Path(host).resolve()
            resolved = (root / path[len(prefix):].lstrip('/')).resolve()
            if not resolved.is_relative_to(root):
                raise ValueError('Path escapes its mounted directory')
            return str(resolved)
    raise ValueError(f'Path is outside mounted directories: {path}')


read_excel_region_tool = {
    'type': 'function', 'function': {
        'name': 'read_excel_region',
        'description': 'Read exact cell coordinates and values in a selected Excel region. '
                       'Use first for locating task evidence, headers and records without writing code. '
                       'At most 400 cells per rectangular call, including blanks (rows times columns). '
                       'Use suggested chunks after a size error; use Python for full-table searches/aggregates.',
        'parameters': {'type': 'object', 'properties': {
            'question': {'type': 'string', 'description': 'Immediate information needed for the user task.'},
            'path': {'type': 'string', 'description': 'Mounted input workbook path.'},
            'sheet_name': {'type': 'string', 'description': 'Exact worksheet name.'},
            'range': {'type': 'string', 'description': 'Excel cell range, such as A1:F20.'}},
            'required': ['question', 'path', 'sheet_name', 'range'], 'additionalProperties': False}}}


probe_region_tool = {
    'type': 'function', 'function': {
        'name': 'probe_region',
        'description': 'Inspect workbook structure without returning a cell matrix. Use when the task has '
                       'multi-level or repeated headers, totals, aggregation, ranking, comparison, or an '
                       'unclear data boundary. If the lookup fails, inspect cells in Python.',
        'parameters': {'type': 'object', 'properties': {
            'question': {'type': 'string', 'description': 'Task-related structural question.'},
            'path': {'type': 'string', 'description': 'Mounted workbook path.'},
            'sheet_name': {'type': 'string', 'description': 'Exact worksheet name.'},
            'query': {'type': 'string', 'description': 'Labels, metrics or groups to locate.'},
            'range': {'type': 'string', 'description': 'Optional bounded area to inspect.'}},
            'required': ['question', 'path', 'sheet_name', 'query'], 'additionalProperties': False}}}


resolve_binding_tool = {
    'type': 'function', 'function': {
        'name': 'resolve_binding',
        'description': 'After probe_region, copy one vertical header_path per column. For comparison or '
                       'multiple metrics use additional_paths. On ambiguity inspect candidates or use Python.',
        'parameters': {'type': 'object', 'properties': {
            'question': {'type': 'string', 'description': 'Task-related binding question.'},
            'path': {'type': 'string', 'description': 'Mounted workbook path.'},
            'sheet_name': {'type': 'string', 'description': 'Exact worksheet name.'},
            'header_path': {'type': 'array', 'items': {'type': 'string'},
                            'description': 'One column, from ancestor to leaf, e.g. ["2024", "Revenue"].'},
            'additional_paths': {'type': 'array', 'maxItems': 7,
                                 'items': {'type': 'array', 'items': {'type': 'string'}},
                                 'description': 'Other columns, e.g. [["2024","Cost"],["2023","Revenue"]].'},
            'scope': {'type': 'string', 'enum': ['all_records', 'visible_range']},
            'range': {'type': 'string', 'description': 'Optional bounded header area.'},
            'exclude_labels': {'type': 'array', 'items': {'type': 'string'},
                               'description': 'Exact labels to exclude.'}},
            'required': ['question', 'path', 'sheet_name', 'header_path'],
            'additionalProperties': False}}}


select_binding_tool = {
    'type': 'function', 'function': {
        'name': 'select_binding',
        'description': 'Select one candidate binding returned by probe_region. Pass only its candidate_id. '
                       'The selected declaration is registered as a binding_id and preserves Excel row numbers '
                       'and aligned records. If candidates are empty or ambiguous, use Python instead.',
        'parameters': {'type': 'object', 'properties': {
            'question': {'type': 'string', 'description': 'Task-related binding selection question.'},
            'path': {'type': 'string', 'description': 'Mounted workbook path.'},
            'sheet_name': {'type': 'string', 'description': 'Exact worksheet name.'},
            'candidate_id': {'type': 'string', 'description': 'One candidate_id returned by probe_region.'},
            'candidate_ids': {'type': 'array', 'items': {'type': 'string'}, 'maxItems': 7,
                              'description': 'One or more candidate IDs returned by probe_region.'}},
            'required': ['question', 'path', 'sheet_name'],
            'additionalProperties': False}}}


def probe_region(arguments, **kwargs):
    from .region_probe import probe_workbook
    arguments = json.loads(arguments) if isinstance(arguments, str) else arguments
    path = resolve_tool_path(arguments['path'], kwargs['mount_dir'])
    result = probe_workbook(path, arguments['sheet_name'], arguments.get('query', ''), arguments.get('range'))
    if kwargs.get('grounding_mode', 'off') == 'candidate':
        from .region_probe import candidate_bindings
        candidate_list = candidate_bindings(
            path, arguments['sheet_name'], arguments.get('query', ''), arguments.get('range'))
        registry = kwargs.get('candidate_registry')
        compact = []
        for candidate in candidate_list:
            candidate = dict(candidate, path=arguments['path'], candidate_mode=True)
            if isinstance(registry, dict):
                registry[candidate['candidate_id']] = candidate
            compact.append({key: candidate.get(key) for key in
                            ('candidate_id', 'sheet', 'header_cell', 'header_path', 'data_range',
                             'record_count', 'first_row', 'last_row', 'score')})
        result['candidate_bindings'] = compact
        result.pop('header_candidates', None)
    if kwargs.get('grounding_mode', 'off') != 'off':
        result['requires_binding'] = bool(result['merged_ranges'] or result['repeated_headers']
                                          or result['summary_rows'])
    result.update(question=arguments['question'][:240], path=arguments['path'])
    return dict(role='tool', content=json.dumps(result, ensure_ascii=False, default=str))


def resolve_binding(arguments, **kwargs):
    from openpyxl import load_workbook
    from .region_probe import resolve_binding_from_sheet
    arguments = json.loads(arguments) if isinstance(arguments, str) else arguments
    path = resolve_tool_path(arguments['path'], kwargs['mount_dir'])
    extra = arguments.get('additional_paths', [])
    if not isinstance(extra, list) or len(extra) > 7:
        raise ValueError('Provide up to seven additional header paths.')
    paths = [arguments['header_path'], *extra]
    if not all(isinstance(p, list) and p and all(isinstance(v, str) and v.strip() for v in p)
               for p in paths):
        raise ValueError('Each path must be a list of labels for one column.')
    if kwargs.get('grounding_mode') == 'header' and (
            any(len(p) != 1 for p in paths) or arguments.get('exclude_labels')):
        raise ValueError('header mode takes a single label without exclusions.')
    results = []
    book = load_workbook(path, data_only=False)
    try:
        sheet = book[arguments['sheet_name']]
        for labels in paths:
            binding = resolve_binding_from_sheet(sheet, labels, arguments.get('scope', 'all_records'),
                                                 arguments.get('range'), arguments.get('exclude_labels'))
            binding.pop('coordinates')
            binding['path'] = arguments['path']
            binding['python'] = f"values = context.values({binding['binding_id']!r})"
            results.append(binding)
    finally:
        book.close()
    # Register the batch only after every path has resolved uniquely.
    result = results[0] if not extra else dict(bindings=results)
    result['question'] = arguments['question'][:240]
    return dict(role='tool', content=json.dumps(result, ensure_ascii=False, default=str))


def select_binding(arguments, **kwargs):
    """Resolve a candidate by ID without allowing the model to invent coordinates."""
    arguments = json.loads(arguments) if isinstance(arguments, str) else arguments
    if kwargs.get('grounding_mode') != 'candidate':
        raise ValueError('select_binding is available only in candidate grounding mode.')
    ids = arguments.get('candidate_ids') or ([] if not arguments.get('candidate_id')
                                             else [arguments['candidate_id']])
    if not isinstance(ids, list) or not ids or len(ids) > 7:
        raise ValueError('Provide one to seven candidate_ids returned by probe_region.')
    registry = kwargs.get('candidate_registry') or {}
    selected = []
    for candidate_id in ids:
        candidate = registry.get(candidate_id)
        if not candidate:
            raise ValueError(f'candidate_id_invalid: {candidate_id}')
        if not candidate.get('data_range') or not candidate.get('coordinates'):
            raise ValueError(f'candidate_unavailable: {candidate_id}')
        binding = dict(candidate)
        binding['binding_id'] = f"{binding['sheet']}!{binding['header_cell']}"
        binding['scope'] = 'all_records'
        binding['requested_range'] = None
        binding['exclude_labels'] = []
        binding['python'] = f"values = context.values({binding['binding_id']!r})"
        selected.append(binding)
    payload = dict(question=arguments['question'][:240],
                   candidate_ids=[item['candidate_id'] for item in selected],
                   binding_ids=[item['binding_id'] for item in selected])
    return dict(role='tool', content=json.dumps(payload, ensure_ascii=False, default=str))


def read_excel_region(arguments, **kwargs):
    """Read exact cells with optional bounded local hints."""
    from openpyxl import load_workbook
    from openpyxl.utils.cell import range_boundaries, get_column_letter
    arguments = json.loads(arguments) if isinstance(arguments, str) else arguments
    path = resolve_tool_path(arguments['path'], kwargs['mount_dir'])
    try:
        left, top, right, bottom = range_boundaries(arguments['range'])
    except ValueError as error:
        raise ValueError('Specify ONE bounded rectangular range such as A1:F20; '
                         'comma-separated ranges require separate calls or Python') from error
    if None in (left, top, right, bottom) or min(left, top) < 1 or right < left or bottom < top:
        raise ValueError('Specify a bounded cell range such as A1:F20')
    if right > 16384 or bottom > 1048576:
        raise ValueError('Range is outside Excel worksheet bounds')
    book = load_workbook(path, data_only=False)
    try:
        if arguments['sheet_name'] not in book.sheetnames:
            raise ValueError('Unknown worksheet ' + repr(arguments['sheet_name'])
                             + '; available sheet_names: ' + json.dumps(book.sheetnames, ensure_ascii=False))
        sheet = book[arguments['sheet_name']]
        # Reading past a sheet's used dimensions only adds blank cells. Bound the
        # work by the actual sheet rather than rejecting a harmless larger range.
        right, bottom = min(right, sheet.max_column), min(bottom, sheet.max_row)
        area = max(0, right - left + 1) * max(0, bottom - top + 1)
        if area > 400:
            chunk_right = min(right, left + 399)
            chunk_rows = max(1, 400 // (chunk_right - left + 1))
            chunk_bottom = min(bottom, top + chunk_rows - 1)
            first_chunk = f'{get_column_letter(left)}{top}:{get_column_letter(chunk_right)}{chunk_bottom}'
            next_chunk = (f'{get_column_letter(left)}{chunk_bottom + 1}:'
                          f'{get_column_letter(chunk_right)}{min(bottom, chunk_bottom + chunk_rows)}'
                          if chunk_bottom < bottom else
                          f'{get_column_letter(chunk_right + 1)}{top}:'
                          f'{get_column_letter(min(right, chunk_right + 400))}{top}')
            raise ValueError(json.dumps(dict(error='Read at most 400 cells per call',
                requested_range=arguments['range'], cells_within_used_bounds=area, max_cells=400,
                suggested_first_range=first_chunk, suggested_next_range=next_chunk,
                note='No cells returned. Chunks are partial, not the whole requested region. '
                     'Continue only as needed; use Python to search/aggregate the full data.'), ensure_ascii=False))
        cells = {} if right < left or bottom < top else {cell.coordinate: cell.value for row in sheet.iter_rows(
            min_row=top, max_row=bottom, min_col=left, max_col=right)
            for cell in row if cell.value is not None}
        merges = [str(area) for area in sheet.merged_cells.ranges
                  if area.min_col <= right and area.max_col >= left
                  and area.min_row <= bottom and area.max_row >= top]
        merge_anchors = []
        for merged_range in merges:
            merge_left, merge_top, _, _ = range_boundaries(merged_range)
            anchor = sheet.cell(merge_top, merge_left)
            merge_anchors.append(dict(merged_range=merged_range, anchor_coordinate=anchor.coordinate,
                                      anchor_value=anchor.value,
                                      anchor_in_returned_range=left <= merge_left <= right
                                      and top <= merge_top <= bottom))
        columns = [get_column_letter(col) for col in range(left, right + 1)] if right >= left else []
        rows = [[row, *[cells.get(f'{col}{row}') for col in columns]]
                for row in range(top, bottom + 1)
                if any(f'{col}{row}' in cells for col in columns)]
        result = dict(question=arguments['question'], sheet=sheet.title, range=arguments['range'],
                      path=arguments['path'], requested_range=arguments['range'],
                      returned_range=(f'{get_column_letter(left)}{top}:{get_column_letter(right)}{bottom}'
                                      if area else None),
                      clipped_to_used_bounds=right != range_boundaries(arguments['range'])[2]
                                             or bottom != range_boundaries(arguments['range'])[3],
                      coverage_note='All cells in returned_range are represented; omitted rows are blank. '
                                    'No nonblank cells beyond the used bounds were omitted.',
                      columns=['Excel row', *columns], rows=rows, merged_ranges=merges,
                      merge_anchors=merge_anchors,
                      note='Each row starts with its Excel row number. Columns are Excel letters, NOT data headers. '
                           'null/omitted rows are blank. Formulas are shown as formulas.')
        if kwargs.get('grounding_mode', 'off') != 'off' and rows:
            # Detect duplicate labels even when the separate local probe ablation is off.
            seen = set()
            repeated = []
            for value in rows[0][1:]:
                if isinstance(value, str) and value.strip():
                    label = value.strip().casefold()
                    if label in seen:
                        repeated.append(value[:48])
                    seen.add(label)
            if repeated:
                result['repeated_headers'] = repeated[:6]
        if (kwargs.get('enable_region_probe') or kwargs.get('grounding_mode', 'off') != 'off') and area:
            from .region_probe import region_probe
            hints = region_probe(sheet, (left, top, right, bottom), merge_anchors)
            if hints:
                result['region_probe'] = hints
        return dict(role='tool', content=json.dumps(result, ensure_ascii=False, default=str, separators=(',', ':')),
                    raw_output=json.dumps(dict(cells=cells), ensure_ascii=False, default=str))
    finally:
        book.close()


def convert_excel_to_image(arguments, **kwargs):
    import base64
    import io
    from PIL import Image
    arguments = json.loads(arguments) if isinstance(arguments, str) else arguments
    source = {key: arguments[key] for key in ('question', 'path', 'sheet_name', 'range')}
    path = resolve_tool_path(arguments['path'], kwargs['mount_dir'])
    response = get_excel_image(path, arguments['sheet_name'], arguments['range'],
                               url=kwargs.get('excel2image_url', '127.0.0.1:8007'))
    if response.get('error') or not response.get('image_base64'):
        raise RuntimeError(response.get('error', 'Screenshot returned no image'))
    # Some Excel-export PNG containers trigger the current model server's image
    # decoder. Re-encode RGB pixels losslessly; keep the real cells/layout intact.
    with Image.open(io.BytesIO(base64.b64decode(response['image_base64']))) as screenshot:
        normalized = io.BytesIO()
        pixels = screenshot.convert('RGB')
        original_size = pixels.size
        # The served vision processor fails on some narrow Excel PNGs (e.g.
        # 298x85). White padding fixes that without scaling/changing source pixels.
        padded_size = tuple(((max(512, dimension) + 31) // 32) * 32 for dimension in pixels.size)
        if pixels.size != padded_size:
            canvas = Image.new('RGB', padded_size, 'white')
            canvas.paste(pixels, (0, 0))
            pixels = canvas
        # Some compressed PNG streams still fail in the served vision decoder.
        # Uncompressed PNG keeps every pixel and works with the same tool history.
        pixels.save(normalized, format='PNG', compress_level=0)
    source.update(original_pixels=list(original_size), sent_pixels=list(pixels.size),
                  padding='Original image at top-left; remaining white area is padding, not Excel cells.')
    encoded_image = base64.b64encode(normalized.getvalue()).decode('ascii')
    # The loop first acknowledges ALL tool calls, then appends this user image.
    # This avoids unsupported image blocks in tool messages and invalid tool_call_id roles.
    return dict(role='tool', content=json.dumps(dict(source, observation='Image follows.'),
                                                ensure_ascii=False),
                image_message=dict(role='user', content=[
                    dict(type='text', text='Tool image observation: ' + json.dumps(source, ensure_ascii=False)),
                    dict(type='image_url', image_url=dict(
                        url='data:image/png;base64,' + encoded_image))]))


convert_excel_to_latex_tool = {
    "type": "function",
    "function": {
        "name": "convert_excel_to_latex",
        "description": "Converts an Excel file to a LaTeX file.",
        "parameters": {
            "type": "object",
            "properties": {
                "path": {
                    "type": "string",
                    "description": "The file path to the Excel file."
                },
                "sheet_name": {
                    "type": "string",
                    "description": "The name of the sheet from which to extract the image."
                },
                "range": {
                    "type": "string",
                    "description": "The cell range to convert to LaTeX. Use to limit conversion to a specific area."
                }
            },
            "required": ["path", "sheet_name", "range"]
        }
    }
}

from .excel2tex import convert_excel_to_latex as convert_excel_to_latex_func

def convert_excel_to_latex(arguments, **kwargs):
    arguments = json.loads(arguments) if isinstance(arguments, str) else arguments
    source = {key: arguments[key] for key in ('question', 'path', 'sheet_name', 'range')}
    path = resolve_tool_path(arguments['path'], kwargs['mount_dir'])
    latex = convert_excel_to_latex_func(path=path, sheet_name=arguments['sheet_name'],
                                       _range=arguments['range'])
    if isinstance(latex, dict) and latex.get('error'):
        raise RuntimeError(latex['error'])
    if isinstance(latex, str) and latex.startswith('Error converting Excel to LaTeX:'):
        raise RuntimeError(latex)
    return dict(role='tool', content=json.dumps(dict(source, latex=latex,
        value_mode='cached_values; formula source is not included; missing formula caches may appear blank',
        layout_note='Preserves selected grid order and merge spans. No colors/fonts. Grid lines are generated, '
                    'not a reconstruction of original Excel borders. Include merged header anchors in the range.'),
        ensure_ascii=False))


for schema in (convert_excel_to_image_tool, convert_excel_to_latex_tool):
    schema['function']['parameters']['properties']['question'] = {
        'type': 'string', 'description': 'The immediate question to investigate in this region.'}
    schema['function']['parameters']['required'].append('question')

convert_excel_to_image_tool['function']['description'] = (
    'Return a real screenshot of a small Excel region directly to this agent. Best for '
    'visually grouped or repeated record blocks, multi-level headers, merged cells, '
    'indentation, colors and formatting-dependent questions. Supply a focused question '
    'and a range selected from prior observations. Use Python for exact values and '
    'large-table computation; an image alone does not provide reliable bulk arithmetic. '
    'Required before submission for visual formatting questions and complex selected merged regions. '
    'Read the returned image, state the observation and use it in the next action. '
    'No separate model interprets the image.')
convert_excel_to_latex_tool['function']['description'] = (
    'Return a small Excel region as LaTeX text directly to this agent. Best for text-based '
    'inspection of row/column alignment, spanning headers, merged cells and supported '
    'grouping in hierarchical tables. Required when a relevant selected region contains merged cells. '
    'Useful when header relationships are '
    'ambiguous in a flat value dump. It is not a complete visual rendering: use screenshots '
    'for colors/fonts and Python for exact coordinates, types, formula source and computation. '
    'Values are cached formula results, not formula text. Generated grid lines do not represent '
    'the original Excel borders. Include the top-left anchors of relevant merged headers. The question '
    'records the local goal; this converter does not answer it or call another model.')


vision_question_answer_tool = {
    "type": "function",
    "function": {
        "name": "vision_question_answer",
        "description": "You can analyze a selected range of cells in a spreadsheet using vision capabilities. When asking, focus on small, well-defined questions and describe all relevant details — don't just hand over your entire task to the tool.",
        "parameters": {
            "type": "object",
            "properties": {
                "path": {
                    "type": "string",
                    "description": "The file path to the spreadsheet containing the image."
                },
                "sheet_name": {
                    "type": "string",
                    "description": "The name of the sheet from which to extract the image."
                },
                "range": {
                    "type": "string",
                    "description": "Optional. The cell range to search for the image (e.g., 'A1:D20'). Use to limit extraction to a specific area. Images smaller than 8192×16384 pixels are supported, so keep the range within reasonable bounds."
                },
                "question": {
                    "type": "string",
                    "description": "The question to answer about the specified range of cells."
                }
            },
            "required": ["path", "sheet_name", "range", "question"]
        }
    }
}

def vision_question_answer(arguments, **kwargs):

    vision_url = kwargs.get('vision_url', None)
    if not vision_url:
        return dict(role='tool', content="Vision URL is required to answer the question.")
    
    model_params = kwargs.get('model_params', None)
    if not model_params:
        return dict(role='tool', content="Model parameters are required to answer the question.")
    
    mount_dir = kwargs.get('mount_dir', None)
    if not mount_dir:
        return dict(role='tool', content="mount_dir is required to extract image.")

    try:
        arguments = json.loads(arguments)

        path = arguments['path']
        for k, v in mount_dir.items():
            path = path.replace(v, k)

        resp = get_excel_image(
            path=path,
            sheet_name=arguments['sheet_name'],
            _range=arguments.get('range', None),
        )
        
        messages = [{
            "role": "user",
            "content": [
                {
                    "type": "image_url",
                    "image_url": {
                        "url": f"data:image/png;base64,{resp['image_base64']}"
                    },
                },
                {
                    "type": "text",
                    "text": arguments['question']
                }
            ]
        }]
        resp = model_resp(vision_url, messages, model_params=model_params)
        
        content = resp['message']['content']
        return dict(role='tool', content=content)
    except:
        return dict(role='tool', content=traceback.format_exc())

latex_question_answer_tool = {
    "type": "function",
    "function": {
        "name": "latex_question_answer",
        "description": "You can analyze a selected range of cells in a spreadsheet using latex capabilities. When asking, focus on small, well-defined questions and describe all relevant details — don't just hand over your entire task to the tool.",
        "parameters": {
            "type": "object",
            "properties": {
                "path": {
                    "type": "string",
                    "description": "The file path to the Excel file."
                },
                "sheet_name": {
                    "type": "string",
                    "description": "The name of the sheet from which to extract the latex."
                },
                "range": {
                    "type": "string",
                    "description": "Optional. The cell range to search for the latex (e.g., 'A1:D20'). Use to limit extraction to a specific area."
                },
                "question": {
                    "type": "string",
                    "description": "The question to answer about the specified range of cells."
                }
            },
            "required": ["path", "sheet_name", "range", "question"]
        }
    }
}

def latex_question_answer(arguments, **kwargs):

    latex_url = kwargs.get('latex_url', None)
    if not latex_url:
        return dict(role='tool', content="Latex URL is required to answer the question.")
    
    model_params = kwargs.get('model_params', None)
    if not model_params:
        return dict(role='tool', content="Model parameters are required to answer the question.")
    
    mount_dir = kwargs.get('mount_dir', None)
    if not mount_dir:
        return dict(role='tool', content="mount_dir is required to extract image.")

    try:
        if not isinstance(arguments, dict):
            arguments = json.loads(arguments)

        path = arguments['path']
        for k, v in mount_dir.items():
            path = path.replace(v, k)

        resp = convert_excel_to_latex_func(
            path=path,
            sheet_name=arguments['sheet_name'],
            _range=arguments.get('range', None),
        )
        
        messages = [{
            "role": "user",
            "content": resp + '\n\n' + arguments['question']
        }]
        resp = model_resp(latex_url, messages, model_params=model_params)
        
        content = resp['message']['content']
        return dict(role='tool', content=content)
    except:
        return dict(role='tool', content=traceback.format_exc())

def api_base_url(url):
    base = url if url.startswith(('http://', 'https://')) else f'http://{url}'
    base = base.rstrip('/')
    return base if base.endswith('/v1') else base + '/v1'


def resolve_model_name(model_name=None):
    return model_name or os.getenv('SPREADSHEET_MODEL_NAME') or os.getenv('MODEL_NAME', 'Qwen3.5-2B')


def api_headers(api_key=None):
    key = api_key if api_key is not None else os.getenv('API_KEY')
    return {'Authorization': f'Bearer {key}'} if key and key.lower() not in ('none', 'null') else {}


def recover_qwen_tool_calls(message, tools):
    """Adapt complete Qwen tool markup missed by the server's reasoning/parser pair.

    Parse explicit, closed calls only; never infer an answer/action from prose.
    The caller must reject length-truncated responses before using this adapter.
    """
    from uuid import uuid4
    if message.get('tool_calls'):
        return message, None
    schemas = {tool['function']['name']: tool['function']['parameters'] for tool in tools}
    pattern = r'<tool_call>\s*<function=(\w+)>\s*(.*?)</function>\s*</tool_call>'
    parameter_pattern = r'<parameter=(\w+)>\n?(.*?)\n?</parameter>'
    for field in ('content', 'reasoning'):
        value = message.get(field) or ''
        matches = list(re.finditer(pattern, value, re.S))
        if not matches:
            continue
        calls = []
        for match in matches:
            name, body = match.groups()
            if name not in schemas:
                raise ValueError(f'Unknown tool in Qwen markup: {name}')
            parameters = list(re.finditer(parameter_pattern, body, re.S))
            arguments = {parameter[1]: parameter[2] for parameter in parameters}
            if len(arguments) != len(parameters) or re.sub(parameter_pattern, '', body, flags=re.S).strip():
                raise ValueError('Malformed Qwen tool parameters')
            schema = schemas[name]
            # Missing/extra arguments are an invalid TOOL CALL, not a fatal
            # transport failure. The loop validates it and lets the model correct it.
            calls.append(dict(id='qwen_' + uuid4().hex, type='function',
                              function=dict(name=name, arguments=json.dumps(arguments, ensure_ascii=False))))
        normalized = dict(message, tool_calls=calls)
        if field == 'content':
            normalized['content'] = re.sub(pattern, '', value, flags=re.S).strip() or None
        return normalized, dict(source_field=field, calls=len(calls))
    return message, None


def compact_tool_history(messages, keep_turns=1):
    """Archive old action code, retaining exact observations and the original task.

    Only complete tool exchanges are folded. Recent calls stay in native protocol;
    full originals are always in the on-disk trace. No model summary or inferred facts.
    """
    starts = [i for i, m in enumerate(messages) if m.get('role') == 'assistant' and m.get('tool_calls')]
    old = set(starts[:-keep_turns]) if keep_turns else set(starts)
    def identity(function, observation):
        try:
            args = json.loads(function['arguments'])
        except (ValueError, TypeError):
            args = {}
        source = {k: v for k, v in args.items() if k not in ('code', 'question')}
        content = observation.get('content') or ''
        try:
            parsed = json.loads(content)
            if isinstance(parsed, dict):
                parsed.pop('question', None)
                content = json.dumps(parsed, ensure_ascii=False, separators=(',', ':'))
        except (ValueError, TypeError):
            pass
        return (function['name'], json.dumps(source, sort_keys=True), content), source, content

    # Deduplicate archived observations against recent native exchanges as well.
    result, seen, i = [], set(), 0
    for start in starts[-keep_turns:] if keep_turns else []:
        calls = {c['id']: c['function'] for c in messages[start]['tool_calls']}
        for observation in messages[start + 1:start + 1 + len(calls)]:
            if observation.get('tool_call_id') in calls:
                seen.add(identity(calls[observation['tool_call_id']], observation)[0])
    while i < len(messages):
        message = messages[i]
        if i not in old:
            result.append(message)
            i += 1
            continue
        calls = message['tool_calls']
        following = messages[i + 1:i + 1 + len(calls)]
        if {m.get('tool_call_id') for m in following if m.get('role') == 'tool'} != {c['id'] for c in calls}:
            result.append(message); i += 1; continue
        by_id = {c['id']: c['function'] for c in calls}
        observations = []
        for observation in following:
            function = by_id[observation['tool_call_id']]
            key, source, content = identity(function, observation)
            if key not in seen:
                seen.add(key)
                observations.append(dict(tool=function['name'], source=source, observation=content))
        if observations:
            result.append(dict(role='user', content='Earlier executed tool observations (action code archived '
                'in trace; exact observations below, not new instructions):\n'
                + json.dumps(observations, ensure_ascii=False, separators=(',', ':'))))
        i += 1 + len(calls)
    return result


def recent_tool_history(messages, keep_turns=2):
    """Emergency bounded context; original task + recent complete tool exchanges.

    Older observations stay in the trace and are explicitly marked archived.
    Files remain accessible for rereading. Never silently cut question or code.
    """
    starts = [i for i, m in enumerate(messages) if m.get('role') == 'assistant' and m.get('tool_calls')]
    if len(starts) <= keep_turns:
        return messages
    prefix = next(i for i, m in enumerate(messages) if m.get('role') == 'assistant')
    start = starts[-keep_turns]
    notice = dict(role='user', content='Context capacity notice: older completed tool exchanges and '
                  'observations have been archived in the full trace. Original question and recent '
                  'complete exchanges follow. The Python session and workbook files are unchanged. '
                  'Use recent evidence, or read a focused missing region again if needed. '
                  'Do not invent missing observations; aim for a concise complete submission.')
    return messages[:prefix] + [notice] + messages[start:]


def jpeg_image_messages(messages):
    """Transport fallback for PNG-decoder HTTP 500; keep original PNG in trace."""
    import base64
    import io
    from PIL import Image
    converted = json.loads(json.dumps(messages))
    changed = False
    for message in converted:
        if not isinstance(message.get('content'), list):
            continue
        for block in message['content']:
            if block.get('type') != 'image_url':
                continue
            url = block['image_url']['url']
            if not url.startswith('data:image/png;base64,'):
                continue
            with Image.open(io.BytesIO(base64.b64decode(url.split(',', 1)[1]))) as image:
                encoded = io.BytesIO()
                image.convert('RGB').save(encoded, format='JPEG', quality=95, subsampling=0)
            block['image_url']['url'] = 'data:image/jpeg;base64,' + base64.b64encode(encoded.getvalue()).decode()
            changed = True
    return converted if changed else None


def model_resp(url, messages, tools=None, model_params=None, api_key=None):
    # Keep full responses (including reasoning) in the trace. Send only the
    # conversation protocol back: task, public content, tool calls and observations.
    # Replaying verbose private reasoning on every tool step exhausts an 8K server.
    request_messages = [{key: value for key, value in message.items()
                         if key in ('role', 'content', 'tool_calls', 'tool_call_id', 'name')}
                        for message in messages if not message.get('_request_excluded')]
    parameters = dict(messages=request_messages,
                      model=resolve_model_name(),
                      max_tokens=4096, temperature=0, top_p=1,
                      chat_template_kwargs={'enable_thinking': False})
    parameters.update(model_params or {})
    if tools:
        parameters.update(tools=tools)
        parameters.setdefault('tool_choice', 'auto')
    # The current vLLM service has an 8192-token TOTAL context. Count the actual
    # chat template (including tool schemas/images); never truncate task/history.
    tokenizer_payload = {key: parameters[key] for key in
                         ('model', 'messages', 'tools', 'chat_template_kwargs') if key in parameters}
    tokenizer_payload['add_generation_prompt'] = True
    tokenized = requests.post(api_base_url(url).removesuffix('/v1') + '/tokenize',
                              headers=api_headers(api_key), json=tokenizer_payload, timeout=(10, 30))
    tokenized.raise_for_status()
    token_info = tokenized.json()
    original_count = token_info['count']
    history_policy = 'full'
    # Reserve room for a complete action. Fold old completed code exchanges only;
    # keep original task, exact observations, image messages and recent native calls.
    if token_info['count'] > token_info['max_model_len'] - min(parameters['max_tokens'], 2048) - 32:
        compacted = compact_tool_history(request_messages)
        if compacted != request_messages:
            history_policy = 'exact_observations'
            parameters['messages'] = compacted
            tokenizer_payload['messages'] = compacted
            tokenized = requests.post(api_base_url(url).removesuffix('/v1') + '/tokenize',
                                      headers=api_headers(api_key), json=tokenizer_payload, timeout=(10, 30))
            tokenized.raise_for_status()
            token_info = tokenized.json()
    if tools and token_info['count'] > token_info['max_model_len'] - min(parameters['max_tokens'], 2048) - 32:
        recent = recent_tool_history(request_messages)
        if recent != request_messages:
            parameters['messages'] = recent
            tokenizer_payload['messages'] = recent
            tokenized = requests.post(api_base_url(url).removesuffix('/v1') + '/tokenize',
                                      headers=api_headers(api_key), json=tokenizer_payload, timeout=(10, 30))
            tokenized.raise_for_status()
            token_info = tokenized.json()
            history_policy = 'original_task_and_latest_2_tool_exchanges'
    remaining = token_info['max_model_len'] - token_info['count'] - 32
    if remaining < 128:
        raise RuntimeError(f'Context exhausted: {token_info["count"]} input tokens, '
                           f'{token_info["max_model_len"]} total context; history policy={history_policy}')
    requested_tokens = parameters['max_tokens']
    parameters['max_tokens'] = min(requested_tokens, remaining)
    image_transport = 'original'
    # Retry connection/timeouts and transient server failures, never hide HTTP 400/401.
    for attempt in range(3):
        try:
            response = requests.post(api_base_url(url) + '/chat/completions',
                                     headers=api_headers(api_key), json=parameters, timeout=(10, 180))
            response.raise_for_status()
            payload = response.json()
            if not payload.get('choices'):
                raise RuntimeError(f'Model response has no choices: {payload}')
            choice = payload['choices'][0]
            choice['request_budget'] = dict(input_tokens=token_info['count'],
                                            original_input_tokens=original_count,
                                            history_compacted=parameters['messages'] != request_messages,
                                            history_policy=history_policy,
                                            image_transport=image_transport,
                                            context_limit=token_info['max_model_len'],
                                            requested_output_tokens=requested_tokens,
                                            effective_output_tokens=parameters['max_tokens'])
            choice['usage'] = payload.get('usage')
            return choice
        except (requests.ConnectionError, requests.Timeout):
            if attempt == 2:
                raise
        except requests.HTTPError as error:
            if error.response.status_code == 500 and image_transport == 'original' and attempt < 2:
                fallback = jpeg_image_messages(parameters['messages'])
                if fallback is not None:
                    parameters['messages'] = fallback
                    image_transport = 'JPEG quality95 subsampling0 after PNG HTTP500'
                    tokenizer_payload['messages'] = fallback
                    tokenized = requests.post(api_base_url(url).removesuffix('/v1') + '/tokenize',
                                              headers=api_headers(api_key), json=tokenizer_payload, timeout=(10, 30))
                    tokenized.raise_for_status()
                    token_info = tokenized.json()
                    remaining = token_info['max_model_len'] - token_info['count'] - 32
                    if remaining < 128:
                        raise RuntimeError('Context exhausted after image transport fallback')
                    parameters['max_tokens'] = min(requested_tokens, remaining)
                    continue
            if error.response.status_code not in (429, 500, 502, 503, 504) or attempt == 2:
                raise RuntimeError(f'Model HTTP {response.status_code}: {response.text[:2000]}') from error


def tool_call_resp(
    url, 
    tools, 
    messages, 
    turn_num=20, 
    break_condition=lambda x: False,
    model_params=None,
    **kwargs
):
    for _ in range(turn_num):
        resp = model_resp(url, messages, tools, model_params=model_params)

        if not resp:
            break
            
        messages.append(resp['message'])

        if resp['finish_reason'] != 'tool_calls':
            break
        
        for tool_call in resp['message']['tool_calls']:
            func = globals()[tool_call['function']['name']]

            if func:
                message = func(
                    tool_call['function']['arguments'], 
                    model_params=model_params, 
                    **kwargs
                )
                message['tool_call_id'] = tool_call['id']
            else:
                message = dict(
                    role='tool', 
                    tool_call_id=tool_call['id'], 
                    content=f"Unknown tool: {tool_call['function']['name']}"
                )
            messages.append(message)

        if break_condition(resp):
            break

    return messages
