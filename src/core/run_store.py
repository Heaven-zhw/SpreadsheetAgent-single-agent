"""Compact on-disk experiment records; never mutate the live model conversation."""
import base64
from collections import Counter
import hashlib
import io
import json
import os
from pathlib import Path
import tempfile
import traceback
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from zoneinfo import ZoneInfo

from tqdm import tqdm


LOG_POLICY = dict(version=2, table_preview_chars=2000, user_feedback_chars=2000,
                  text_chars=4000, head_fraction=0.75, final_solution='full',
                  errors='full', model_input='unchanged', system_prompt='config.json')


def clip(text, limit=4000):
    if len(text) <= limit:
        return text
    notice = f'\n[日志预览：原长度 {len(text)} 字符，中间已省略]\n'
    remaining = limit - len(notice)
    head = remaining * 3 // 4
    return text[:head] + notice + text[-(remaining - head):]


def user_prompt(text, first=False):
    # Both task prompts place output constraints AFTER the workbook preview.
    marker = 'Workbook overview (partial raw cells'
    start = text.find(marker)
    if start >= 0:
        start = text.find('\n', start) + 1
        ends = [i for boundary in ('\n\nInstruction type:', '\n\nUse tools to obtain')
                if (i := text.find(boundary, start)) >= 0]
        if ends:
            end = min(ends)
            return text[:start] + clip(text[start:end], 2000) + text[end:]
    # Unknown first-prompt templates are preserved rather than losing the task.
    return text if first else clip(text, 2000)


def _fields(value):
    if isinstance(value, str):
        return clip(value)
    if isinstance(value, list):
        return [_fields(v) for v in value]
    if isinstance(value, dict):
        return {k: _fields(v) for k, v in value.items()}
    return value


def tool_text(text):
    """Keep JSON arguments/observations parseable, with explicit preview fields."""
    if not isinstance(text, str):
        return _fields(text)
    if len(text) <= 4000:
        return text
    try:
        value = json.loads(text)
    except ValueError:
        return clip(text)
    if not isinstance(value, dict):
        return json.dumps(dict(log_preview=clip(text), original_chars=len(text)), ensure_ascii=False)
    compact = _fields(value)
    # A large cell grid can contain thousands of short strings; bound the grid
    # as a whole while retaining coordinates and request metadata separately.
    if len(json.dumps(compact, ensure_ascii=False)) > 6000:
        metadata = {k: compact[k] for k in ('question', 'path', 'sheet', 'sheet_name', 'range',
                    'requested_range', 'returned_range', 'observation_id', 'status') if k in compact}
        compact = dict(metadata, log_preview=clip(text), original_chars=len(text))
    return json.dumps(compact, ensure_ascii=False)


def _image(block, out_dir, save_images):
    info = dict(block.get('image_url') or {})
    url = info.get('url', '')
    if not isinstance(url, str):
        return dict(type='image_url', image_url=dict(saved=False))
    if not url.startswith('data:'):
        return dict(block) if save_images else dict(type='image_url', image_url=dict(saved=False))
    header, payload = url.split(',', 1)
    pixels = base64.b64decode(payload)
    digest = hashlib.sha256(pixels).hexdigest()
    if not save_images:
        return dict(type='image_url', image_url=dict(saved=False, sha256=digest))
    extension = '.jpg' if 'jpeg' in header else '.png'
    relative = Path('images') / (digest + extension)
    target = Path(out_dir) / relative
    if not target.exists():
        target.parent.mkdir(parents=True, exist_ok=True)
        if extension == '.png':
            from PIL import Image
            with Image.open(io.BytesIO(pixels)) as image:
                buffer = io.BytesIO()
                image.save(buffer, format='PNG', compress_level=6)
                pixels = buffer.getvalue()
        fd, temporary = tempfile.mkstemp(dir=target.parent, suffix='.tmp')
        try:
            with os.fdopen(fd, 'wb') as stream:
                stream.write(pixels)
            os.replace(temporary, target)
        finally:
            if os.path.exists(temporary):
                os.unlink(temporary)
    return dict(block, image_url=dict(info, url=str(relative), storage='relative_artifact', sha256=digest))


def experiment_metrics(events):
    """Count each response once, even if it requested multiple tools."""
    tools, tokens, failures, anomalies, repairs = (Counter() for _ in range(5))
    stages, tool_tokens = {}, {}
    binding_usage = Counter()
    views = {}
    missing_usage = 0
    for event in events:
        if event.get('name'):
            tools[event['name']] += 1
        for hint in event.get('view_recommendations', []):
            counts = views.setdefault(hint['tool'], dict(recommended=0, matched=0))
            counts['recommended'] += 1
            counts['matched'] += int('matched_turn' in hint)
        if 'usage' in event:
            usage = event['usage'] or {}
            if not usage:
                missing_usage += 1
            calls = (event.get('tool_names') or [])
            bucket = calls[0] if len(calls) == 1 else ('multiple' if calls else 'no_tool')
            for key in ('prompt_tokens', 'completion_tokens', 'total_tokens'):
                if isinstance(usage.get(key), int):
                    tokens[key] += usage[key]
                    tool_tokens.setdefault(bucket, Counter())[key] += usage[key]
        kind = event.get('kind')
        if event.get('name') == 'resolve_binding':
            if event.get('status') == 'ok':
                binding_usage['resolved'] += len(event.get('binding_ids') or [event.get('binding_id')])
            else:
                binding_usage['failed_lookups'] += 1
        if event.get('fallback') == 'inspect_in_python':
            binding_usage['fallbacks'] += 1
        if kind == 'bind_cells':
            stages.setdefault(event['stage'], Counter()).update(
                {k: event[k] for k in ('calls', 'successes', 'conflicts')})
            failures.update(event['failures'])
        elif kind == 'trial_audit':
            anomalies.update(event['warnings'] + event['errors'])
        elif kind == 'output_audit':
            anomalies.update(event.get('warnings', []) + event.get('errors', []))
        elif kind == 'binding_access':
            binding_usage[event['stage'] + '_accesses'] += 1
        elif kind == 'binding_result':
            binding_usage['reports_' + event['status']] += 1
        elif kind == 'audit_repair':
            repairs[event['status']] += 1
        # Count findings once per check. Raw traces are also kept when ECV is off.
        access = event.get('access') if kind == 'binding_access_audit' else event.get('binding_access_report')
        result = event.get('result') if kind == 'binding_access_audit' else event.get('binding_result_report')
        for report in (access, result):
            if report:
                for issue in report.get('errors', []) + report.get('warnings', []):
                    anomalies[issue['type'] if isinstance(issue, dict) else issue] += 1
    metrics = dict(tool_calls=tools, tokens=tokens, tokens_by_action=tool_tokens, missing_usage=missing_usage,
                   bind_cells=stages, binding_usage=binding_usage,
                   binding_failures=failures, audit_anomalies=anomalies,
                   repair_attempts=sum(repairs.values()), repair_results=repairs)
    if views:
        metrics['view_recommendations'] = views
    return metrics


def compact_record(record, out_dir, save_images=True):
    # Copy before editing; the model and evaluator keep their original data.
    result = dict(record)

    def messages(items):
        output, first_user = [], True
        for message in items:
            saved = dict(message)
            role, content = saved.get('role'), saved.get('content')
            if role == 'system':
                saved.pop('content', None)
                saved['content_ref'] = 'config.json#system_prompt'
            elif isinstance(content, str):
                saved['content'] = (user_prompt(content, first_user) if role == 'user'
                                    else tool_text(content) if role == 'tool' else clip(content))
            elif isinstance(content, list):
                saved['content'] = [_image(b, out_dir, save_images) if b.get('type') == 'image_url'
                                    else _fields(b) for b in content]
            if role == 'user':
                first_user = False
            if isinstance(saved.get('reasoning'), str):
                saved['reasoning'] = clip(saved['reasoning'])
            if saved.get('tool_calls'):
                saved['tool_calls'] = [dict(c, function=dict(c['function'], arguments=tool_text(
                    c['function'].get('arguments', '')))) for c in saved['tool_calls']]
            output.append(saved)
        return output

    def events(items, dialogue):
        output = []
        calls = {c['id'] for m in dialogue for c in (m.get('tool_calls') or []) if 'id' in c}
        responses = {m.get('tool_call_id') for m in dialogue if m.get('role') == 'tool'}
        for event in items:
            saved = dict(event)
            if 'raw_output' in saved:
                # result already records the actual observation (or its preview).
                if 'result' not in saved:
                    saved['output_preview'] = clip(str(saved['raw_output']))
                saved['raw_output_chars'] = len(str(saved.pop('raw_output')))
            for key in ('result', 'arguments'):
                if key in saved:
                    recorded = saved.get('tool_call_id') in (responses if key == 'result' else calls)
                    if recorded:
                        saved.pop(key)
                        saved[key + '_ref'] = saved['tool_call_id']
                    else:
                        saved[key] = tool_text(saved[key])
            if 'submission_execution' in saved:
                saved['submission_execution'] = _fields(saved['submission_execution'])
            output.append(saved)
        return output

    if result.get('runs'):
        result['runs'] = [dict(run, messages=messages(run.get('messages', [])),
                               events=events(run.get('events', []), run.get('messages', [])))
                          for run in result['runs']]
        result.pop('messages', None)
        result.pop('events', None)
    else:
        result['messages'] = messages(result.get('messages', []))
        result['events'] = events(result.get('events', []), result.get('messages', []))
    conversations = result.get('runs') or [result]
    result['experiment_metrics'] = experiment_metrics(
        event for run in conversations for event in run.get('events', []))
    if 'execution_results' in result:
        result['execution_results'] = [clip(str(v)) for v in result['execution_results']]
    for key in ('COT', 'FinalAnswer', 'ProcessedAnswer'):
        result.pop(key, None)
    return result


def save_json(data, path):
    """Atomic metadata write without the legacy global image-store setting."""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = None
    try:
        with tempfile.NamedTemporaryFile(mode='w', encoding='utf-8', dir=path.parent,
                                         suffix='.tmp', delete=False) as stream:
            temporary = stream.name
            json.dump(data, stream, ensure_ascii=False, indent=2, default=str)
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temporary, path)
    finally:
        if temporary and os.path.exists(temporary):
            os.unlink(temporary)


def append_result(result, out_dir, dataset, save_images=True):
    """Write a completed task immediately; this file is never read for resuming."""
    result = compact_record(result, out_dir, save_images)
    path = Path(out_dir) / f'{dataset}.jsonl'
    path.parent.mkdir(parents=True, exist_ok=True)
    encoded = (json.dumps(result, ensure_ascii=False, default=str) + '\n').encode()
    with path.open('ab') as stream:
        stream.write(encoded)
        stream.flush()
        os.fsync(stream.fileno())


def save_results(results, out_dir, dataset, save_images=True):
    """Finalize one record per task in dataset order."""
    path = Path(out_dir) / f'{dataset}.jsonl'
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = None
    try:
        with tempfile.NamedTemporaryFile(mode='w', encoding='utf-8', dir=path.parent,
                                         suffix='.tmp', delete=False) as stream:
            temporary = stream.name
            for result in results:
                stream.write(json.dumps(compact_record(result, out_dir, save_images),
                                      ensure_ascii=False, default=str) + '\n')
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temporary, path)
    finally:
        if temporary and os.path.exists(temporary):
            os.unlink(temporary)


def run_tasks(tasks, solver, out_dir, dataset, workers=2, save_images=True, results=None):
    """Run each selected task once, keeping task failures in the result set."""
    if results is None:
        results = [None] * len(tasks)
    blocked = False
    with ThreadPoolExecutor(max_workers=workers) as executor:
        futures = {executor.submit(solver, dict(task)): i for i, task in enumerate(tasks)}
        for future in tqdm(as_completed(futures), total=len(tasks), desc='Solving'):
            index = futures[future]
            if future.cancelled():
                result = dict(tasks[index], solution=None, status='not_run',
                              error='Batch stopped after screenshot service outage')
            else:
                try:
                    result = future.result()
                    if not isinstance(result, dict):
                        raise ValueError('Solver did not return a task result')
                except Exception:
                    result = dict(tasks[index], solution=None, status='failed',
                                  error=traceback.format_exc())
            result['id'] = tasks[index]['id']
            results[index] = result
            append_result(result, out_dir, dataset, save_images)
            if result.get('status') == 'blocked_external_service' and not blocked:
                blocked = True
                for pending in futures:
                    pending.cancel()
    return results, blocked


def finish_run(out_dir, status, error=None):
    """Record the final run state once, without checkpoint/progress bookkeeping."""
    path = Path(out_dir) / 'config.json'
    config = json.loads(path.read_text())
    config.update(status=status, finished_at=datetime.now(ZoneInfo('Asia/Shanghai')).isoformat())
    if error:
        config['error'] = error
    save_json(config, path)
