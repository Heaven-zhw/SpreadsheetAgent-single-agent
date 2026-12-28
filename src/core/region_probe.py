"""Deterministic workbook structure probing and semantic binding."""
from collections import defaultdict
import re
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, range_boundaries


def _color(color):
    if color is not None:
        return f'{color.type}:{color.value}' + (f'@{color.tint:g}' if color.tint else '')


def region_probe(sheet, bounds, merge_anchors):
    left, top, right, bottom = bounds
    labels, styles = defaultdict(list), defaultdict(list)
    totals = []
    for row in sheet.iter_rows(min_row=top, max_row=bottom, min_col=left, max_col=right):
        for cell in row:
            if cell.value is None and not cell.has_style:
                continue
            font, fill = cell.font, cell.fill
            fill_color = _color(fill.fgColor) if getattr(fill, 'patternType', None) else None
            signature = ((font.name or '')[:40], font.sz, font.bold, font.italic, font.underline, _color(font.color),
                         fill_color, cell.alignment.indent)
            styles[signature].append(cell.coordinate)
            if isinstance(cell.value, str) and cell.data_type != 'f':
                text = cell.value.strip()
                if text:
                    labels[text].append(cell.coordinate)
                if _SUMMARY_RE.fullmatch(text):
                    totals.append([cell.coordinate, text[:40]])
    for anchor in merge_anchors:
        value = anchor['anchor_value']
        if not anchor['anchor_in_returned_range'] and isinstance(value, str) and value.strip():
            labels[value.strip()].append(anchor['anchor_coordinate'])

    hints = {}
    repeats = [[text[:40], coords[:6]] for text, coords in labels.items() if len(coords) > 1]
    if repeats:
        hints['repeated_labels'] = repeats[:6]
    if totals:
        hints['possible_totals'] = totals[:8]
    if len(styles) > 1:
        keys = ('font', 'size', 'bold', 'italic', 'underline', 'font_color', 'fill', 'indent')
        varying = [i for i in range(len(keys)) if len({s[i] for s in styles}) > 1]
        hints['style_groups'] = [
            dict(count=len(coords), examples=coords[:3], **{keys[i]: values[i] for i in varying})
            for values, coords in sorted(styles.items(), key=lambda item: -len(item[1]))[:4]]
    return hints


_MAX_PROBE_ROWS = 5000
_MAX_BIND_ROWS = 10000
_SUMMARY_RE = re.compile(r'(?:小计|合计|总计|sub\s*total|grand\s+total|totals?)\s*[:：]?', re.I)


def _norm(value):
    # A model may copy JSON-escaped line breaks literally from a tool observation.
    if value is None:
        return ''
    text = str(value).replace('\\n', '\n').replace('\\r', '\n').replace('\\t', ' ')
    return ' '.join(re.sub(r'(?<=\w)-\s*\n\s*(?=\w)', '-', text).split()).casefold()


def _bounds(sheet, requested_range):
    if not requested_range:
        return 1, 1, sheet.max_column, sheet.max_row
    left, top, right, bottom = range_boundaries(requested_range)
    if (None in (left, top, right, bottom) or not 1 <= left <= right <= 16384
            or not 1 <= top <= bottom <= 1048576):
        raise ValueError('Use a bounded rectangle such as A1:F20.')
    return left, top, min(right, sheet.max_column), min(bottom, sheet.max_row)


def _headers(sheet, bounds):
    """Index a bounded header window, using only genuine merge anchors."""
    left, top, right, bottom = bounds
    end = min(bottom, top + 39)
    anchors = {}
    numeric_levels = set()
    for area in sheet.merged_cells.ranges:
        # A merged group can have numeric leaf labels such as ages or years.
        if area.max_col > area.min_col and top <= area.max_row + 1 <= end:
            numeric_levels.update((area.max_row + 1, col) for col in
                                  range(max(left, area.min_col), min(right, area.max_col) + 1))
        for row in range(max(top, area.min_row), min(end, area.max_row) + 1):
            for col in range(max(left, area.min_col), min(right, area.max_col) + 1):
                anchors[row, col] = (area.min_row, area.min_col)

    for col in range(left, right + 1):
        path = []
        previous = None
        for row in range(top, end + 1):
            anchor = anchors.get((row, col), (row, col))
            if anchor == previous:
                continue
            previous = anchor
            cell = sheet._cells.get(anchor)
            if cell is None or cell.value is None or cell.data_type in ('f', 'e'):
                path = []
                continue
            # Avoid accumulating record values across sections as ancestor labels.
            if (not isinstance(cell.value, str) and (row, col) not in anchors
                    and (row, col) not in numeric_levels and row != top):
                path = []
                continue
            if _norm(cell.value):
                path.append(str(cell.value))
                if anchor == (row, col):
                    yield cell, path.copy()


def _candidate_headers(sheet, query, bounds):
    words = set(re.findall(r'[^\W_]+', _norm(query)))
    candidates = []
    groups = {area.start_cell.coordinate for area in sheet.merged_cells.ranges
              if area.min_col != area.max_col}
    for cell, path in _headers(sheet, bounds):
        if cell.coordinate in groups:
            continue
        text = _norm(cell.value)
        leaf = set(re.findall(r'[^\W_]+', text))
        parents = set(re.findall(r'[^\W_]+', _norm(' '.join(path[-4:-1]))))
        score = 2 * len(words & leaf) + len(words & (parents - leaf))
        styled = cell.font.bold or getattr(cell.fill, 'patternType', None)
        if not score and not styled and cell.row > bounds[1] + 4:
            continue
        score += int(bool(styled)) + int(cell.row <= bounds[1] + 4) + int(len(path) > 1)
        candidates.append(dict(coordinate=cell.coordinate, value=str(cell.value)[:72],
                               header_path=[v[:72] for v in path[-4:]], score=score))
    candidates.sort(key=lambda item: (-item['score'], item['coordinate']))
    return candidates[:12]


def probe_workbook(path, sheet_name, query='', requested_range=None):
    """Return structural hints, never a raw matrix or a tool policy."""
    book = load_workbook(path, data_only=False)
    try:
        if sheet_name not in book.sheetnames:
            raise ValueError(f'Unknown worksheet {sheet_name!r}. Available: {book.sheetnames}')
        sheet = book[sheet_name]
        bounds = _bounds(sheet, requested_range)
        left, top, right, bottom = bounds
        merges = sorted(str(area) for area in sheet.merged_cells.ranges
                        if area.min_col <= right and area.max_col >= left
                        and area.min_row <= bottom and area.max_row >= top)
        scan_bottom = min(bottom, top + _MAX_PROBE_ROWS - 1)
        # Avoid allocating a large blank rectangle when formatting inflates the used range.
        summaries = defaultdict(list)
        for (row, col), cell in sheet._cells.items():
            if (top < row <= scan_bottom and left <= col <= right and isinstance(cell.value, str)
                    and _SUMMARY_RE.fullmatch(cell.value.strip())):
                summaries[row].append([get_column_letter(col), cell.value.strip()[:40]])
        candidates = _candidate_headers(sheet, query, bounds)
        counts = defaultdict(list)
        for candidate in candidates:
            counts[_norm(candidate['value'])].append(candidate['coordinate'])
        repeated = [[value, coords[:6]] for value, coords in counts.items() if len(coords) > 1]
        result = dict(sheet=sheet.title, query=query[:240], requested_range=requested_range,
                    used_range=sheet.calculate_dimension(), merged_ranges=merges[:24],
                    header_candidates=candidates, repeated_headers=repeated[:6],
                    summary_rows=[dict(row=row, labels=summaries[row][:3]) for row in sorted(summaries)[:10]],
                    scan_truncated=scan_bottom < bottom, header_scan_end=min(top + 39, bottom),
                    note='Candidates only. Check the rows beyond a preview and confirm totals before aggregating.')
        return result
    finally:
        book.close()


def resolve_binding_from_sheet(sheet, header_path, scope='all_records', requested_range=None,
                               exclude_labels=None):
    """Find a unique leaf in the header window and its contiguous record block."""
    if not isinstance(header_path, (list, tuple)) or not header_path or not all(map(_norm, header_path)):
        raise ValueError('header_path must contain at least one label')
    if scope not in ('all_records', 'visible_range'):
        raise ValueError("scope must be 'all_records' or 'visible_range'")
    bounds = _bounds(sheet, requested_range)
    wanted = list(map(_norm, header_path))
    candidates = [(cell, path) for cell, path in _headers(sheet, bounds)
                  if list(map(_norm, path[-len(wanted):])) == wanted]
    if not candidates:
        # Keep the suggested paths separate. Never relax a failed semantic match.
        options = _candidate_headers(sheet, ' '.join(wanted), bounds)
        choices = ', '.join(f"{item['coordinate']}={item['header_path']}" for item in options[:5])
        raise ValueError(f'No binding candidate for {str(header_path)[:200]}. Copy ONE vertical path. '
                         f'Candidates: {choices or "none in this window"}. Check other columns in Python.')
    if len(candidates) > 1:
        options = ', '.join(f'{cell.coordinate}={str(path[-4:])[:150]}' for cell, path in candidates[:8])
        raise ValueError(f'Ambiguous binding. Narrow the header range. Candidates: {options}')
    header, path = candidates[0]
    column = header.column
    excluded = set(map(_norm, exclude_labels or []))
    summary_rows, cells = [], []
    end = bounds[3] if scope == 'visible_range' else sheet.max_row
    start = header.row + 1
    for area in sheet.merged_cells.ranges:
        if (area.min_row, area.min_col) == (header.row, column):
            if area.max_col > column:
                leaves = [f'{cell.coordinate}={str(cell.value)[:48]}' for cell, _ in _headers(sheet, bounds)
                          if area.min_col <= cell.column <= area.max_col and cell.row == area.max_row + 1]
                raise ValueError(f'{area} spans multiple columns. Choose a leaf below this group: {leaves[:8]}')
            start = area.max_row + 1
            break
    scan_end = min(end, start + _MAX_BIND_ROWS - 1)
    # Group stored values without materializing blank cells across wide sheets.
    rows = defaultdict(list)
    for (row, col), cell in sheet._cells.items():
        if start <= row <= scan_end and cell.value not in (None, ''):
            rows[row].append(cell.value)
    for row in range(start, scan_end + 1):
        values = rows.get(row, ())
        if not values:
            if cells:
                break
            continue
        # A standalone section caption above a multi-column record is not a record.
        if (not cells and len(values) == 1 and isinstance(values[0], str)
                and len(rows.get(row + 1, ())) > 1 and row > start):
            continue
        if any(_norm(value) in excluded for value in values):
            summary_rows.append(row)
            continue
        if any(isinstance(v, str) and _SUMMARY_RE.fullmatch(v.strip()) for v in values):
            summary_rows.append(row)
            break
        cells.append(sheet.cell(row, column))
    else:
        if scan_end < end:
            raise ValueError('Data boundary uncertain. Inspect the remaining records in Python.')
    # The selected series may be shorter than the adjacent series.
    while cells and cells[-1].value in (None, ''):
        cells.pop()
    if not cells:
        raise ValueError(f'No data records found below {header.coordinate}')
    evidence = dict(used_range=sheet.calculate_dimension())
    if row < end and any(r > row and (r, column) in sheet._cells
                         and sheet._cells[r, column].value not in (None, '') for r in rows):
        evidence['boundary_note'] = (f'Block ends before row {row}. Later values exist in this column. '
                                     'Inspect subsequent sections before combining groups.')
    return dict(binding_id=f'{sheet.title}!{header.coordinate}', sheet=sheet.title,
                header_cell=header.coordinate, header_path=path[-len(wanted):],
                data_range=f'{cells[0].coordinate}:{cells[-1].coordinate}',
                coordinates=[cell.coordinate for cell in cells], record_count=len(cells),
                excluded_rows=summary_rows[:20], scope=scope, requested_range=requested_range,
                exclude_labels=list(exclude_labels or []), evidence=evidence)


def resolve_binding(path, sheet_name, header_path, scope='all_records', requested_range=None,
                    exclude_labels=None):
    book = load_workbook(path, data_only=False)
    try:
        if sheet_name not in book.sheetnames:
            raise ValueError('Unknown worksheet ' + repr(sheet_name))
        binding = resolve_binding_from_sheet(book[sheet_name], header_path, scope,
                                             requested_range, exclude_labels)
        binding['path'] = path
        return binding
    finally:
        book.close()


def candidate_bindings(path, sheet_name, query='', requested_range=None):
    """Return deterministic, selectable binding declarations for candidate grounding.

    Candidate IDs are derived from the original header coordinate.  This keeps a
    selection reproducible when it is resolved in a fresh kernel while keeping
    header paths and row boundaries under host-side control.
    """
    book = load_workbook(path, data_only=False)
    try:
        if sheet_name not in book.sheetnames:
            raise ValueError(f'Unknown worksheet {sheet_name!r}. Available: {book.sheetnames}')
        sheet = book[sheet_name]
        bounds = _bounds(sheet, requested_range)
        probe = probe_workbook(path, sheet_name, query, requested_range)
        output = []
        for item in probe.get('header_candidates', []):
            coordinate = item.get('coordinate')
            try:
                cell = sheet[coordinate]
                binding = resolve_binding_from_header_cell(sheet, cell.coordinate,
                                                           'all_records', requested_range)
                rows = [int(coord.lstrip('ABCDEFGHIJKLMNOPQRSTUVWXYZ'))
                        for coord in binding.get('coordinates', [])]
                samples = []
                for coord in binding.get('coordinates', [])[:3]:
                    sample = sheet[coord]
                    samples.append(dict(excel_row=sample.row, coordinate=sample.coordinate,
                                        value=sample.value))
                labels = [str(value)[:120] for value in item.get('header_path', [])]
                output.append(dict(
                    candidate_id=f'candidate_{cell.coordinate}',
                    sheet=sheet.title,
                    header_range=f'{get_column_letter(bounds[0])}{bounds[1]}:'
                                 f'{get_column_letter(bounds[2])}{min(bounds[3], bounds[1] + 39)}',
                    requested_range=requested_range or sheet.calculate_dimension(),
                    header_cell=binding.get('header_cell', cell.coordinate),
                    header_path=binding.get('header_path', item.get('header_path', [])),
                    coordinates=binding.get('coordinates', []),
                    data_range=binding.get('data_range'),
                    record_count=len(rows),
                    first_row=rows[0] if rows else None,
                    last_row=rows[-1] if rows else None,
                    excel_rows=rows,
                    row_numbers=rows,
                    nearby_labels=labels,
                    sample_records=samples,
                    boundary_note=binding.get('evidence', {}).get(
                        'boundary_note', 'Continuous records below the selected header.') ,
                    evidence=binding.get('evidence', {}),
                    score=item.get('score', 0),
                ))
            except (KeyError, ValueError) as error:
                # Keep an unusable candidate visible so the model can fall back to
                # Python instead of silently selecting a different column.
                output.append(dict(
                    candidate_id=f'candidate_{coordinate}', sheet=sheet.title,
                    header_range=f'{get_column_letter(bounds[0])}{bounds[1]}:'
                                 f'{get_column_letter(bounds[2])}{min(bounds[3], bounds[1] + 39)}',
                    requested_range=requested_range or sheet.calculate_dimension(),
                    header_cell=coordinate, header_path=item.get('header_path', []),
                    data_range=None, record_count=0, excel_rows=[], row_numbers=[],
                    first_row=None, last_row=None,
                    nearby_labels=item.get('header_path', []), sample_records=[],
                    boundary_note=f'Candidate requires manual inspection: {error}',
                    evidence={'candidate_error': str(error)}, score=item.get('score', 0)))
        return output
    finally:
        book.close()


def resolve_binding_from_header_cell(sheet, header_cell, scope='all_records', requested_range=None):
    """Resolve a candidate by its exact leaf header coordinate.

    Candidate mode deliberately avoids semantic header-path matching. The
    coordinate was selected during probing and is the source of truth.
    """
    if scope not in ('all_records', 'visible_range'):
        raise ValueError("scope must be 'all_records' or 'visible_range'")
    bounds = _bounds(sheet, requested_range)
    try:
        header = sheet[header_cell]
    except (KeyError, ValueError, TypeError) as error:
        raise ValueError(f'Unknown candidate header cell {header_cell!r}') from error
    if header.coordinate != str(header_cell).upper():
        raise ValueError(f'Unknown candidate header cell {header_cell!r}')
    if not (bounds[0] <= header.column <= bounds[2] and bounds[1] <= header.row <= bounds[3]):
        raise ValueError(f'Candidate header cell {header.coordinate} is outside the requested range')
    start = header.row + 1
    for area in sheet.merged_cells.ranges:
        if (area.min_row, area.min_col) == (header.row, header.column):
            if area.max_col > header.column:
                raise ValueError(f'{area} spans multiple columns')
            start = area.max_row + 1
            break
    end = bounds[3] if scope == 'visible_range' else sheet.max_row
    scan_end = min(end, start + _MAX_BIND_ROWS - 1)
    rows = defaultdict(list)
    for (row, col), cell in sheet._cells.items():
        if start <= row <= scan_end and cell.value not in (None, ''):
            rows[row].append(cell.value)
    summary_rows, cells = [], []
    for row in range(start, scan_end + 1):
        values = rows.get(row, ())
        if not values:
            if cells:
                break
            continue
        if (not cells and len(values) == 1 and isinstance(values[0], str)
                and len(rows.get(row + 1, ())) > 1 and row > start):
            continue
        if any(isinstance(v, str) and _SUMMARY_RE.fullmatch(v.strip()) for v in values):
            summary_rows.append(row)
            break
        cells.append(sheet.cell(row, header.column))
    if scan_end < end and not summary_rows:
        raise ValueError('Data boundary uncertain. Inspect the remaining records in Python.')
    while cells and cells[-1].value in (None, ''):
        cells.pop()
    if not cells:
        raise ValueError(f'No data records found below {header.coordinate}')
    evidence = dict(used_range=sheet.calculate_dimension())
    if summary_rows:
        evidence['boundary_note'] = f'Block ends at row {summary_rows[0] - 1} before a summary row.'
    return dict(binding_id=f'{sheet.title}!{header.coordinate}', sheet=sheet.title,
                header_cell=header.coordinate, data_range=f'{cells[0].coordinate}:{cells[-1].coordinate}',
                coordinates=[cell.coordinate for cell in cells], record_count=len(cells),
                excel_rows=[cell.row for cell in cells], excluded_rows=summary_rows[:20],
                scope=scope, requested_range=requested_range, exclude_labels=[], evidence=evidence)
