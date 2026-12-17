"""Header binding shared by local tests, exploration and standalone submissions."""
import ast
import inspect
import re
from functools import lru_cache


def _make_binder(mode, report):
    # This entire factory runs in the kernel. Keep its imports self-contained.
    from openpyxl.utils import get_column_letter, range_boundaries

    def label(value):
        return '' if value is None else ' '.join(str(value).split()).casefold()

    def bind_cells(ws, headers, path, span=None, *, axis='column', skip=None):
        """Bind a header suffix to one column or row, returning cells in inclusive span."""
        status = 'invalid_arguments'
        try:
            if axis not in ('column', 'row'):
                raise ValueError("axis must be 'column' or 'row'")
            column = axis == 'column'
            left, top, right, bottom = range_boundaries(headers)
            if (None in (left, top, right, bottom) or not 1 <= left <= right <= 16384
                    or not 1 <= top <= bottom <= 1048576):
                raise ValueError('Use a bounded header rectangle, e.g. C3:F4')
            first, last, start, end = (left, right, top, bottom) if column else (top, bottom, left, right)
            wanted = [label(v) for v in (path if isinstance(path, (list, tuple)) else [path])]
            if not wanted or not all(wanted):
                raise ValueError('Provide a nonempty header name or path')
            if mode == 'header' and (start != end or len(wanted) != 1 or skip is not None):
                raise ValueError('header mode requires one header level and one name, without skip')

            # Normalize both orientations to (candidate, level). Only genuine
            # merges propagate text, including anchors outside the selection.
            def key(i, j):
                return (j, i) if column else (i, j)

            anchors = {}
            if mode == 'hierarchical':
                for area in ws.merged_cells.ranges:
                    if area.max_col < left or area.min_col > right or area.max_row < top or area.min_row > bottom:
                        continue
                    for row in range(max(top, area.min_row), min(bottom, area.max_row) + 1):
                        for col in range(max(left, area.min_col), min(right, area.max_col) + 1):
                            anchors[row, col] = (area.min_row, area.min_col)
            candidates, matches = [], []
            for i in range(first, last + 1):
                parts, seen = [], set()
                for j in range(start, end + 1):
                    pos = key(i, j)
                    anchor = anchors.get(pos, pos)
                    if anchor not in seen:
                        seen.add(anchor)
                        cell = ws.cell(*anchor)
                        if label(cell.value):
                            parts.append((cell.coordinate, str(cell.value)))
                names = [label(v) for _, v in parts]
                entry = (i, parts)
                candidates.append(entry)
                if names[-len(wanted):] == wanted:
                    matches.append(entry)
            if len(matches) != 1:
                status = 'ambiguous' if matches else 'no_match'
                options = matches or [entry for entry in candidates if entry[1]] or candidates
                examples = []
                for i, parts in options[:8]:
                    target = get_column_letter(i) if column else str(i)
                    text = ' / '.join(f'{coord}={value[:36]}' for coord, value in parts[-4:])
                    examples.append(f'{axis} {target} [{text or "blank"}]')
                raise ValueError(f'{status} in {ws.title}!{headers} for {path!r}. '
                                 f'Read local headers and refine path/range. '
                                 f'{len(options)} candidates (up to 8 shown): ' + ', '.join(examples))
            index = matches[0][0]
            if span is None:
                span = (end + 1, ws.max_row if column else ws.max_column)
            lo, hi = span
            if not (type(lo) is type(hi) is int and 1 <= lo <= hi <= (1048576 if column else 16384)):
                raise ValueError('span must be an inclusive pair of positive Excel indices')
            if skip is not None:
                field, labels = skip
                if type(field) is not int or not 1 <= field <= (16384 if column else 1048576):
                    raise ValueError('skip needs a 1-based label column or row')
                excluded = {label(v) for v in ([labels] if isinstance(labels, str) else labels)}
            cells = [ws.cell(*key(index, j)) for j in range(lo, hi + 1)
                     if skip is None or label(ws.cell(*key(field, j)).value) not in excluded]
            status = 'ok'
            return cells
        except AttributeError:
            status = 'worksheet_error'
            raise
        finally:
            if report:
                print('__BIND_CELLS__' + status + '__')
    return bind_cells


bind_cells = _make_binder('hierarchical', False)


@lru_cache(maxsize=2)
def _source(mode):
    if mode not in ('header', 'hierarchical'):
        raise ValueError('Unknown grounding mode')
    return inspect.getsource(_make_binder) + f"\nbind_cells = _make_binder({mode!r}, True)\n"


def inject_grounding(code, mode):
    if mode == 'off':
        return code
    # Keep future imports at the start of independent programs.
    offset = 0
    if '__future__' in code:
        for node in ast.parse(code).body:
            if isinstance(node, ast.ImportFrom) and node.module == '__future__':
                offset = node.end_lineno
    lines = code.splitlines(keepends=True)
    return ''.join(lines[:offset]) + '\n' + _source(mode) + ''.join(lines[offset:])


def collect_bindings(output, events, stage):
    """Remove kernel instrumentation before tool feedback and error detection."""
    counts = {}

    def record(match):
        status = match.group(1)
        counts[status] = counts.get(status, 0) + 1
        return ''

    cleaned = re.sub(r'__BIND_CELLS__(ok|no_match|ambiguous|invalid_arguments|worksheet_error)__\r?\n?', record, output)
    if counts:
        events.append(dict(kind='bind_cells', stage=stage, calls=sum(counts.values()),
                           successes=counts.pop('ok', 0), conflicts=counts.get('ambiguous', 0), failures=counts))
    return cleaned
