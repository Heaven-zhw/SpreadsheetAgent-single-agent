"""Header binding shared by local tests, exploration and standalone submissions."""
import ast
import inspect
import re
import json
from functools import lru_cache
from . import region_probe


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


def _context_source(bindings):
    # Share matching and boundary rules across the host and fresh kernels.
    helpers = (region_probe._norm, region_probe._bounds, region_probe._headers, region_probe._candidate_headers,
               region_probe.resolve_binding_from_sheet)
    source = """
import json
import hashlib
from collections import defaultdict
import re
from openpyxl import load_workbook as _binding_load_workbook
from openpyxl.utils import range_boundaries
"""
    source += f'_MAX_BIND_ROWS = {region_probe._MAX_BIND_ROWS}\n_SUMMARY_RE = {region_probe._SUMMARY_RE!r}\n'
    source += '\n'.join(inspect.getsource(helper) for helper in helpers)
    source += """
class _BindingContext:
    def __init__(self, bindings):
        self._bindings = {b['binding_id']: b for b in bindings}

    def _lookup(self, key):
        if key in self._bindings:
            return self._bindings[key]
        # A range copied from the tool identifies a declaration, never a raw range
        # to read in another workbook. Only accept unique, exact matches.
        matches = [b for b in self._bindings.values()
                   if key in (b['data_range'], b['sheet'] + '!' + b['data_range'])]
        if len(matches) == 1:
            return matches[0]
        raise KeyError(f'Unknown or ambiguous binding {key!r}. Available IDs: {list(self._bindings)}. '
                       'Resolve other metrics separately or read them with openpyxl.')

    def _cells(self, binding):
        book = _binding_load_workbook(binding['path'], data_only=False)
        try:
            sheet = book[binding['sheet']]
            if binding.get('candidate_mode') and binding.get('coordinates'):
                return [sheet[coordinate] for coordinate in binding['coordinates']]
            resolved = resolve_binding_from_sheet(
                sheet, binding['header_path'], binding['scope'], binding['requested_range'],
                binding['exclude_labels'])
            return [sheet[coord] for coord in resolved['coordinates']]
        finally:
            book.close()

    def read(self, binding_id):
        binding = self._lookup(binding_id)
        cells = self._cells(binding)
        self._mark_access(binding, cells)
        return cells

    def values(self, binding_id):
        return [cell.value for cell in self.read(binding_id)]

    def _mark_access(self, binding, cells, reference=False):
        if not cells:
            raise ValueError('Binding contains no cells')
        actual_range = cells[0].coordinate + ':' + cells[-1].coordinate
        print('__BIND_ACCESS__' + json.dumps(dict(binding_id=binding.get('binding_id'),
              candidate_id=binding.get('candidate_id'), sheet=binding.get('sheet'),
              excel_rows=[cell.row for cell in cells],
              data_range=actual_range, declared_data_range=binding.get('data_range'),
              record_count=len(cells), reference=reference,
              value_digest=hashlib.sha256(json.dumps([cell.value for cell in cells],
              ensure_ascii=False, default=str, separators=(',', ':')).encode()).hexdigest())) + '__')

    def records(self, binding_ids):
        '''Return values keyed by their original Excel row numbers.

        This avoids silently pairing independent lists when columns have blank,
        excluded, or differently bounded records.
        '''
        ids = [binding_ids] if isinstance(binding_ids, str) else list(binding_ids or [])
        selected = [self._lookup(key) for key in ids]
        by_row = {}
        for binding in selected:
            cells = self._cells(binding)
            self._mark_access(binding, cells)
            for cell in cells:
                by_row.setdefault(cell.row, {'excel_row': cell.row})[binding['binding_id']] = cell.value
        return [by_row[row] for row in sorted(by_row)]

    def report_result(self, result, operation='unverified', binding_ids=None):
        ids = [binding_ids] if isinstance(binding_ids, str) else list(binding_ids or self._bindings)
        ids = [self._lookup(key)['binding_id'] for key in ids]
        groups = [self._cells(self._bindings[key]) for key in ids]
        values = [[cell.value for cell in cells] for cells in groups]
        numeric = [[value for value in group if isinstance(value, (int, float)) and not isinstance(value, bool)]
                   for group in values]
        expected = None
        eligible = all(binding.get('scope', 'all_records') == 'all_records'
                       and not binding.get('exclude_labels') for binding in
                       [self._bindings[key] for key in ids])
        aligned = True
        if len(groups) > 1:
            row_sets = [{cell.row for cell in group} for group in groups]
            aligned = all(rows == row_sets[0] for rows in row_sets[1:])
        if any(any(c.row != first.row + index for index, c in enumerate(group))
               for group in groups if group for first in group[:1]):
            eligible = False
        if len(groups) > 1 and not aligned:
            eligible = False
        if operation == 'sum' and len(numeric) == 1 and eligible:
            expected = sum(numeric[0])
        elif operation == 'count' and len(numeric) == 1 and eligible:
            expected = len(numeric[0])
        elif operation in ('mean', 'average') and len(numeric) == 1 and numeric[0] and eligible:
            expected = sum(numeric[0]) / len(numeric[0])
        elif operation == 'min' and len(numeric) == 1 and numeric[0] and eligible:
            expected = min(numeric[0])
        elif operation == 'max' and len(numeric) == 1 and numeric[0] and eligible:
            expected = max(numeric[0])
        elif operation == 'difference' and len(numeric) == 2 and eligible and aligned:
            expected = sum(numeric[0]) - sum(numeric[1])
        elif operation == 'ratio' and len(numeric) == 2 and eligible and aligned and sum(numeric[1]) != 0:
            expected = sum(numeric[0]) / sum(numeric[1])
        elif operation == 'percentage' and len(numeric) == 2 and eligible and aligned and sum(numeric[1]) != 0:
            expected = 100 * sum(numeric[0]) / sum(numeric[1])
        status = 'unverified'
        if any(c.data_type in ('f', 'e') for group in groups for c in group):
            expected = None
        if expected is not None and isinstance(result, (float, int)) and not isinstance(result, bool):
            status = 'ok' if abs(result - expected) <= 1e-6 else 'mismatch'
        if expected is None and status == 'unverified':
            reason = 'filtered_or_noncontiguous_or_formula_or_ambiguous_operation'
        else:
            reason = None
        print('__BIND_RESULT__' + json.dumps(dict(operation=operation, binding_ids=ids,
              candidate_ids=[self._bindings[key].get('candidate_id') for key in ids],
              claimed=result, expected=expected, status=status, verification_reason=reason,
              aligned=aligned), ensure_ascii=False, default=str) + '__')
        return result

    def ref(self, binding_id):
        binding = self._lookup(binding_id)
        cells = self._cells(binding)
        if cells[-1].row - cells[0].row + 1 != len(cells):
            raise ValueError('Noncontiguous binding. Use context.read() to preserve exclusions.')
        self._mark_access(binding, cells, reference=True)
        first, last = cells[0].coordinate, cells[-1].coordinate
        return first if first == last else first + ':' + last

"""
    return source + f'context = _BindingContext({bindings!r})\n'


@lru_cache(maxsize=4)
def _source(mode, binding_text=''):
    if mode not in ('header', 'hierarchical', 'candidate'):
        raise ValueError('Unknown grounding mode')
    bindings = json.loads(binding_text) if binding_text else []
    context = _context_source(bindings) if bindings else ''
    return context + inspect.getsource(_make_binder) + f"\nbind_cells = _make_binder({mode!r}, True)\n"


def inject_grounding(code, mode, bindings=None):
    if mode == 'off':
        return code
    # Keep future imports at the start of independent programs.
    offset = 0
    if '__future__' in code:
        for node in ast.parse(code).body:
            if isinstance(node, ast.ImportFrom) and node.module == '__future__':
                offset = node.end_lineno
    lines = code.splitlines(keepends=True)
    binding_text = json.dumps(bindings or [], ensure_ascii=False, sort_keys=True, default=str)
    source = _source(mode, binding_text)
    if bindings and re.search(r'(?m)^\s*(?:from\s+context\s+import|import\s+context\b)', code):
        # Some generated programs explicitly import the preinstalled object.
        # Refresh the alias for the current set of bindings in a persistent kernel.
        source += """
import sys as _binding_sys
from types import ModuleType as _BindingModule
_binding_module = _BindingModule('context')
_binding_module.context = context
_binding_module.read = context.read
_binding_module.values = context.values
_binding_module.records = context.records
_binding_module.ref = context.ref
_binding_module.report_result = context.report_result
_binding_sys.modules['context'] = _binding_module
"""
    return ''.join(lines[:offset]) + '\n' + source + ''.join(lines[offset:])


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
