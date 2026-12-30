"""Independent, artifact-oriented checks for final spreadsheet or text output."""
import math
import os
import re
import zipfile
from collections import Counter, defaultdict
from contextlib import ExitStack, closing
from copy import copy

from openpyxl import load_workbook

from .eval.spreadsheet_regions import SpreadsheetRegionError, parse_answer_regions


_NUMBER = re.compile(r"^[+\-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+\-]?\d+)?%?$")


_SHEET_EDIT_RE = re.compile(
    r"\b(delete|remove|rename|drop|keep only)\b.{0,50}\b(?:work)?sheets?\b|"
    r"(删除|移除|重命名|只保留).*表", re.I)
_STRUCTURAL_RE = re.compile(
    r"\b(clear|delet\w*|remov\w*|insert\w*|sort\w*|format\w*|highlight\w*|"
    r"colou?r\w*|font|bold|hide|unhide|filter\w*|merge\w*|shift\w*)\b|"
    r"清空|删除|格式|颜色|排序|插入|合并", re.I)


def _style(cell):
    """Return style attributes independent of workbook-local style IDs."""
    if cell is None or not cell.has_style:
        return None
    return (cell.number_format, copy(cell.font), copy(cell.fill), copy(cell.border),
            copy(cell.alignment), copy(cell.protection))


def _instruction_flags(instruction):
    text = str(instruction or '')
    sheet_edit = bool(_SHEET_EDIT_RE.search(text))
    structural = sheet_edit or bool(_STRUCTURAL_RE.search(text))
    return sheet_edit, structural


def audit_text(answer, bindings=None, evidence=None):
    """Audit a text artifact without branching on question or dataset type."""
    errors, warnings = [], []
    text = '' if answer is None else str(answer).strip()
    if not text:
        errors.append('empty_answer')
    parsed = text
    if '[Final Answer]:' in parsed:
        parsed = parsed.rsplit('[Final Answer]:', 1)[1].strip()
    if parsed and _NUMBER.fullmatch(parsed.replace(',', '')):
        try:
            value = float(parsed.replace(',', '').rstrip('%'))
            if not math.isfinite(value):
                errors.append('unparseable_number')
        except ValueError:
            errors.append('unparseable_number')
    elif parsed and re.search(r'(?i)\b(?:nan|infinity)\b', parsed):
        errors.append('unparseable_number')
    if bindings or evidence:
        # Numeric consistency remains diagnostic here. Natural-language answers
        # are deliberately not parsed with question-specific string rules.
        warnings.append('text_binding_consistency_unverified')
    return dict(kind='text', status='error' if errors else 'ok', errors=errors,
                warnings=warnings, answer_nonempty=bool(text), parsed_answer=parsed)


def _error_rows(cells):
    """Index only rows with literal errors, ignoring Excel row numbers and style-only cells."""
    rows = {r for (r, _), c in cells.items() if c.data_type == 'e'}
    values = defaultdict(list)
    for (r, col), cell in cells.items():
        if r in rows and cell.value is not None:
            values[r].append((col, cell.data_type, cell.value))
    return {r: tuple(sorted(items)) for r, items in values.items()}


def _moved_error_rows(old, new):
    # Deleting or sorting rows can relocate existing errors. Match entire records
    # once per occurrence so duplicating a bad record still counts as a new error.
    previous = _error_rows(old)
    current = _error_rows(new)
    available = Counter(previous.values())
    moved = set()
    for r, record in current.items():
        if previous.get(r) == record:
            available[record] -= 1
    for r, record in current.items():
        if previous.get(r) != record and available[record] > 0:
            moved.add(r)
            available[record] -= 1
    return moved


def audit_workbook(input_path, output_path, answer_position='', answer_sheet='', instruction=''):
    """Check deterministic workbook properties, leaving uncertain intent as warnings."""
    errors, warnings = [], []
    sheet_edit, structural = _instruction_flags(instruction)
    report = dict(kind='workbook', status='ok', errors=errors, warnings=warnings,
                  output_exists=os.path.isfile(output_path), xlsx_valid=False,
                  target_sheet=answer_sheet, target_region=answer_position,
                  new_errors=[], changed_inside=0, changed_outside=0,
                  changed_style_inside=0, changed_style_outside=0,
                  exemptions=[])
    if structural:
        report['exemptions'].append('structural_instruction')
    if not report['output_exists']:
        errors.append('missing_output')
        report['status'] = 'error'
        return report
    if not zipfile.is_zipfile(output_path):
        errors.append('invalid_xlsx')
        report['status'] = 'error'
        return report
    report['xlsx_valid'] = True
    try:
        with ExitStack() as stack:
            before = stack.enter_context(closing(load_workbook(input_path)))
            after = stack.enter_context(closing(load_workbook(output_path)))
            cached = None
            target = []
            if answer_position:
                try:
                    # Use the same default sheet, qualified ranges and sheet lists as augment.
                    target = parse_answer_regions(after, answer_position, answer_sheet)
                except SpreadsheetRegionError:
                    if not structural:
                        warnings.append('unresolved_region')
            if answer_sheet:
                names = [answer_sheet, *str(answer_sheet).split(',')]
                if not any(name.strip().strip("'\"") in after.sheetnames for name in names):
                    # The parser can fall back to the first sheet even for an unknown name.
                    if not structural:
                        warnings.append('missing_target_sheet')
            target_resolved = bool(target) and 'missing_target_sheet' not in warnings
            outside_write = False
            target_by_sheet = {}
            style_cache = {}
            for region in target:
                target_by_sheet.setdefault(region.sheet_name, []).append(region)
            for name in after.sheetnames:
                old = before[name]._cells if name in before.sheetnames else {}
                new = after[name]._cells
                moved_rows = None
                for key in old.keys() | new.keys():
                    a, b = old.get(key), new.get(key)
                    previous = (a.data_type, a.value) if a and a.value is not None else None
                    current = (b.data_type, b.value) if b and b.value is not None else None
                    value_changed = previous != current
                    style_pair = (a.style_id if a else 0, b.style_id if b else 0)
                    if style_pair not in style_cache:
                        style_cache[style_pair] = _style(a) != _style(b)
                    style_changed = style_cache[style_pair]
                    if not value_changed and not style_changed:
                        continue
                    row, col = key
                    regions = target_by_sheet.get(name, [])
                    inside = any(region.min_row <= row <= region.max_row and
                                 region.min_column <= col <= region.max_column
                                 for region in regions)
                    report['changed_inside' if inside else 'changed_outside'] += 1
                    if style_changed:
                        report['changed_style_inside' if inside else 'changed_style_outside'] += 1
                    if value_changed and current and current[0] == 'e':
                        # Loading with data_only=True and saving can turn a cached
                        # formula error into the same literal error at the same address.
                        if previous and previous[0] == 'f':
                            if cached is None:
                                cached = stack.enter_context(closing(load_workbook(input_path, data_only=True)))
                            original = cached[name]._cells.get(key)
                            if original and (original.data_type, original.value) == current:
                                if not structural and 'existing_cached_error' not in warnings:
                                    warnings.append('existing_cached_error')
                                continue
                        if moved_rows is None:
                            moved_rows = _moved_error_rows(old, new)
                        if row in moved_rows:
                            if not structural and 'relocated_existing_error' not in warnings:
                                warnings.append('relocated_existing_error')
                            continue
                        report['new_errors'].append(f'{name}!{b.coordinate}')
                    if not inside and current and value_changed:
                        outside_write = True
            if report['new_errors']:
                if not structural:
                    errors.append('new_excel_error')
            if not structural:
                if outside_write and not report['changed_inside'] and target_resolved:
                    errors.append('wrong_region')
                elif report['changed_outside']:
                    warnings.append('outside_changes')
                if answer_position and target_resolved and not report['changed_inside']:
                    warnings.append('unchanged_target')
    except Exception as exc:
        errors.append(f'audit_error:{type(exc).__name__}')
    report['status'] = 'error' if errors else 'ok'
    return report


def audit_output(input_path=None, output_path=None, answer='', answer_position='',
                 answer_sheet='', instruction='', bindings=None, evidence=None):
    """Select the artifact auditor from the output type."""
    if output_path:
        return audit_workbook(input_path, output_path, answer_position, answer_sheet, instruction)
    return audit_text(answer, bindings=bindings, evidence=evidence)
