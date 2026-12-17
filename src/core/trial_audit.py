"""Lightweight checks on the observed input and trial output only."""
from contextlib import closing
from copy import copy
import re

from openpyxl import load_workbook
from .eval.spreadsheet_regions import (parse_answer_regions, split_answer_position,
                                       normalize_sheet_name, resolve_default_sheet, SpreadsheetRegionError)


class TrialMismatch(RuntimeError):
    """A concrete trial error eligible for one targeted resubmission."""


def _targets(before, after, position, sheet):
    # Protect commas even when a sheet prefix like 'A' looks like a range.
    masked = str(position or '')
    known = {name.casefold(): name for name in before.sheetnames + after.sheetnames}
    default = sheet or before.sheetnames[0]
    if ',' in default and default.strip("'\"").casefold() not in known:
        default = resolve_default_sheet(before, sheet)
    for name in sorted(set(before.sheetnames + after.sheetnames), key=len, reverse=True):
        if ',' in name:
            for token in (f"'{name}'!", name + '!'):
                masked = masked.replace(token, token.replace(',', '\0'))
    regions, missing, invalid = [], [], []
    for part in split_answer_position(masked):
        source = part.replace('\0', ',')
        qualifier, sep, area = source.rpartition('!')
        try:
            raw = normalize_sheet_name(qualifier if sep else default)
            name = known.get(raw.casefold(), raw)
            if name not in after.sheetnames:
                missing.append(name)
            book = after if name in after.sheetnames else before
            if name not in book.sheetnames:
                continue
            sheets = [b[name] for b in (before, after) if name in b.sheetnames]
            regions.extend(parse_answer_regions(book, area, name,
                max_rows=max(s.max_row for s in sheets), max_columns=max(s.max_column for s in sheets)))
        except SpreadsheetRegionError as exc:
            invalid.append(str(exc))
    return regions, missing, invalid


def _style(cell):
    if cell is None or not cell.has_style:
        return None
    # Style IDs are local to each file.
    return (cell.number_format, copy(cell.font), copy(cell.fill), copy(cell.border),
            copy(cell.alignment), copy(cell.protection))


def audit_trial(input_path, output_path, answer_position, answer_sheet='', instruction=''):
    with closing(load_workbook(input_path)) as before, closing(load_workbook(output_path)) as after:
        regions, missing, invalid = _targets(before, after, answer_position, answer_sheet)
        removed = sorted(set(before.sheetnames) - set(after.sheetnames))
        errors, warnings = [], []
        report = dict(expected=answer_position, sheet=answer_sheet, missing=missing, deleted=removed,
                      invalid=invalid, inside=0, outside=0, inside_examples=[], outside_examples=[],
                      new_errors=[], errors=errors, warnings=warnings)
        sheet_edit = re.search(r'\b(delete|remove|rename|drop|keep only)\b.{0,50}\b(?:work)?sheets?\b|'
                               r'(删除|移除|重命名|只保留).*表', instruction, re.I)
        structural = sheet_edit or re.search(
            r'\b(clear|delet\w*|remov\w*|insert\w*|sort\w*|format\w*|highlight\w*|colou?r\w*|'
            r'font|bold|hide|unhide|filter\w*|merge\w*|shift\w*)\b|清空|删除|格式|颜色|排序|插入|合并',
            instruction, re.I)
        if missing:
            (warnings if sheet_edit else errors).append('missing_target_sheet')
        if removed:
            (warnings if sheet_edit else errors).append('deleted_sheet')
        if invalid:
            warnings.append('unresolved_region')
        outside_writes = 0
        touched = set()
        style_cache = {}
        for name in after.sheetnames:
            # Sparse traversal avoids materializing entire rows/columns and blank rectangles.
            old = before[name]._cells if name in before.sheetnames else {}
            new = after[name]._cells
            targets = [(i, r) for i, r in enumerate(regions) if r.sheet_name == name]
            for row, col in old.keys() | new.keys():
                a, b = old.get((row, col)), new.get((row, col))
                previous = (a.data_type, a.value) if a and a.value is not None else None
                current = (b.data_type, b.value) if b and b.value is not None else None
                if previous == current:
                    if not ((a and a.has_style) or (b and b.has_style)):
                        continue
                    pair = (a.style_id if a else 0, b.style_id if b else 0)
                    if pair not in style_cache:
                        style_cache[pair] = _style(a) != _style(b)
                    if not style_cache[pair]:
                        continue
                coord = f'{name}!{(b or a).coordinate}'
                matches = [i for i, r in targets if r.min_row <= row <= r.max_row
                           and r.min_column <= col <= r.max_column]
                touched.update(matches)
                group = 'inside' if matches else 'outside'
                report[group] += 1
                if len(report[group + '_examples']) < 6:
                    report[group + '_examples'].append(coord)
                if not matches and current and current != previous:
                    outside_writes += 1
                if current and current[0] == 'e' and previous != current and len(report['new_errors']) < 6:
                    report['new_errors'].append([coord, current[1]])
        report['outside_used_bounds'] = [
            f'{r.sheet_name}!{r.source}' for r in regions if r.sheet_name in after.sheetnames and
            (r.min_row > after[r.sheet_name].max_row or r.min_column > after[r.sheet_name].max_column)][:8]
        if report['outside_used_bounds']:
            warnings.append('target_outside_used_bounds')
        report['unchanged_regions'] = [f'{r.sheet_name}!{r.source}' for i, r in enumerate(regions)
                                       if i not in touched][:8]
        if report['unchanged_regions']:
            warnings.append('unchanged_target')
        if report['outside']:
            if outside_writes and not report['inside'] and regions and not (structural or invalid or missing):
                errors.append('wrong_region')
            else:
                warnings.append('outside_changes')
        if report['new_errors']:
            requested = re.search(r'#(?:N/A|REF!|VALUE!|DIV/0!|NAME\?|NULL!|NUM!)|\berrors?\b|错误', instruction, re.I)
            (warnings if requested or structural else errors).append('new_excel_error')
        return report
