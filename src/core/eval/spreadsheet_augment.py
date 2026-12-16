"""Robust SpreadsheetBench evaluator used by default in SpreadsheetAgent."""

import datetime
import os
import traceback

import openpyxl
from .spreadsheet_style_compat import compare_fill_color, load_augment_workbook, STYLE_SPEC, comparison_environment

from .spreadsheet_regions import (
    SpreadsheetRegionError,
    iter_unique_region_coordinates,
    parse_answer_regions,
)


def datetime_to_float(dt):
    excel_start_date = datetime.datetime(1899, 12, 30)
    delta = dt - excel_start_date
    return delta.days + delta.seconds / 86400.0


def transform_value(value):
    if isinstance(value, (int, float)):
        value = round(float(value), 2)
    elif isinstance(value, datetime.time):
        value = str(value)[:-3]
    elif isinstance(value, datetime.datetime):
        value = round(datetime_to_float(value), 0)
    elif isinstance(value, str):
        try:
            value = round(float(value), 2)
        except ValueError:
            pass
    return value.strip() if isinstance(value, str) else value


def compare_cell_value(value_gt, value_proc):
    value_gt = transform_value(value_gt)
    value_proc = transform_value(value_proc)
    if (value_gt == "" and value_proc is None) or (
        value_gt is None and value_proc == ""
    ):
        return True
    if (value_gt == "" and value_proc == "") or (
        value_gt is None and value_proc is None
    ):
        return True
    return type(value_gt) is type(value_proc) and value_gt == value_proc


def compare_font_color(font_gt, font_proc):
    if font_gt.color is not None and font_proc.color is not None:
        return font_gt.color.rgb == font_proc.color.rgb
    return font_gt.color is None and font_proc.color is None


def _paired_max_rows(workbook_gt, workbook_proc):
    return {
        sheet_name: max(
            workbook_gt[sheet_name].max_row,
            workbook_proc[sheet_name].max_row
            if sheet_name in workbook_proc.sheetnames
            else 1,
        )
        for sheet_name in workbook_gt.sheetnames
    }


def _paired_max_columns(workbook_gt, workbook_proc):
    return {
        sheet_name: max(
            workbook_gt[sheet_name].max_column,
            workbook_proc[sheet_name].max_column
            if sheet_name in workbook_proc.sheetnames
            else 1,
        )
        for sheet_name in workbook_gt.sheetnames
    }


def _compare_target_cells(workbook_gt, workbook_proc, regions, compare_format):
    compared = 0
    for sheet_name, coordinate in iter_unique_region_coordinates(regions):
        if sheet_name not in workbook_proc.sheetnames:
            return False, f"Worksheet not found in generated workbook: {sheet_name!r}"

        cell_gt = workbook_gt[sheet_name][coordinate]
        cell_proc = workbook_proc[sheet_name][coordinate]
        if not compare_cell_value(cell_gt.value, cell_proc.value):
            return False, (
                f"Value difference at {sheet_name!r}!{coordinate}: "
                f"gold has {cell_gt.value!r}, generated has {cell_proc.value!r}"
            )
        if compare_format and not compare_fill_color(cell_gt.fill, cell_proc.fill, workbook_gt, workbook_proc):
            return False, f"Fill color difference at {sheet_name!r}!{coordinate}"
        if compare_format and not compare_font_color(cell_gt.font, cell_proc.font):
            return False, f"Font color difference at {sheet_name!r}!{coordinate}"
        compared += 1
    return True, f"Success ({compared} unique cells across {len(regions)} regions)"


def compare_workbooks(
    gt_file,
    proc_file,
    instruction_type,
    answer_position,
    answer_sheet="",
    *,
    compare_format=None,
):
    del instruction_type
    if not os.path.isfile(gt_file):
        return False, f"Ground truth file not found: {gt_file}"
    if not os.path.isfile(proc_file):
        return False, f"Generated file not found: {proc_file}"

    workbook_gt = None
    workbook_proc = None
    try:
        try:
            workbook_gt = load_augment_workbook(gt_file, data_only=True)
        except Exception as exc:
            return False, f"Failed to open ground truth workbook {gt_file}: {exc}"
        try:
            workbook_proc = load_augment_workbook(proc_file, data_only=True)
        except Exception as exc:
            return False, f"Failed to open generated workbook {proc_file}: {exc}"

        try:
            regions = parse_answer_regions(
                workbook_gt,
                answer_position,
                answer_sheet,
                max_rows=_paired_max_rows(workbook_gt, workbook_proc),
                max_columns=_paired_max_columns(workbook_gt, workbook_proc),
            )
        except SpreadsheetRegionError as exc:
            return False, f"Invalid answer region: {exc}"

        try:
            return _compare_target_cells(
                workbook_gt, workbook_proc, regions,
                "CF" in str(proc_file) if compare_format is None else compare_format,
            )
        except Exception as exc:
            return False, f"Failed to compare answer regions: {exc}"
    finally:
        if workbook_proc is not None:
            workbook_proc.close()
        if workbook_gt is not None:
            workbook_gt.close()

