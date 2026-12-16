"""SpreadsheetBench evaluator matching the official current scoring semantics."""

import datetime
import os
import traceback

import openpyxl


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
    return value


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


def col_num2name(number):
    name = ""
    while number > 0:
        number, remainder = divmod(number - 1, 26)
        name = chr(65 + remainder) + name
    return name


def col_name2num(name):
    number = 0
    for char in name:
        number = number * 26 + (ord(char) - ord("A") + 1)
    return number


def parse_cell_range(range_str):
    start_cell, end_cell = range_str.split(":")
    start_col, start_row = "", ""
    for char in start_cell:
        if char.isdigit():
            start_row += char
        else:
            start_col += char

    end_col, end_row = "", ""
    for char in end_cell:
        if char.isdigit():
            end_row += char
        else:
            end_col += char
    return (col_name2num(start_col), int(start_row)), (
        col_name2num(end_col),
        int(end_row),
    )


def generate_cell_names(range_str):
    if ":" not in range_str:
        return [range_str]
    (start_col, start_row), (end_col, end_row) = parse_cell_range(range_str)
    columns = [col_num2name(i) for i in range(start_col, end_col + 1)]
    return [
        f"{column}{row}"
        for column in columns
        for row in range(start_row, end_row + 1)
    ]


def cell_level_compare(workbook_gt, workbook_proc, sheet_name, cell_range):
    if sheet_name not in workbook_proc:
        return False, "worksheet not found"
    worksheet_gt = workbook_gt[sheet_name]
    worksheet_proc = workbook_proc[sheet_name]
    for cell_name in generate_cell_names(cell_range):
        cell_gt = worksheet_gt[cell_name]
        cell_proc = worksheet_proc[cell_name]
        if not compare_cell_value(cell_gt.value, cell_proc.value):
            return False, (
                f"Value difference at cell {cell_gt.coordinate}: "
                f"ws_gt has {cell_gt.value}, ws_proc has {cell_proc.value}"
            )
    return True, ""


def compare_workbooks(gt_file, proc_file, instruction_type, answer_position):
    del instruction_type
    if not os.path.exists(proc_file):
        return False, "File not exist"

    workbook_gt = None
    workbook_proc = None
    try:
        workbook_gt = openpyxl.load_workbook(gt_file, data_only=True)
        workbook_proc = openpyxl.load_workbook(proc_file, data_only=True)

        results = []
        messages = []
        for sheet_cell_range in answer_position.split(","):
            if "!" in sheet_cell_range:
                sheet_name, cell_range = sheet_cell_range.split("!")
                sheet_name = sheet_name.lstrip("'").rstrip("'")
            else:
                sheet_name = workbook_gt.sheetnames[0]
                cell_range = sheet_cell_range
            sheet_name = sheet_name.lstrip("'").rstrip("'")
            cell_range = cell_range.lstrip("'").rstrip("'")
            result, message = cell_level_compare(
                workbook_gt, workbook_proc, sheet_name, cell_range
            )
            results.append(result)
            messages.append(message)
        return all(results), next((message for message in messages if message), "")
    except Exception as exc:
        return False, f"{type(exc).__name__}: {exc}"
    finally:
        if workbook_proc is not None:
            workbook_proc.close()
        if workbook_gt is not None:
            workbook_gt.close()

