"""One routing layer for live scoring and read-only SpreadsheetBench re-evaluation."""
import hashlib
import platform
from pathlib import Path

import openpyxl

from . import spreadsheet_augment as augment
from . import spreadsheet_official as official
from . import spreadsheet_recalc as recalc

VERSIONS = ('augment', 'official', 'aug_recalc', 'offic_recalc')
BASE = {'augment': augment, 'official': official,
        'aug_recalc': augment, 'offic_recalc': official}


def evaluation_environment(eval_version, cache=None):
    if eval_version not in VERSIONS:
        raise ValueError(f'Unknown eval_version: {eval_version}')
    here = Path(__file__).resolve().parent
    files = ['spreadsheet_modes.py', 'spreadsheet_augment.py', 'spreadsheet_official.py',
             'spreadsheet_regions.py', 'spreadsheet_style_compat.py', 'spreadsheet_recalc.py', 'recalc_recalculate.py', '../datasets.py']
    metadata = dict(python=platform.python_version(), openpyxl=openpyxl.__version__,
                    implementation_sha256={name: recalc.sha256(here / name) for name in files},
                    formula_engine=None, formula_engine_binary=None)
    if eval_version in recalc.MODES:
        if cache is None:
            raise ValueError('A shared FormulaCache is required for recalculating modes')
        metadata.update(formula_engine=cache.require_engine(), formula_engine_binary=str(cache.soffice))
    return metadata


def compare_workbooks(gt_file, proc_file, instruction_type, answer_position, answer_sheet='', *,
                      eval_version='augment', cache=None, output_copy=None):
    if eval_version in recalc.MODES:
        if cache is None:
            raise ValueError('Recalculation requires a FormulaCache')
        return recalc.compare_workbooks(gt_file, proc_file, instruction_type, answer_position,
                                       answer_sheet, cache=cache, output_copy=output_copy,
                                       eval_version=eval_version)
    if eval_version == 'augment':
        return augment.compare_workbooks(gt_file, proc_file, instruction_type, answer_position, answer_sheet)
    if eval_version == 'official':
        return official.compare_workbooks(gt_file, proc_file, instruction_type, answer_position)
    raise ValueError(f'Unknown eval_version: {eval_version}')


def score_workbooks(data, output_dir, *, eval_version='augment', cache=None, failed_cases=None):
    """Judge saved Excel only; never invoke a model or execute a saved solution."""
    if eval_version not in VERSIONS:
        raise ValueError(f'Unknown eval_version: {eval_version}')
    result = dict(data)
    backend = 'augment' if BASE[eval_version] is augment else 'official'
    result.update(eval_version=eval_version, eval_spec=eval_version, comparison_backend=backend,
                  comparison_revision=augment.STYLE_SPEC if backend == 'augment' else 'official_original',
                  reference_policy='original_metadata', golden_values='original_cached_values',
                  output_values='recalculated_if_formulas' if eval_version in recalc.MODES else 'original_cached_values',
                  scoring_input='saved_workbooks', effective_answer_position=data['answer_position'],
                  effective_answer_sheet=data.get('answer_sheet') if backend == 'augment' else None,
                  test_case_results=[], test_case_messages=[], execution_records=[])
    source_dir = Path(output_dir).resolve()
    if source_dir.name == 'recalc_spreadsheet':
        raise ValueError('output_dir must refer to the original spreadsheet/ directory')
    for index, case in enumerate(data['test_cases']):
        source = source_dir / case['output_file']
        scored = source_dir.with_name('recalc_spreadsheet') / source.name
        record = dict(input_file=case['input_file'], answer_file=case['answer_file'],
                      source_output=str(source))
        passed, message = False, ''
        try:
            if failed_cases and index in failed_cases:
                raise ValueError(failed_cases[index])
            if source.is_file():
                record['source_output_sha256'] = recalc.sha256(source)
            if Path(case['answer_file']).is_file():
                record['answer_sha256'] = recalc.sha256(Path(case['answer_file']))
            passed, message = compare_workbooks(
                case['answer_file'], source, data['instruction_type'], data['answer_position'],
                data.get('answer_sheet', ''), eval_version=eval_version, cache=cache,
                output_copy=scored if eval_version in recalc.MODES else None)
            if eval_version in recalc.MODES and scored.is_file() and not message.startswith('Cannot recalculate'):
                record.update(scored_output=str(scored), scored_output_sha256=recalc.sha256(scored))
            record['status'] = 'passed' if passed else 'wrong_answer'
        except Exception as exc:
            record['status'] = 'failed'
            message = f'{type(exc).__name__}: {exc}'
        record['message'] = message
        result['execution_records'].append(record)
        result['test_case_results'].append(int(bool(passed)))
        result['test_case_messages'].append(message)
    result['total_soft_restriction'] = sum(result['test_case_results']) / len(data['test_cases'])
    result['total_hard_restriction'] = float(all(result['test_case_results']))
    return result


def aggregate_scores(results):
    values = {k: [] for k in ('soft_all', 'hard_all', 'soft_sheet', 'hard_sheet', 'soft_cell', 'hard_cell')}
    for row in results:
        category = 'sheet' if 'Sheet' in row['instruction_type'] else 'cell'
        for metric in ('soft', 'hard'):
            value = row[f'total_{metric}_restriction']
            values[f'{metric}_all'].append(value)
            values[f'{metric}_{category}'].append(value)
    return {key: round(sum(v) / len(v), 4) if v else 0.0 for key, v in values.items()}
