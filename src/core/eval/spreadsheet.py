"""Execute the submitted program unchanged, then use the selected scoring mode."""
import os
import re
import traceback
from tempfile import TemporaryDirectory
from ..utils import stage_workbook

from .spreadsheet_augment import compare_workbooks, compare_cell_value
from .spreadsheet_modes import score_workbooks, evaluation_environment
from . import spreadsheet_recalc as recalc


def run_solution_one_data(data, client, runs_name, *, eval_version='augment', cache=None):
    failed_cases = {}

    data['execution_results'] = []
    data['execution_errors'] = []
    cases = data.get('test_cases') or [
        dict(input_file=f"{i}_{data['id']}_input.xlsx", output_file=f"{i}_{data['id']}_output.xlsx",
             answer_file=f"data/spreadsheet/{data['id']}/{i}_{data['id']}_answer.xlsx")
        for i in range(1, 4)]
    output_dir = data.get('output_dir') or os.path.join('outs', runs_name, 'spreadsheet')
    data['test_cases'] = cases
    for case_index, case in enumerate(cases):
        execution_error = None
        staged = None
        try:
            input_file = case['input_file']
            output_file = case['output_file']
            processed_path = os.path.join(output_dir, output_file)

            if data['solution']:
                # A tool trial may already have written this path. Only the
                # final program's newly produced workbook may be evaluated.
                if os.path.isfile(processed_path):
                    os.unlink(processed_path)
                local_solution = data['solution'].replace(data.get('input_file', f"1_{data['id']}_input.xlsx"), input_file)
                local_solution = local_solution.replace(data.get('output_file', f"1_{data['id']}_output.xlsx"), output_file)
                execution_client = client
                if data.get('fresh_test_kernel'):
                    from pathlib import Path
                    from ..client import ClientJupyterKernel
                    Path(output_dir).mkdir(parents=True, exist_ok=True)
                    Path(output_dir).chmod(0o777)
                    input_dir = Path(data['real_dir']).resolve()
                    if data.get('isolated_inputs'):
                        staged = TemporaryDirectory()
                        input_dir = stage_workbook(input_dir / input_file, staged.name).parent
                    execution_client = ClientJupyterKernel(data['code_exec_url'], {
                        str(input_dir): '/mnt/data/input',
                        str(Path(output_dir).resolve()): '/mnt/data/output'})
                try:
                    execution = execution_client.execute(local_solution)
                finally:
                    if data.get('fresh_test_kernel'):
                        execution_client.close()
                if data.get('grounding_mode', 'off') != 'off':
                    from ..sheet_ground import collect_bindings
                    execution = collect_bindings(execution, data['events'], f'formal_{case_index + 1}')
                if data.get('bindings'):
                    # Only record telemetry. Formal scoring must use the generated workbook.
                    from ..ecv import collect_binding_access
                    execution = collect_binding_access(execution, data['events'], f'formal_{case_index + 1}')
                data['execution_results'].append(execution)
                if isinstance(execution, str) and ('Traceback (most recent call last)' in execution
                                                   or re.search(r'\bTraceback\b.*\(most recent call last\)', execution)):
                    raise RuntimeError(f'Generated Python failed:\n{execution}')
                if data.get('fresh_test_kernel'):
                    if not os.path.isfile(processed_path):
                        raise RuntimeError('Final program did not produce the required output workbook')
                    import zipfile
                    if not zipfile.is_zipfile(processed_path):
                        raise RuntimeError('Final output is not a valid XLSX archive')
                    if data.get('enable_output_audit'):
                        from ..output_audit import audit_output
                        input_path = os.path.join(data['real_dir'], input_file)
                        report = audit_output(input_path, processed_path,
                                              answer_position=data.get('answer_position', ''),
                                              answer_sheet=data.get('answer_sheet', ''),
                                              instruction=data.get('instruction', ''),
                                              bindings=data.get('bindings'))
                        data.setdefault('output_audits', []).append(report)
                        if report.get('errors'):
                            raise RuntimeError('Output audit failed: ' + str(report))

        except Exception:
            execution_error = traceback.format_exc()
            failed_cases[case_index] = execution_error
        finally:
            if staged:
                staged.cleanup()
        data['execution_errors'].append(execution_error)
    def score(shared):
        result = score_workbooks(data, output_dir, eval_version=eval_version,
                                 cache=shared, failed_cases=failed_cases)
        result['evaluation_environment'] = evaluation_environment(eval_version, shared)
        return result
    if eval_version in recalc.MODES and cache is None:
        with recalc.FormulaCache() as local_cache:
            local_cache.require_engine()
            return score(local_cache)
    return score(cache)
