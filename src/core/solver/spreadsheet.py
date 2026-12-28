"""SpreadsheetBench specialization of the question-driven single agent."""
import ast
import json
import tempfile
from contextlib import ExitStack
from pathlib import Path
import traceback
import zipfile

from ..client import ClientJupyterKernel, extract_code
from ..utils import python_execution_failed, concise_python_output, ScreenshotServiceUnavailable, stage_workbook
from ..eval.spreadsheet import run_solution_one_data
from ..eval.spreadsheet_modes import VERSIONS
from .single_agent import SingleAgent, workbook_overview
from ..sheet_ground import inject_grounding, collect_bindings
from ..trial_audit import TrialMismatch
from ..ecv import binding_access_report, binding_result_report, collect_binding_access
from ..output_audit import audit_output


TASK_PROMPT = '''Complete the following spreadsheet task.

Original instruction:
{instruction}

Input workbook: /mnt/data/input/{input_file}
Workbook overview (partial raw cells, not a structure analysis):
{overview}

Instruction type: {instruction_type}
Answer position: {answer_position}
Target worksheet(s), if specified: {answer_sheet}
Output workbook: /mnt/data/output/{output_file}

Use the tools to understand relevant regions and perform the requested operation.
Preserve workbook content outside the requested changes as the instruction requires.
Calculate in Python and write values, not Excel formulas, following this benchmark setup.
When ready, use submit_result to submit a complete Python program in a ```python``` block.
Submission executes that exact program on this input. Runtime errors return to you to
correct; no reference answer or correctness score is provided to you.
The final program will run in a fresh kernel on each benchmark input. It must import
its own dependencies, load the input workbook, compute from its actual cells and save
the output workbook. Do not depend on exploratory variables or hardcode observed answers.
Use the exact input/output paths above; the evaluator substitutes the filenames for
other test cases. Work from the specified input; reference workbooks and scores belong
to offline evaluation.
'''


def _mounts(stack, source, output_dir, isolated):
    if isolated:
        folder = stack.enter_context(tempfile.TemporaryDirectory())
        source = stage_workbook(source, folder)
        output_dir = Path(stack.enter_context(tempfile.TemporaryDirectory()))
        output_dir.chmod(0o777)
    return {str(source.parent): '/mnt/data/input', str(output_dir): '/mnt/data/output'}, output_dir


class SpreadSheetSolver:
    def __init__(self, **kwargs):
        self.agent = SingleAgent(**kwargs)
        self.suffix = kwargs.get('suffix', 'single_agent')
        self.out = Path(__file__).resolve().parents[2] / 'outs' / self.suffix
        self.eval_version = kwargs.get('eval_version', 'augment')
        self.eval_cache = kwargs.get('eval_cache')
        if self.eval_version not in VERSIONS:
            raise ValueError(f'Unknown eval_version: {self.eval_version}')

    def __call__(self, data):
        data.update(messages=[], events=[], solution=None, error=None, status='running')
        staging = ExitStack()
        try:
            source_dir = Path(data['real_dir']).resolve()
            output_dir = (self.out / 'spreadsheet').resolve()
            output_dir.mkdir(parents=True, exist_ok=True)
            output_dir.chmod(0o777)
            mode = self.agent.grounding_mode
            verify = self.agent.enable_execution_verification
            output_audit_enabled = self.agent.enable_output_audit
            isolated = verify or output_audit_enabled or self.agent.enable_region_probe or mode != 'off'
            bindings = []
            source = source_dir / data['input_file']
            if isolated:
                data['isolated_inputs'] = True
                data['grounding_mode'] = mode
            mounts, _ = _mounts(staging, source, output_dir, isolated)
            data.update(mount_dir=mounts, output_dir=str(output_dir))
            prompt = TASK_PROMPT.format(**dict(data, answer_sheet=data.get('answer_sheet') or 'not specified',
                                               overview=workbook_overview(source_dir / data['input_file'])))

            def execute_submission(content):
                code = inject_grounding(extract_code(content), mode, bindings)
                ast.parse(code)
                # Keep temporary trial files out of offline scoring, even on failure.
                with ExitStack() as trial:
                    trial_mounts, trial_dir = _mounts(trial, source, output_dir, isolated)
                    target = trial_dir / data['output_file']
                    target.unlink(missing_ok=True)
                    with ClientJupyterKernel(self.agent.code_exec_url, trial_mounts) as submission_client:
                        output = submission_client.execute(code)
                    if mode != 'off':
                        output = collect_bindings(output, data['events'], 'trial')
                    trial_events = []
                    if bindings:
                        output = collect_binding_access(output, trial_events, 'trial')
                        data['events'].extend(trial_events)
                    if python_execution_failed(output):
                        raise RuntimeError(concise_python_output(output, 1800))
                    if not zipfile.is_zipfile(target):
                        raise RuntimeError('The submitted program did not create a valid output XLSX at the requested path')
                    if output_audit_enabled:
                        artifact = audit_output(source, target, answer_position=data['answer_position'],
                                                answer_sheet=data.get('answer_sheet', ''),
                                                instruction=data['instruction'], bindings=bindings)
                        audit_event = dict(artifact)
                        audit_event['artifact_kind'] = audit_event.get('kind')
                        audit_event['kind'] = 'output_audit'
                        data['events'].append(audit_event)
                        if artifact['errors']:
                            target.unlink(missing_ok=True)
                            raise TrialMismatch('Output audit failed. ' + json.dumps(artifact, ensure_ascii=False))
                    if verify:
                        access_report = binding_access_report(trial_events, bindings, 'trial')
                        result_report = binding_result_report(trial_events, bindings, 'trial')
                        data['events'].append(dict(kind='binding_access_audit',
                                                   access=access_report, result=result_report))
                        soft_findings = access_report.get('warnings', []) + result_report.get('warnings', [])
                        if self.agent.strict_execution_verification and (
                                access_report['errors'] or result_report['errors'] or
                                [item for item in soft_findings
                                 if item != 'binding_not_used']):
                            target.unlink(missing_ok=True)
                            raise TrialMismatch(
                                'Binding execution mismatch. ' + json.dumps(
                                    dict(access=access_report, result=result_report), ensure_ascii=False))
                    return dict(output=output[-1800:], workbook=target.name)

            response = self.agent.run(prompt, mounts, data['messages'], data['events'],
                                      None, submit=execute_submission,
                                      question=data['instruction'], binding_state=bindings)
            data['solution'] = inject_grounding(extract_code(response), mode, bindings)
            data['bindings'] = list(bindings)
            ast.parse(data['solution'])
            # Fresh kernels keep exploratory variables out of formal execution;
            # the saved solution contains its own helper when enabled.
            data['fresh_test_kernel'] = True
            data['code_exec_url'] = self.agent.code_exec_url
            data['enable_output_audit'] = output_audit_enabled
            data = run_solution_one_data(data, None, self.suffix,
                                         eval_version=self.eval_version, cache=self.eval_cache)
            errors = [e for e in data.get('execution_errors', []) if e]
            if errors:
                raise RuntimeError('Final program failed on one or more test cases: ' + '\n'.join(errors))
            data['status'] = 'completed'
        except ScreenshotServiceUnavailable:
            data.update(error=traceback.format_exc(), status='blocked_external_service')
        except Exception:
            data.update(error=traceback.format_exc(), status='failed')
        finally:
            staging.close()
        return data
