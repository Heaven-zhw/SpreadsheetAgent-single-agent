"""SpreadsheetBench specialization of the question-driven single agent."""
import ast
from pathlib import Path
import traceback
import zipfile

from ..client import ClientJupyterKernel, extract_code
from ..utils import python_execution_failed, concise_python_output, ScreenshotServiceUnavailable
from ..eval.spreadsheet import run_solution_one_data
from ..eval.spreadsheet_modes import VERSIONS
from .single_agent import SingleAgent, workbook_overview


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
        try:
            source_dir = Path(data['real_dir']).resolve()
            output_dir = (self.out / 'spreadsheet').resolve()
            output_dir.mkdir(parents=True, exist_ok=True)
            output_dir.chmod(0o777)
            mounts = {str(source_dir): '/mnt/data/input', str(output_dir): '/mnt/data/output'}
            data.update(mount_dir=mounts, output_dir=str(output_dir))
            prompt = TASK_PROMPT.format(**dict(data, answer_sheet=data.get('answer_sheet') or 'not specified',
                                               overview=workbook_overview(source_dir / data['input_file'])))

            def execute_submission(content):
                code = extract_code(content)
                ast.parse(code)
                target = output_dir / data['output_file']
                target.unlink(missing_ok=True)
                # Execute the actual submitted program on the observed input only,
                # with a fresh kernel so exploratory variables cannot hide a bug.
                with ClientJupyterKernel(self.agent.code_exec_url, mounts) as submission_client:
                    output = submission_client.execute(code)
                if python_execution_failed(output):
                    raise RuntimeError(concise_python_output(output, 1800))
                if not zipfile.is_zipfile(target):
                    raise RuntimeError('The submitted program did not create a valid output XLSX at the requested path')
                return dict(output=output[-1800:], workbook=target.name)

            response = self.agent.run(prompt, mounts, data['messages'], data['events'],
                                      None, submit=execute_submission,
                                      question=data['instruction'])
            data['solution'] = extract_code(response)
            ast.parse(data['solution'])
            # Fresh kernels keep exploratory variables out of formal execution;
            # all kernels mount the original input and final output directories.
            data['fresh_test_kernel'] = True
            data['code_exec_url'] = self.agent.code_exec_url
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
        return data
