import os
import sys
import json
import traceback

import numpy as np
import pandas as pd

import matplotlib.pyplot as plt

from ..utils import model_resp, tool_call_resp, python_tool, ScreenshotServiceUnavailable
from ..client import ClientJupyterKernel

from .realhit_prompts import *

import re
import ast
from .metrics.qa_metrics import QAMetric
from ..output_audit import audit_output

def get_answer_format(query):
    answer_format = ""
    if query['SubQType'] == 'Exploratory Analysis':
        answer_format = "CorrelationRelation, CorrelationCoefficient"
    elif query['QuestionType'] == 'Visualization':
        answer_format = "import pandas as pd\nimport matplotlib.pyplot as plt\nyour code here\nplt.show()"
    else:
        answer_format = "AnswerName1, AnswerName2, ..."
    return answer_format

def get_final_answer(response):

    if "[Final Answer]:" in response:
        final_answer = response.split("[Final Answer]:")[-1].strip()
        return final_answer
    elif "Final Answer:" in response:
        final_answer = response.split("Final Answer:")[-1].strip()
        return final_answer
    return str(response).strip()

def surround_pycode_with_main(pycode):
    start_line = '''
if __name__ == '__main__':
'''
    pycode_lines = pycode.strip().split('\n')
    for line in pycode_lines:
        start_line += f'    {line}\n'
    return start_line

def visualization_code_format(visualization_answer):
    
    pattern1 = r"import pandas as pd.*?plt\.show\(\)"
    pattern2 = r"import matplotlib.pyplot as plt.*?plt\.show\(\)"
    try:
        matches1 = re.findall(pattern1, visualization_answer, flags=re.S)
        if matches1:
            return matches1[-1]
        else:
            matches2 = re.findall(pattern2, visualization_answer, flags=re.S)
            if matches2:
                return matches2[-1]
            else:
                print(f"invalid visualization_answer: {visualization_answer}\n")
                return ''
    except Exception as e:
        print(f"visualization_code_format failed which is: {visualization_answer}")

def build_eval_code(answer_code, chart_type):
    extract_code = visualization_code_format(answer_code)
    python_code_lines = extract_code.strip().split('\n')

    eval_code = '''
if chart_type == 'LineChart': 
    y_predictions = get_line_y_predictions(plt)
if chart_type == 'BarChart':
    y_predictions = get_bar_y_predictions(plt)
if chart_type == 'ScatterChart':
    y_predictions = get_scatter_y_predictions(plt)
if chart_type == 'PieChart':
    y_predictions = get_pie_y_predictions(plt)

print(y_predictions)
'''
    python_code = ""
    for line in python_code_lines:
        python_code += f"{line.strip(' ')}\n"
    chart_eval_code = f'    from utils.chart_metric_util import *\n{python_code}\nchart_type="{chart_type}"\n{eval_code}'
    return python_code, chart_eval_code

def exec_and_get_y_reference(answer_code, chart_type):
    ecr_1 = False
    python_code, eval_code = build_eval_code(answer_code, chart_type)
    # print("Code:", python_code)
    if python_code == "":
        return "", False
    try:
        python_code = surround_pycode_with_main(python_code)
        exec(python_code)
        plt.close("all")
        ecr_1 = True
    except Exception as e:
        print("Python Error: ", e, python_code)
        ecr_1 = False
        return "", False
    if ecr_1:
        pass
    try: 
        from io import StringIO
        output = StringIO()
        stdout = sys.stdout
        try:
            sys.stdout = output
            chart_eval_code = surround_pycode_with_main(eval_code)
            exec(chart_eval_code)
        except Exception as e:
            print("Eval Error: ", e, chart_eval_code)
            return "", True
        finally:
            sys.stdout = stdout
        output_value = output.getvalue()
        # print("OUTPUT VALUE: ",output_value)
    except Exception as e:
        print("Eval Error: ",e)
        output_value = ''

    if output_value != '':
        parsed_prediction = output_value.strip()
    else:
        parsed_prediction = ''
    plt.close('all')
    return parsed_prediction, ecr_1

def compare(list1, list2):
    # sort the list
    list1.sort()
    list2.sort()
    if len(list1) != len(list2):
        return False
    for i in range(len(list1)):
        if np.isnan(list1[i]):
            if not np.isnan(list2[i]):
                return False
        elif list1[i] != list2[i]:
            return False
    return True

def std_digit(list_nums):
    new_list = []
    for i in range(len(list_nums)):
        new_list.append(round(list_nums[i], 2))
    return new_list

def compute_general_chart_metric(references, predictions):
    processed_references = []
    processed_predictions = []
    for reference in references:
        if isinstance(reference, list):
            processed_references.extend(reference)
        else:
            processed_references.append(reference)

    for prediction in predictions:
        if isinstance(prediction, list):
            processed_predictions.extend(prediction)
        else:
            processed_predictions.append(prediction)
    processed_references = std_digit(processed_references)
    processed_predictions = std_digit(processed_predictions)
    return compare(processed_references, processed_predictions)


def compute_pie_chart_metric(references, predictions):
    processed_references = []
    processed_predictions = []
    for reference in references:
        if isinstance(reference, list):
            processed_references.extend(reference)
        else:
            processed_references.append(reference)
    references = processed_references
    processed_references = []
    total = 0
    for reference in references:
        total += reference
    for reference in references:
        processed_references.append(round(reference / total, 2))

    for prediction in predictions:
        if isinstance(prediction, list):
            processed_predictions.extend(prediction)
        else:
            processed_predictions.append(prediction)
    processed_references = std_digit(processed_references)
    processed_predictions = std_digit(processed_predictions)
    return compare(processed_references, processed_predictions)

class RealHiTSolver:
    """One conversation per original/swapped input, with existing QA metrics."""
    def __init__(self, **kwargs):
        from pathlib import Path
        from .single_agent import SingleAgent
        self.agent = SingleAgent(**kwargs)
        self.out = Path(__file__).resolve().parents[2] / 'outs' / kwargs.get('suffix', 'single_agent')

    def solve_input(self, data, filename, variant):
        from pathlib import Path
        from .single_agent import workbook_overview
        messages, events = [], []
        bindings = []
        trace = dict(variant=variant, FileName=filename, messages=messages, events=events)
        data.setdefault('runs', []).append(trace)
        workbook = Path(data['real_dir']).resolve() / f'{filename}.xlsx'
        kind = data['SubQType'] if data['QuestionType'] == 'Data Analysis' else data['QuestionType']
        prompt = ('Answer the original question using the actual workbook.\n\n'
                  f"Original question: {data['Question']}\n"
                  f'Input workbook: /mnt/data/input/{filename}.xlsx\n'
                  f'Workbook overview (partial raw cells):\n{workbook_overview(workbook)}\n\n'
                  'Use tools to obtain the relevant evidence and calculate as needed. '
                  'When ready, submit your final answer in the following format.\n' + Answer_Prompt[kind])
        content = self.agent.run(prompt, {str(workbook.parent): '/mnt/data/input'}, messages, events,
                                 None, question=data['Question'], binding_state=bindings)
        trace['bindings'] = list(bindings)
        # Use the original benchmark parser, which also accepts bare answers such
        # as "No". A missing label must not turn a valid answer into an API failure.
        if not get_final_answer(content).strip():
            raise RuntimeError('Empty final answer submission')
        if self.agent.enable_output_audit:
            artifact = audit_output(answer=content, bindings=bindings)
            audit_event = dict(artifact, attempt=1)
            audit_event['artifact_kind'] = audit_event.get('kind')
            audit_event['kind'] = 'output_audit'
            events.append(audit_event)
            if artifact['errors']:
                # Text answers have no workbook submission to repair. Give the
                # same conversation one direct regeneration, with tools disabled
                # so the model cannot spend the retry collecting more evidence.
                retry_prompt = (
                    'Your previous final answer failed the text output audit. '
                    'Generate one corrected final answer now. Do not call tools, '
                    'request more evidence, or explain the repair. Return only the '
                    'answer in the required format.\nAudit report: ' +
                    json.dumps(artifact, ensure_ascii=False))
                repair_event = dict(kind='output_audit_repair', attempt=2, status='started')
                events.append(repair_event)
                content = self.agent.run(
                    retry_prompt, {str(workbook.parent): '/mnt/data/input'}, messages, events,
                    None, question=data['Question'], binding_state=bindings, direct_retry=True)
                retry_artifact = audit_output(answer=content, bindings=bindings)
                retry_event = dict(retry_artifact, attempt=2)
                retry_event['artifact_kind'] = retry_event.get('kind')
                retry_event['kind'] = 'output_audit'
                events.append(retry_event)
                if retry_artifact['errors']:
                    repair_event['status'] = 'failed'
                    raise RuntimeError('Text output audit failed after one retry: ' +
                                       json.dumps(retry_artifact, ensure_ascii=False))
                repair_event['status'] = 'succeeded'
        trace['solution'] = content
        return content

    def __call__(self, data):
        data.update(runs=[], messages=[], events=[], solution=None, error=None, eval={}, status='running')
        try:
            if data['QuestionType'] not in ('Fact Checking', 'Numerical Reasoning', 'Structure Comprehending'):
                raise ValueError('This runner supports the three types in the packaged 2384-question subset')
            original = self.solve_input(data, data['FileName'], 'original')
            original_answer = get_final_answer(original)
            if data['QuestionType'] == 'Structure Comprehending':
                swapped = self.solve_input(data, data['FileName'] + '_swap', 'swap')
                response, reference = get_final_answer(swapped), original_answer
                data.update(solution=swapped, original_solution=original, swap_solution=swapped,
                            metric_target='original_swap_consistency')
            else:
                response, reference = original_answer, data['ProcessedAnswer']
                data.update(solution=original, metric_target='reference_answer')
            scores = QAMetric().compute([reference], [response])
            data['eval'] = dict(scores, Model_Answer=response, Reference_Answer=reference)
            data['status'] = 'completed'
        except ScreenshotServiceUnavailable:
            data.update(error=traceback.format_exc(), status='blocked_external_service')
        except Exception:
            data.update(error=traceback.format_exc(), status='failed')
        # Match the baseline: a nonempty parsed answer without a task error.
        # Bare answers are accepted by get_final_answer; correctness is separate.
        data['format_valid'] = int(bool(str((data.get('eval') or {}).get('Model_Answer') or '').strip())
                                   and not data.get('error'))
        if data['runs']:
            data['messages'] = data['runs'][-1]['messages']
            data['events'] = data['runs'][-1]['events']
        return data
