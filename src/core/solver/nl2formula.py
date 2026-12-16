"""Formula task specialization using the native model/Python tool loop."""
import json
import traceback

from ..client import ClientJupyterKernel
from ..eval.nl2formula import score_formula
from ..nl2formula import COORDINATES, read_structure
from ..utils import model_resp, python_tool, tool_call_resp

PROMPT = '''You are a spreadsheet expert. Generate one formula that answers the
original question using the original table below. The formula is the answer;
do not replace it with a computed value or a Python program.
You may use Python to inspect the input-only files /mnt/data/raw_table.json and
/mnt/data/table.xlsx. The raw JSON is authoritative. No reference answers are provided.

{coordinates}

Original table name: {table_name}
Original Table array (all rows, unchanged):
{table}

Extracted structure (auxiliary; may use physical viewing-copy coordinates):
{structure}

Original question:
{question}
'''

FINAL_PROMPT = (
    'Now return exactly one formula on one line in the original dataset coordinates. '
    'Use explicit data ranges if needed. Return only the formula, with no explanation, '
    'Markdown, Python, labels or computed answer.'
)


class NL2FormulaSolver:
    def __init__(self, url, code_exec_url, extractor_suffix, temperature=0, top_p=1):
        self.url = url
        self.code_exec_url = code_exec_url
        self.extractor_suffix = extractor_suffix
        self.model_params = dict(temperature=temperature, top_p=top_p)

    def __call__(self, task):
        result = dict(id=task['id'], TableName=task['TableName'],
                      Question=task['Question'], Level=task.get('Level'),
                      source_sha256=task['source_sha256'], messages=[], solution=None,
                      error=None, eval=None)
        try:
            structure = read_structure(task['real_dir'], self.extractor_suffix)
            messages = [dict(role='user', content=PROMPT.format(
                coordinates=COORDINATES, table_name=task['TableName'],
                table=json.dumps(task['Table'], ensure_ascii=False), structure=structure,
                question=task['Question']))]
            result['messages'] = messages
            client = ClientJupyterKernel(self.code_exec_url, task['mount_dir'])
            tool_call_resp(self.url, [python_tool], messages, turn_num=5, client=client,
                           model_params=self.model_params)
            messages.append(dict(role='user', content=FINAL_PROMPT))
            response = model_resp(self.url, messages, model_params=self.model_params)
            if not response or not isinstance(response.get('message'), dict):
                raise RuntimeError('No final model response')
            result['finish_reason'] = response.get('finish_reason')
            messages.append(response['message'])
            if response.get('finish_reason') != 'stop':
                raise RuntimeError(f"Incomplete final response: {response.get('finish_reason')}")
            content = response['message'].get('content')
            if not isinstance(content, str) or not content.strip():
                raise RuntimeError('Empty final formula response')
            result['solution'] = content.strip()
            # Retain the exact response; bad syntax is scored, never repaired by this adapter.
            result['eval'] = score_formula(result['solution'], task)
        except Exception:
            result['error'] = traceback.format_exc()
        return result
