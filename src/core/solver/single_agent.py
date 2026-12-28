"""One question-driven conversation; tools return observations, not model answers."""
import hashlib
import argparse
import json
import os
import re
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, range_boundaries
import requests

from ..client import ClientJupyterKernel
from .. import utils
from ..utils import stage_workbook
from ..trial_audit import TrialMismatch
from ..ecv import binding_access_report, binding_result_report
from .task_state import TaskState, TASK_UPDATE_SCHEMA


SYSTEM_PROMPT = """Solve the original question using the workbook in ONE tool conversation.
Each turn: choose one local goal, call a tool, use its observation for your next step.
Use short question arguments. Do not write a structure report or repeat your analysis.
There is no verification agent or reference answer.

Start with read_excel_region. Read relevant headers AND records, not only the preview.
Excel column letters/row numbers are coordinates, NOT the table's header labels.
Actively use complementary views of TASK-RELEVANT regions:
- If the question depends on colors, highlighting, fonts, indentation or visual
  grouping, you MUST inspect a screenshot before submitting. Values alone do not
  establish appearance. Use Python style attributes to resolve uncertain details.
- If a relevant region contains merged cells, you MUST inspect its LaTeX to map
  headers/groups to records. For multiple merges or any merge spanning rows, also
  inspect a screenshot of that region. Expand around the relevant headers if needed.
- After receiving either view, state a short observation and use it to decide the
  next action. Do not call a view merely to tick a box or repeat an identical view.
Use Python for searches, arithmetic and edits. Use small focused regions for views;
do not convert the entire workbook just because a tool is available.
LaTeX contains cached values, not formula source, and no colors/fonts. Its generated
grid lines do NOT prove the original Excel has those borders. Read formulas in Python
with data_only=False. If the views disagree, inspect exact cells/styles in Python.
Tool observations return directly to you. A failed tool is not evidence.

Python uses openpyxl. The session persists variables. Supported examples:
wb = openpyxl.load_workbook(path); ws = wb[wb.sheetnames[0]]
value = ws.cell(row=1, column=1).value
for r in range(1, ws.max_row + 1):
    values = [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
Alternatively ws.iter_rows(min_row=1, max_row=10, min_col=1, max_col=4, values_only=True)
returns tuples of values; it has NO row/start keywords. wb.sheetnames is a LIST.
Print concise results. After an error change the code; do not repeat a failed call.
Delete matching rows from bottom to top using ws.delete_rows(row_index, amount=1).
Check for blanks and data types.
openpyxl returns formula text with data_only=False; do not multiply a formula STRING.
data_only=True reads saved cached values if present; missing caches need computation.

Respect the question's scope, filters and units. Do not invent cells or double count totals.
When enough evidence is available, call submit_result. For a workbook task submit a
complete standalone Python program that imports dependencies, loads the given input,
computes from its actual cells and saves the requested output. submit_result executes
it and returns runtime errors to you for repair. Do not hardcode observed answers.
For a question-answering task submit the answer in the requested format.
"""

# Keep the old prompt/policy selectable for controlled, fresh subset comparisons.
_VIEW_START = SYSTEM_PROMPT.index('Actively use complementary views')
_VIEW_END = SYSTEM_PROMPT.index('Use Python for searches', _VIEW_START)
AUTONOMOUS_PROMPT = (SYSTEM_PROMPT[:_VIEW_START] + '''Choose each observation to resolve a specific remaining uncertainty in the task.
Use local LaTeX when merged headers or group membership remain ambiguous.
Use a screenshot when INPUT appearance determines the selected records, or visual
layout remains unclear. An OUTPUT coloring request alone does not require a screenshot.
If one observation resolves the issue, do not request another solely for coverage.
After a view, bind relevant labels and groups to exact Excel coordinates.
''' + SYSTEM_PROMPT[_VIEW_END:])
AGENDA_PROMPT = AUTONOMOUS_PROMPT + '''
Maintain a concise agenda through the optional task_update field on ordinary tool calls.
g0 represents the complete original task. On the first call, add a few atomic goals
for separate filters, ambiguous header relationships, required edits or output constraints.
Use focus to select the current goal. Do not write a long plan or an internal reasoning report.
An observation has an observation_id ONLY after a tool successfully returns.
On a later call, mark a resolved goal done using its id, a short summary with relevant
sheet/coordinates, and earlier successful evidence_ids. A tool returning successfully
does not by itself mean a requirement is done: explain what the evidence establishes.
Add goals when new uncertainties appear; reopen a goal when new evidence contradicts it.
For edits, resolve the edit goal only after executing or submitting the operation,
not just after viewing the sheet. Keep original requirements even if an observation is confusing.
Use task_update on submit_result to account for remaining goals supported by prior observations.
The agenda is your revisable working state, not a correctness oracle or a tool-usage quota.
'''

TOOLS = [utils.read_excel_region_tool, utils.python_tool,
         utils.convert_excel_to_image_tool, utils.convert_excel_to_latex_tool]
OPTIONAL_TOOLS = [utils.probe_region_tool, utils.resolve_binding_tool, utils.select_binding_tool]
# A constrained final action lets the model choose to finish while the server
# enforces required tool parameters. This is not an extra agent/model call.
TOOLS = json.loads(json.dumps(TOOLS))
for tool in TOOLS:
    tool['function']['parameters']['additionalProperties'] = False
TOOLS.append({'type': 'function', 'function': {
    'name': 'submit_result', 'description': 'Finish the task with the required final answer or complete Python program.',
    'parameters': {'type': 'object', 'properties': {'answer': {'type': 'string',
        'description': 'Final answer in the requested format; for workbook tasks the full standalone Python program.'}},
        'required': ['answer'], 'additionalProperties': False}}})
FUNCTIONS = {t['function']['name']: getattr(utils, t['function']['name'])
             for t in TOOLS + OPTIONAL_TOOLS if t['function']['name'] != 'submit_result'}


VISUAL_QUESTION = re.compile(
    r'\b(colou?rs?|highlight(?:ed|ing|s)?|bold|italic|underlin(?:e|ed|ing)|fonts?|'
    r'indent(?:ed|ation)?|shad(?:ed|ing)|background|red|blue|green|yellow|orange|'
    r'purple|pink|gr[ae]y|visual(?:ly)?\s+group(?:s|ing)?)\b|'
    r'颜色|高亮|加粗|斜体|下划线|字体|缩进|底色|视觉分组', re.IGNORECASE)
STRUCTURE_TASK = re.compile(
    r'\b(?:headers?|totals?|subtotals?|aggregate|sum|average|mean|rank\w*|compare|percentage|'
    r'count|highest|lowest|maximum|minimum|how many)\b|'
    r'表头|合计|小计|汇总|平均|排名|比较|百分比|计数', re.IGNORECASE)


def required_views(question=None, observation=None):
    """Evidence rules use only the original question and selected raw observations."""
    needed = {}
    if question and VISUAL_QUESTION.search(question):
        needed['convert_excel_to_image'] = 'The original question involves visual formatting/grouping.'
    if observation:
        merges = observation.get('merged_ranges') or []
        if merges:
            needed['convert_excel_to_latex'] = 'The selected relevant region contains merged cells: ' + ', '.join(merges)
            vertical = any(range_boundaries(area)[3] > range_boundaries(area)[1] for area in merges)
            if len(merges) > 1 or vertical:
                needed['convert_excel_to_image'] = 'Multiple merged cells or row-spanning groups need a visual view.'
    return needed


def workbook_overview(path):
    """Bounded coordinate-labelled raw preview, with no inferred structure."""
    book = load_workbook(path, read_only=True, data_only=False)
    try:
        sheets = []
        for sheet in book:
            rows = []
            for row in sheet.iter_rows(min_row=1, max_row=min(sheet.max_row or 1, 5),
                                       max_col=min(sheet.max_column or 1, 10)):
                rows.append({cell.coordinate: str(cell.value)[:160] for cell in row
                             if cell.value is not None})
            sheets.append(dict(sheet_name=sheet.title,
                               used_range=f'{get_column_letter(sheet.min_column or 1)}{sheet.min_row or 1}:'
                                          f'{get_column_letter(sheet.max_column or 1)}{sheet.max_row or 1}',
                               partial_preview=rows))
        return json.dumps(sheets, ensure_ascii=False)
    finally:
        book.close()


def feature_options(args, dataset=None):
    mode = getattr(args, 'grounding_mode', 'off')
    return dict(enable_region_probe=getattr(args, 'enable_region_probe', False), grounding_mode=mode,
                enable_execution_verification=getattr(args, 'enable_execution_verification', False),
                strict_execution_verification=getattr(args, 'strict_execution_verification', False),
                enable_output_audit=getattr(args, 'enable_output_audit', False))


def system_prompt_for(policy, enable_region_probe=False, grounding_mode='off',
                      enable_execution_verification=False, strict_execution_verification=False,
                      enable_output_audit=False, workbook=True):
    prompt = {'legacy': SYSTEM_PROMPT, 'autonomous': AUTONOMOUS_PROMPT, 'agenda': AGENDA_PROMPT}[policy]
    if enable_region_probe or grounding_mode != 'off':
        prompt += """
Use probe_region for repeated/merged headers, summaries, aggregation, comparisons or uncertain
boundaries. It can scan beyond the 400-cell preview. Confirm the full record span before computing.
If probing fails, inspect cells directly in Python.
"""
    if grounding_mode != 'off':
        if grounding_mode == 'candidate':
            prompt += """
In candidate mode, probe_region returns candidate_bindings. Select one with
select_binding using only its candidate_id. Do not invent header_path, scope,
exclude_labels, coordinates, or row offsets. Candidate selection is optional and
never blocks a Python fallback.
Use context.values(binding_id), context.read(binding_id), or context.records([...])
in Python. The records API keeps multiple columns aligned by their original Excel
row number. Keep filtering, grouping and ranking in Python.
"""
        else:
            prompt += """
After probing, copy ONE header_path from header_candidates into resolve_binding per metric.
For comparisons bind all relevant columns together using additional_paths. Keep row filters separate.
For ambiguous matches narrow the header range. If unresolved, verify the records in openpyxl.
For a bound column use context.values(binding_id) for values or context.read(binding_id) for cells
in Python and in the final program. context is preloaded. Example for a complete column sum:
values = context.values("Sales!B1")
print(sum(v for v in values if isinstance(v, (float, int))))
Use ws.cell() for other coordinates. Check whether any excluded or blank rows matter.
"""
        if grounding_mode == 'header':
            prompt += 'Use only leaf names, e.g. header_path=["Revenue"], additional_paths=[["Cost"]].\n'
        elif grounding_mode == 'hierarchical':
            prompt += 'Example: header_path=["Group","3"], additional_paths=[["Group","6"]].\n'
        if enable_execution_verification:
            prompt += ('Check complete numeric aggregates before submitting, e.g. '
                       'context.report_result(total, "sum", ["Sales!B1"]). Use the actual IDs and operation '
                       '(sum, count, mean, min, max, difference, ratio or percentage of two sums). '
                       'Skip this check for filtered subsets.\n')
    if enable_execution_verification and workbook:
        prompt += """
Execution-consistency findings are soft warnings unless strict_execution_verification
is enabled. Use context.report_result only for complete, unfiltered, formula-free
regions with a clear operation.
"""
    if strict_execution_verification and enable_execution_verification and workbook:
        prompt += 'Strict execution verification is enabled. A deterministic mismatch may require one targeted repair.\n'
    if enable_output_audit and workbook:
        prompt += ('A separate output audit checks the produced workbook. It is independent of ECV and '
                   'does not require you to change a program for warnings about uncertain boundaries.\n')
    return prompt


class SingleAgent:
    def __init__(self, **kwargs):
        self.url = kwargs.get('url') or os.getenv('MODEL_API_URL', 'http://10.26.33.94:8881/v1')
        self.model_name = utils.resolve_model_name(kwargs.get('model_name'))
        self.api_key = kwargs.get('api_key')
        self.code_exec_url = kwargs.get('code_exec_url', '127.0.0.1:18087')
        self.excel2image_url = kwargs.get('excel2image_url', '127.0.0.1:18007')
        self.max_turns = kwargs.get('max_turns', 20)
        self.thinking = kwargs.get('thinking', False)
        self.model_params = dict(model=self.model_name,
                                 temperature=kwargs.get('temperature', 0), top_p=kwargs.get('top_p', 1),
                                 max_tokens=kwargs.get('max_tokens', 4096),
                                 chat_template_kwargs={'enable_thinking': self.thinking},
                                 tool_choice='auto', parallel_tool_calls=False)
        self.enable_region_probe = kwargs.get('enable_region_probe', False)
        self.grounding_mode = kwargs.get('grounding_mode', 'off')
        if self.grounding_mode not in ('off', 'header', 'hierarchical', 'candidate'):
            raise ValueError('Unknown grounding_mode')
        self.enable_execution_verification = kwargs.get('enable_execution_verification', False)
        self.strict_execution_verification = kwargs.get('strict_execution_verification', False)
        self.enable_output_audit = kwargs.get('enable_output_audit', False)
        self.agent_policy = kwargs.get('agent_policy', 'agenda')
        if self.agent_policy not in ('legacy', 'autonomous', 'agenda'):
            raise ValueError('Unknown agent_policy')
        self.tools = json.loads(json.dumps(TOOLS))
        if self.enable_region_probe or self.grounding_mode != 'off':
            self.tools.append(json.loads(json.dumps(utils.probe_region_tool)))
        if self.grounding_mode in ('header', 'hierarchical'):
            binding_tool = json.loads(json.dumps(utils.resolve_binding_tool))
            if self.grounding_mode == 'header':
                properties = binding_tool['function']['parameters']['properties']
                properties.pop('exclude_labels')
                properties['header_path'].update(maxItems=1, description='Single leaf name, e.g. ["Revenue"].')
                properties['additional_paths']['description'] = 'Additional single names, e.g. [["Cost"]].'
                properties['additional_paths']['items']['maxItems'] = 1
            self.tools.append(binding_tool)
            python_tool = next(t['function'] for t in self.tools if t['function']['name'] == 'execute_python')
            python_tool['description'] += (
                ' Start with context.values(binding_id) for a bound column. Only returned IDs exist. '
                'Use openpyxl for additional unbound columns.')
        if self.grounding_mode == 'candidate':
            self.tools.append(json.loads(json.dumps(utils.select_binding_tool)))
        if self.agent_policy != 'legacy':
            for tool in self.tools:
                function = tool['function']
                function['description'] = function['description'].replace(
                    'Required before submission for visual formatting questions and complex selected merged regions. ', '').replace(
                    'Required when a relevant selected region contains merged cells. ', '')
                if self.agent_policy == 'agenda':
                    function['parameters']['properties']['task_update'] = TASK_UPDATE_SCHEMA

    def run(self, prompt, mount_dir, messages, events, trace_path, submit=None, question=None,
            binding_state=None):
        """Mutate supplied trace lists so callers retain evidence on every failure."""
        options = feature_options(self, None if submit else 'realhit')
        system_prompt = system_prompt_for(self.agent_policy, **options, workbook=bool(submit))
        messages.extend([dict(role='system', content=system_prompt), dict(role='user', content=prompt)])
        agenda = TaskState() if self.agent_policy == 'agenda' else None
        client = ClientJupyterKernel(self.code_exec_url, mount_dir)
        observed = False
        incomplete_responses = 0
        recover_generation = False
        failed_actions = {}
        seen_reads = set()
        avoid_tool = None
        available_names = {tool['function']['name'] for tool in self.tools}
        grounding = self.grounding_mode != 'off'
        bindings = binding_state if grounding and binding_state is not None else []
        candidate_registry = {}
        verify_bindings = grounding and options['enable_execution_verification']
        # Schedule each step once, separately from the mandatory legacy views.
        attempted = set()
        structure_calls = set()
        structure_failures = 0
        structure_names = {'probe_region', 'resolve_binding', 'select_binding'}
        structural_task = bool(STRUCTURE_TASK.search(question or ''))
        pending = None
        required = {name: reason for name, reason in (required_views(question=question)
                    if self.agent_policy == 'legacy' else {}).items()
                    if name in available_names}
        successful = set()

        def missing_views():
            return sorted(set(required) - successful)

        def evidence_reminder():
            return ('Required task-related observations before submission: '
                    + '; '.join(f'{name}: {required[name]}' for name in missing_views())
                    + '. Select a small relevant region and call the missing tool(s).')

        if required:
            messages.append(dict(role='user', content=evidence_reminder()))
            events.append(dict(turn=0, kind='evidence_policy', required_tools=dict(required)))
        if agenda:
            messages.append(dict(role='user', content=agenda.reminder()))

        def save(status):
            if trace_path is None:
                return
            state = dict(status=status, messages=messages, events=events, agent_policy=self.agent_policy)
            if agenda:
                state['task_state'] = agenda.snapshot()
            utils.save_json_atomic(state, trace_path)

        repair = None

        def trial_failed(error):
            nonlocal repair
            if isinstance(error, TrialMismatch) and repair is None:
                repair = dict(kind='audit_repair', turn=turn + 1, status='failed')
                events.append(repair)

        save('running')
        try:
            for turn in range(1, self.max_turns + 2):
                if repair and turn > repair['turn']:
                    break
                if turn > self.max_turns and not repair:
                    break
                parameters = dict(self.model_params)
                finishing = repair is not None or (observed and turn > max(1, self.max_turns - 3))
                # Do not allow alternating probe/binding failures to consume the remaining turns.
                hidden = set() if finishing else {avoid_tool}
                if structure_failures >= 2 or finishing:
                    hidden.update(structure_names)
                available_tools = [t for t in self.tools if t['function']['name'] not in hidden]
                avoid_tool = None
                if recover_generation:
                    parameters.update(chat_template_kwargs={'enable_thinking': False}, tool_choice='required')
                    recover_generation = False
                if turn == 1:
                    parameters['tool_choice'] = {'type': 'function', 'function': {'name': 'read_excel_region'}}
                elif finishing:
                    # Leave the last three turns for legacy views, submission and runtime repair.
                    name = missing_views()[0] if missing_views() else 'submit_result'
                    parameters['tool_choice'] = {'type': 'function', 'function': {'name': name}}
                elif pending and pending not in hidden and turn < self.max_turns:
                    parameters['tool_choice'] = {'type': 'function', 'function': {'name': pending}}
                    attempted.add(pending)
                    pending = None
                response = utils.model_resp(self.url, messages, tools=available_tools,
                                            model_params=parameters, api_key=self.api_key)
                message = response.get('message') or {}
                reason = response.get('finish_reason')
                recovery = None
                if reason in ('stop', 'tool_calls'):
                    try:
                        message, recovery = utils.recover_qwen_tool_calls(message, self.tools)
                    except ValueError as error:
                        # Invalid markup is feedback for this agent, not a final answer.
                        message = dict(message, _request_excluded=True)
                        messages.extend([message, dict(role='user', content=
                            'Tool protocol error: ' + str(error) + '. Call one listed tool with valid arguments.')])
                        events.append(dict(turn=turn, status='error', protocol_error=str(error), usage=response.get('usage')))
                        save('running')
                        continue
                if message.get('role') != 'assistant':
                    raise RuntimeError('Model did not return an assistant message')
                if reason == 'length':
                    # Never replay unfinished code/JSON as if it were a valid action.
                    message = dict(message, _request_excluded=True)
                messages.append(message)
                events.append(dict(turn=turn, finish_reason=reason,
                                   protocol_recovery=recovery,
                                   tool_choice=parameters['tool_choice'],
                                   tool_names=[c.get('function', {}).get('name', 'unknown')
                                               for c in message.get('tool_calls') or []],
                                   request_budget=response.get('request_budget'), usage=response.get('usage')))
                save('running')
                if (reason == 'length' and (not message.get('tool_calls') or 'probe_region' in available_names)
                        and incomplete_responses < 2 and turn < self.max_turns):
                    incomplete_responses += 1
                    recover_generation = True
                    messages.append(dict(role='user', content='Your generation reached the token limit. '
                        'No action from that incomplete response was executed. Use the existing observations; '
                        'do not restate them or produce long analysis. Make ONE concise tool call to advance '
                        'the task, or submit a concise complete result/program.'))
                    save('running')
                    continue
                if reason == 'stop' and not message.get('tool_calls'):
                    content = message.get('content')
                    if not isinstance(content, str) or not content.strip():
                        raise RuntimeError('Empty final answer')
                    if not observed:
                        raise RuntimeError('Final answer submitted without a successful workbook tool observation')
                    if missing_views():
                        messages.append(dict(role='user', content=evidence_reminder()))
                        events.append(dict(turn=turn, status='evidence_required', missing_tools=missing_views()))
                        save('running')
                        continue
                    if submit:
                        try:
                            execution = submit(content.strip())
                            if repair:
                                repair['status'] = 'succeeded'
                            events.append(dict(turn=turn, submission_execution=execution, status='ok'))
                        except Exception as error:
                            trial_failed(error)
                            if agenda:
                                agenda.update(dict(reopen=[dict(id='g0', reason='Submission execution failed: ' + str(error)[:250])]))
                            messages.append(dict(role='user', content='Submission execution failed on the input '
                                                 'you already saw. Correct and resubmit the full program.\n' + str(error)))
                            events.append(dict(turn=turn, submission_execution=str(error), status='error'))
                            save('running')
                            continue
                    save('submitted')
                    return content.strip()
                # vLLM named-tool responses can contain valid tool_calls while
                # reporting stop. Length still means incomplete, never execute it.
                if reason not in ('stop', 'tool_calls') or not message.get('tool_calls'):
                    raise RuntimeError(f'Incomplete model response: finish_reason={reason}')
                images = []
                feedback = []
                for call in message['tool_calls']:
                    name = call.get('function', {}).get('name')
                    arguments = call.get('function', {}).get('arguments')
                    event = dict(turn=turn, tool_call_id=call['id'], name=name, arguments=arguments)
                    invoked = False
                    try:
                        arguments = json.loads(arguments) if isinstance(arguments, str) else dict(arguments)
                        task_update = arguments.pop('task_update', None)
                        if agenda and task_update is not None:
                            try:
                                agenda.update(task_update)
                                event['task_update'] = task_update
                            except (ValueError, TypeError, KeyError) as error:
                                # An invalid agenda update must not discard a valid read or edit.
                                event['task_update_error'] = str(error)
                                feedback.append('Agenda update rejected: ' + str(error))
                        if name == 'submit_result':
                            submitted = json.loads(arguments) if isinstance(arguments, str) else arguments
                            answer = submitted.get('answer')
                            if len(message['tool_calls']) != 1:
                                raise ValueError('Submit separately after all observation tools have returned')
                            if not observed or not isinstance(answer, str) or not answer.strip():
                                raise ValueError('Read workbook evidence successfully before submitting a nonempty answer')
                            if missing_views():
                                raise ValueError(evidence_reminder())
                            if submit:
                                execution = submit(answer.strip())
                                if repair:
                                    repair['status'] = 'succeeded'
                                event['submission_execution'] = execution
                            messages.append(dict(role='tool', tool_call_id=call['id'], content='Submission received.'))
                            events.append(dict(event, status='submitted'))
                            save('submitted')
                            return answer.strip()
                        if name not in available_names or name not in FUNCTIONS:
                            raise ValueError(f'Unknown tool: {name}')
                        if name in structure_names and (finishing or structure_failures >= 2):
                            raise ValueError('Structure lookup finished. Use the existing evidence or Python.')
                        if name == 'resolve_binding' and 'probe_region' not in successful:
                            raise ValueError('Call probe_region first to identify one header path.')
                        arguments = json.loads(arguments) if isinstance(arguments, str) else arguments
                        event['question'] = arguments.get('question')
                        schema = next(t['function']['parameters'] for t in self.tools if t['function']['name'] == name)
                        for key in schema['required']:
                            value = arguments.get(key)
                            valid = (isinstance(value, str) and bool(value.strip()))
                            if schema['properties'][key]['type'] == 'array':
                                valid = isinstance(value, list) and bool(value) and all(
                                    isinstance(item, str) and item.strip() for item in value)
                                if not valid:
                                    raise ValueError(f'{key} must be a nonempty list of labels for ONE column.')
                            if not valid:
                                hint = (' execute_python requires actual Python in code, for example '
                                        '{"question":"Read the relevant cells","code":"import openpyxl; '
                                        'wb=openpyxl.load_workbook(\\"/mnt/data/input/FILE.xlsx\\"); '
                                        'print(wb.sheetnames)"}. Substitute the real filename; '
                                        'path/sheet_name/range alone do not execute Python.'
                                        if name == 'execute_python' and key == 'code' else '')
                                raise ValueError(f'{key} must be a nonempty string.' + hint)
                        action = json.dumps([name, {k: v for k, v in arguments.items() if k != 'question'}],
                                            sort_keys=True)
                        if name in structure_names:
                            if action in structure_calls:
                                raise ValueError('This lookup already ran. Reuse its result or inspect cells in Python.')
                            structure_calls.add(action)
                        if action in failed_actions:
                            avoid_tool = name
                            raise ValueError('This exact action already failed: ' + failed_actions[action]
                                             + '. Change the failing code/arguments instead of repeating it.')
                        invoked = True
                        call_start = len(events)
                        result = FUNCTIONS[name](arguments, client=client, mount_dir=mount_dir,
                                                 excel2image_url=self.excel2image_url,
                                                 enable_region_probe=self.enable_region_probe,
                                                 grounding_mode=self.grounding_mode, events=events,
                                                 bindings=bindings,
                                                 candidate_registry=candidate_registry)
                        raw_output = result.pop('raw_output', None)
                        image = result.pop('image_message', None)
                        if image:
                            images.append(image)
                        result['tool_call_id'] = call['id']
                        event.update(question=arguments['question'], result=result['content'])
                        if raw_output is not None:
                            event['raw_output'] = raw_output
                        failed = name == 'execute_python' and utils.python_execution_failed(
                            raw_output if raw_output is not None else result['content'])
                        event['status'] = 'error' if failed else 'ok'
                        if not failed:
                            successful.add(name)
                            if name in ('execute_python', 'resolve_binding', 'select_binding'):
                                structure_failures = 0
                            if name == pending:
                                pending = None
                            if name == 'probe_region':
                                attempted.add(name)
                                probe = json.loads(result['content'])
                                if self.grounding_mode == 'candidate':
                                    compact = probe.get('candidate_bindings') or []
                                    usable = [item for item in compact
                                              if item.get('data_range') and item.get('record_count', 0)]
                                    if len(usable) == 1:
                                        selected = candidate_registry.get(usable[0]['candidate_id'])
                                        if selected:
                                            binding = dict(selected)
                                            binding['binding_id'] = f"{binding['sheet']}!{binding['header_cell']}"
                                            binding['scope'] = 'all_records'
                                            binding['requested_range'] = None
                                            binding['exclude_labels'] = []
                                            binding['python'] = f"values = context.values({binding['binding_id']!r})"
                                            bindings[:] = [b for b in bindings
                                                           if b['binding_id'] != binding['binding_id']]
                                            bindings.append(binding)
                                            event['binding_ids'] = [binding['binding_id']]
                                            event['candidate_auto_selected'] = binding['candidate_id']
                                            feedback.append('One candidate was registered automatically. Use its binding_id in Python.')
                                    elif len(usable) > 1:
                                        pending = 'select_binding'
                                        feedback.append('Select one or more candidate_ids from candidate_bindings. '
                                                         'Do not run another probe for this region.')
                                    else:
                                        event['candidate_unavailable'] = True
                                        feedback.append('candidate_unavailable. Continue with ordinary Python inspection.')
                                if (grounding and self.grounding_mode != 'candidate' and not bindings
                                        and 'resolve_binding' not in attempted
                                        and (structural_task or probe.get('requires_binding'))
                                        and probe.get('header_candidates')):
                                    pending = 'resolve_binding'
                                    feedback.append('Copy one header_path. Include other metrics in additional_paths '
                                                    'as separate paths. Apply row filters in Python.')
                            elif name in ('resolve_binding', 'select_binding'):
                                attempted.add(name)
                                response_data = json.loads(result['content'])
                                if name == 'select_binding':
                                    resolved = []
                                    for candidate_id in response_data.get('candidate_ids', []):
                                        if candidate_id not in candidate_registry:
                                            continue
                                        binding = dict(candidate_registry[candidate_id])
                                        binding['binding_id'] = f"{binding['sheet']}!{binding['header_cell']}"
                                        binding['scope'] = 'all_records'
                                        binding['requested_range'] = None
                                        binding['exclude_labels'] = []
                                        binding['candidate_mode'] = True
                                        binding['python'] = f"values = context.values({binding['binding_id']!r})"
                                        resolved.append(binding)
                                    if not resolved:
                                        raise ValueError('candidate_id_invalid: selection returned no registered candidates')
                                else:
                                    resolved = response_data.get('bindings') or [response_data]
                                ids = [b['binding_id'] for b in resolved]
                                bindings[:] = [b for b in bindings if b['binding_id'] not in ids]
                                bindings.extend(resolved)
                                # An earlier KeyError can now be fixed by a newly registered ID.
                                failed_actions.clear()
                                event['binding_ids'] = ids
                                if len(resolved) == 1:
                                    event.update(binding_id=ids[0], data_range=resolved[0]['data_range'],
                                                 record_count=resolved[0]['record_count'])
                                feedback.append(f'Use context.values(id) with these IDs: {ids}. '
                                                'For other columns use openpyxl. No import is needed.')
                                if 'execute_python' not in attempted:
                                    pending = 'execute_python'
                                if verify_bindings:
                                    feedback.append('For full-column aggregates, call context.report_result '
                                                    'with your numeric result, operation and IDs in this execution.')
                            if name == 'read_excel_region':
                                try:
                                    observation = json.loads(result['content'])
                                except (TypeError, ValueError):
                                    observation = {}
                                if not isinstance(observation, dict):
                                    observation = {}
                                hints = observation.get('region_probe') or {}
                                if ('probe_region' in available_names and 'probe_region' not in attempted
                                        and (observation.get('merged_ranges') or hints.get('possible_totals')
                                             or hints.get('repeated_labels') or observation.get('repeated_headers'))):
                                    pending = 'probe_region'
                                inferred = (required_views(observation=observation)
                                            if self.agent_policy == 'legacy' else {})
                                added = {key: value for key, value in inferred.items()
                                         if key in available_names and key not in required}
                                required.update(added)
                                if added:
                                    event['required_views_added'] = added
                                    if missing_views():
                                        feedback.append(evidence_reminder())
                        if name == 'execute_python' and not failed and bindings and verify_bindings:
                            current = events[call_start:]
                            access = binding_access_report(current, bindings, 'exploration')
                            result_check = binding_result_report(current, bindings, 'exploration')
                            event.update(binding_access_report=access, binding_result_report=result_check)
                            if access['errors'] or result_check['errors']:
                                feedback.append('Check the conflicting calculation before submission. '
                                                'Recompute only the affected metric. ' + json.dumps(
                                                    access['errors'] + result_check['errors'], ensure_ascii=False))
                            elif 'binding_not_used' in access['warnings'] and not any(
                                    e.get('binding_access_report') for e in events[:call_start]):
                                feedback.append('Some bindings were not read in this call. Use context.values(id) '
                                                'if relevant. You can continue with verified direct coordinates.')
                        if failed:
                            detail = utils.concise_python_output(
                                raw_output if raw_output is not None else result['content'], 900)
                            failed_actions[action] = detail
                            feedback.append('The last Python call FAILED. Its output is not a final result. '
                                            'Read the exception and change the offending operation.\n' + detail)
                        elif name == 'execute_python':
                            # A successful call can repair session state for an older action.
                            failed_actions.clear()
                        elif name in ('read_excel_region', 'convert_excel_to_latex', 'convert_excel_to_image'):
                            if action in seen_reads:
                                avoid_tool = name
                                feedback.append('This exact region has already been observed. Its values are '
                                                'above. For the next step choose another tool or submit; '
                                                'do not repeat the same read.')
                            seen_reads.add(action)
                        observed = observed or not failed
                        if not failed:
                            observation_id = 'obs_' + str(sum(e.get('observation_id') is not None for e in events) + 1)
                            event['observation_id'] = observation_id
                            try:
                                payload = json.loads(result['content'])
                            except (ValueError, TypeError):
                                payload = None
                            if isinstance(payload, dict):
                                payload['observation_id'] = observation_id
                                result['content'] = json.dumps(payload, ensure_ascii=False)
                            else:
                                result['content'] = f'[{observation_id}] ' + result['content']
                            event['result'] = result['content']
                            if agenda:
                                agenda.observe(observation_id, name, arguments)
                    except utils.ScreenshotServiceUnavailable as error:
                        messages.append(dict(role='tool', tool_call_id=call['id'], content=str(error)))
                        events.append(dict(event, status='blocked_external_service', error=str(error)))
                        raise
                    except Exception as error:
                        trial_failed(error)
                        if name in structure_names and name in available_names:
                            attempted.add(name)
                            structure_failures += 1
                            if name == pending:
                                pending = None
                            # Allow a changed path immediately after a candidate conflict.
                            if name == 'probe_region':
                                avoid_tool = name
                            event['fallback'] = 'inspect_in_python'
                            if structure_failures >= 2:
                                pending = 'execute_python'
                            feedback.append('Use Python to inspect the relevant cells directly or refine the selection.')
                        if (name == 'read_excel_region' and '400 cells' in str(error)
                                and 'probe_region' in available_names and 'probe_region' not in attempted):
                            pending = 'probe_region'
                        if agenda and name == 'submit_result':
                            agenda.update(dict(reopen=[dict(id='g0', reason='Submission failed: ' + str(error)[:250])]))
                        result = dict(role='tool', tool_call_id=call['id'],
                                      content=json.dumps(dict(error=str(error)), ensure_ascii=False))
                        event.update(status='error', error=str(error))
                        if not invoked and name != 'submit_result' and len(message['tool_calls']) == 1:
                            # Invalid arguments were never run. Archive this exchange;
                            # the explicit feedback below is sufficient for correction.
                            message['_request_excluded'] = True
                            result['_request_excluded'] = True
                        feedback.append('The last tool call FAILED: ' + str(error)[:1200]
                                        + '\nCorrect the arguments or choose another tool. Do not repeat the same action.')
                    messages.append(result)
                    events.append(event)
                # All function calls need acknowledgements before any new user/image message.
                messages.extend(images)
                if feedback:
                    messages.append(dict(role='user', content='\n\n'.join(feedback)))
                if agenda:
                    messages.append(dict(role='user', content=agenda.reminder()))
                save('running')
            if repair:
                raise RuntimeError('Targeted trial repair failed, see submission feedback')
            raise RuntimeError(f'Tool loop reached its {self.max_turns}-turn limit without a final submission')
        except utils.ScreenshotServiceUnavailable:
            save('blocked_external_service')
            raise
        except Exception:
            save('failed')
            raise
        finally:
            client.close()


def resolve_run_name(args, dataset=None):
    """Use an explicit result directory name, or preserve the legacy suffix rules."""
    explicit = getattr(args, 'run_name', None)
    if explicit is not None:
        if not re.fullmatch(r'[a-z0-9][a-z0-9_.-]*', explicit):
            raise ValueError('run_name must start with a lowercase letter or digit and contain only a-z, 0-9, _, ., -')
        return explicit
    suffix = 'single_agent' + ('_' + args.suffix if args.suffix else '')
    if dataset and dataset != 'spreadsheet':
        suffix = dataset + '_' + suffix
    if args.top_p != 1.0 or args.temperature != 0:
        suffix += f'_{args.top_p}_{args.temperature}'
    features = feature_options(args, dataset)
    if features['enable_region_probe']:
        suffix += '_probe'
    if features['grounding_mode'] != 'off':
        suffix += '_' + features['grounding_mode']
    if features['enable_execution_verification']:
        suffix += '_ecv'
    if features['strict_execution_verification']:
        suffix += '_strict'
    if features['enable_output_audit']:
        suffix += '_output_audit'
    return suffix


def add_agent_arguments(parser):
    parser.add_argument('--model_name', help='Model ID; overrides SPREADSHEET_MODEL_NAME and MODEL_NAME.')
    parser.add_argument('--api_key', help='Defaults to API_KEY; none/null disables authentication.')
    parser.add_argument('--run_name', help='Exact directory name under src/outs; overrides --suffix and automatic prefixes.')
    parser.add_argument('--agent_policy', choices=['legacy', 'autonomous', 'agenda'], default='agenda')
    parser.add_argument('--enable_region_probe', action='store_true')
    parser.add_argument('--grounding_mode', choices=['off', 'header', 'hierarchical', 'candidate'], default='off')
    parser.add_argument('--enable_execution_verification', action='store_true',
                        help='Record binding execution consistency checks.')
    parser.add_argument('--strict_execution_verification', action='store_true',
                        help='Turn deterministic execution-consistency mismatches into hard trial failures.')
    parser.add_argument('--enable_output_audit', action='store_true',
                        help='Audit final spreadsheet or text artifacts independently of ECV.')
    parser.add_argument('--workers', type=int, default=2)
    parser.add_argument('--max_turns', type=int, default=20)
    parser.add_argument('--max_tokens', type=int, default=4096)
    parser.add_argument('--excel2image_url', default='127.0.0.1:18007')
    parser.add_argument('--thinking', action=argparse.BooleanOptionalAction, default=False)
    parser.add_argument('--save_images', action=argparse.BooleanOptionalAction, default=True,
                        help='Save images referenced by logged conversations (default: enabled).')


def record_run(out_dir, args, tasks, dataset='spreadsheet', data_dir=None):
    """Save a reproducible config; credentials never enter the experiment files."""
    from datetime import datetime
    from zoneinfo import ZoneInfo
    from ..run_store import LOG_POLICY, save_json
    if Path(out_dir).exists() and any(Path(out_dir).iterdir()):
        raise FileExistsError('Experiment directory already exists; choose a new run_name. Runs are not resumed.')
    workers = getattr(args, 'workers', 2)
    turns = getattr(args, 'max_turns', 20)
    tokens = getattr(args, 'max_tokens', 4096)
    if min(workers, turns, tokens) < 1:
        raise ValueError('workers, max_turns and max_tokens must be positive')
    policy = getattr(args, 'agent_policy', 'agenda')
    features = feature_options(args, dataset)
    qa = dataset in ('realhit', 'realhit_complex_800')
    source_root = Path(__file__).resolve().parents[2]
    data_root = Path(data_dir) if data_dir else source_root / 'data'
    metadata = data_root / {
        'verified': 'spreadsheet_400.json',
        'spreadsheet_400': 'spreadsheet_400.json',
        'spreadsheet_400_complex': 'spreadsheet_400_complex.json',
        'all_912_clean': 'spreadsheet_clean.json',
        'verified_400_clean': 'spreadsheet_400_clean.json',
        'spreadsheet': 'spreadsheet.json',
        'realhit': 'realhit.json',
        'realhit_complex_800': 'realhit_complex_800.json',
    }[dataset]
    paths = set()
    for task in tasks:
        if not isinstance(task, dict) or 'real_dir' not in task:
            continue
        folder = Path(task['real_dir'])
        if dataset in ('realhit', 'realhit_complex_800'):
            paths.add(folder / (task['FileName'] + '.xlsx'))
            if task['QuestionType'] == 'Structure Comprehending':
                paths.add(folder / (task['FileName'] + '_swap.xlsx'))
        else:
            for case in task.get('test_cases', []):
                paths.add(folder / case['input_file'])
    files, missing = [], []
    for path in sorted(paths):
        if path.is_file():
            files.append((str(path.resolve()), hashlib.sha256(path.read_bytes()).hexdigest()))
        else:
            missing.append(str(path.resolve()))
    implementation = {}
    for folder, dirs, names in os.walk(source_root):
        dirs[:] = sorted(d for d in dirs if d not in ('data', 'outs', '__pycache__'))
        for name in sorted(names):
            if name.endswith('.py'):
                path = Path(folder) / name
                implementation[str(path.relative_to(source_root))] = hashlib.sha256(path.read_bytes()).hexdigest()
    launcher = source_root / 'code_exec_docker/start_jupyter_server.sh'
    implementation[str(launcher.relative_to(source_root))] = hashlib.sha256(launcher.read_bytes()).hexdigest()
    config = dict(format_version=3,
                  model=utils.resolve_model_name(getattr(args, 'model_name', None)),
                  base_url=utils.api_base_url(getattr(args, 'url', os.getenv('MODEL_API_URL', 'http://10.26.33.94:8881/v1'))),
                  parameters=dict(agent_policy=policy, **features, workers=workers, max_turns=turns, max_tokens=tokens,
                                  thinking=getattr(args, 'thinking', False), temperature=getattr(args, 'temperature', 0),
                                  top_p=getattr(args, 'top_p', 1), save_images=getattr(args, 'save_images', True),
                                  eval_version=getattr(args, 'eval_version', 'augment') if not qa else None),
                  services=dict(code_exec_url=getattr(args, 'code_exec_url', '127.0.0.1:18087'),
                                excel2image_url=getattr(args, 'excel2image_url', '127.0.0.1:18007')),
                  data=dict(dataset=dataset, metadata=str(metadata.resolve()),
                            metadata_sha256=hashlib.sha256(metadata.read_bytes()).hexdigest() if metadata.exists() else None,
                            task_ids=[str(t['id']) if isinstance(t, dict) else str(t) for t in tasks],
                            file_count=len(files), missing_files=missing,
                            files_sha256=hashlib.sha256(json.dumps(files).encode()).hexdigest()),
                  code=dict(files_sha256=implementation,
                            version=hashlib.sha256(json.dumps(implementation, sort_keys=True).encode()).hexdigest()),
                  system_prompt=system_prompt_for(policy, **features, workbook=not qa),
                  log_policy=LOG_POLICY,
                  execution_policy='Original data directories mounted in Docker; fresh formal kernels; final outputs in spreadsheet/')
    if qa:
        config['execution_policy'] = 'Independent QA conversations on the original and swapped inputs as applicable'
    elif (features['enable_region_probe'] or features['grounding_mode'] != 'off'
          or features['enable_execution_verification'] or features['enable_output_audit']):
        config['execution_policy'] = 'Single staged input per kernel, temporary trial outputs, formal outputs in spreadsheet/'
    signature = hashlib.sha256(json.dumps(config, sort_keys=True).encode()).hexdigest()
    target = Path(out_dir) / 'config.json'
    save_json(dict(config, signature=signature, status='running',
                   created_at=datetime.now(ZoneInfo('Asia/Shanghai')).isoformat()), target)


def preflight(args):
    # A listening port or GET 405 alone cannot prove Excel can render an image.
    import tempfile
    from openpyxl import Workbook
    with tempfile.TemporaryDirectory() as folder:
        path = Path(folder) / 'screenshot_preflight.xlsx'
        book = Workbook()
        book.active.title = 'HealthCheck'
        book.active['A1'] = 'SCREENSHOT_PREFLIGHT'
        book.save(path)
        book.close()
        observation = utils.convert_excel_to_image(
            dict(question='Check screenshot transport before starting the experiment',
                 path='/mnt/data/input/' + path.name, sheet_name='HealthCheck', range='A1:B2'),
            mount_dir={folder: '/mnt/data/input'}, excel2image_url=args.excel2image_url)
        if not observation.get('image_message'):
            raise utils.ScreenshotServiceUnavailable('Screenshot preflight did not return an image')
    response = requests.get(utils.api_base_url(args.url) + '/models',
                            headers=utils.api_headers(getattr(args, 'api_key', None)), timeout=(5, 15))
    response.raise_for_status()
    model = utils.resolve_model_name(getattr(args, 'model_name', None))
    if model not in {entry['id'] for entry in response.json()['data']}:
        raise RuntimeError(f'Model {model} is not served at {args.url}')
    with ClientJupyterKernel(args.code_exec_url, {}) as client:
        output = client.execute('print("SINGLE_AGENT_EXECUTOR_OK")')
    if 'SINGLE_AGENT_EXECUTOR_OK' not in output:
        raise RuntimeError(f'Python executor preflight failed: {output}')
