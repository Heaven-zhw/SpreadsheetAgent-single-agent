"""Small, model-updated agenda. Evidence references are checked, semantics are not."""
import copy
import json


TASK_UPDATE_SCHEMA = {
    'type': 'object', 'additionalProperties': False,
    'description': 'Update the task agenda using observations from EARLIER successful calls. '
                   'Add separate requirements, mark resolved goals done, or reopen mistaken goals.',
    'properties': {
        'add': {'type': 'array', 'maxItems': 8, 'items': {
            'type': 'object', 'additionalProperties': False,
            'properties': {'id': {'type': 'string'}, 'requirement': {'type': 'string'}},
            'required': ['id', 'requirement']}},
        'done': {'type': 'array', 'maxItems': 8, 'items': {
            'type': 'object', 'additionalProperties': False,
            'properties': {'id': {'type': 'string'}, 'summary': {'type': 'string'},
                           'evidence_ids': {'type': 'array', 'minItems': 1,
                                            'items': {'type': 'string'}}},
            'required': ['id', 'summary', 'evidence_ids']}},
        'reopen': {'type': 'array', 'maxItems': 8, 'items': {
            'type': 'object', 'additionalProperties': False,
            'properties': {'id': {'type': 'string'}, 'reason': {'type': 'string'}},
            'required': ['id', 'reason']}},
        'focus': {'type': 'string'}
    }
}


class TaskState:
    def __init__(self):
        self.goals = {'g0': dict(requirement='Complete every part of the original task and output format',
                                 status='pending', evidence_ids=[], summary='')}
        self.focus = 'g0'
        self.evidence = {}

    def update(self, patch):
        if not isinstance(patch, dict) or set(patch) - set(TASK_UPDATE_SCHEMA['properties']):
            raise ValueError('task_update must contain only add/done/reopen/focus')
        goals = copy.deepcopy(self.goals)
        for item in patch.get('add', []):
            identity, requirement = item['id'], item['requirement']
            if not isinstance(identity, str) or not identity.strip() or len(identity) > 24:
                raise ValueError('Goal id must be a short nonempty string')
            if not isinstance(requirement, str) or not requirement.strip() or len(requirement) > 300:
                raise ValueError('Use a nonempty requirement of at most 300 characters')
            if identity in goals and goals[identity]['requirement'] != requirement:
                raise ValueError('Do not overwrite a requirement; reopen it or use a new goal id')
            goals.setdefault(identity, dict(requirement=requirement, status='pending', evidence_ids=[], summary=''))
        if len(goals) > 9:
            raise ValueError('Keep at most 8 subgoals plus g0; combine small related requirements')
        for item in patch.get('done', []):
            identity, refs = item['id'], item['evidence_ids']
            if identity not in goals or not isinstance(refs, list) or not refs:
                raise ValueError('A completed goal needs an existing id and successful observation ids')
            if any(not isinstance(ref, str) or ref not in self.evidence for ref in refs):
                raise ValueError('Unknown or unsuccessful observation reference; failed calls are not evidence')
            summary = item['summary']
            if not isinstance(summary, str) or not summary.strip() or len(summary) > 350:
                raise ValueError('Provide a short resolution summary, including relevant coordinates')
            goals[identity].update(status='done', evidence_ids=list(refs), summary=summary)
        for item in patch.get('reopen', []):
            if item['id'] not in goals or not isinstance(item['reason'], str) or not item['reason'].strip():
                raise ValueError('Reopen an existing goal with a reason')
            goals[item['id']].update(status='pending', evidence_ids=[], summary=item['reason'][:350])
        focus = patch.get('focus', self.focus)
        if not isinstance(focus, str) or focus not in goals:
            raise ValueError('focus must reference an existing goal')
        self.goals, self.focus = goals, focus

    def observe(self, identity, name, arguments):
        self.evidence[identity] = dict(tool=name, **{
            key: arguments[key] for key in ('question', 'path', 'sheet_name', 'range') if key in arguments})

    def snapshot(self):
        return dict(focus=self.focus, goals=copy.deepcopy(self.goals), evidence=copy.deepcopy(self.evidence))

    def reminder(self):
        # Re-send the current state, not the full historical queue or tool output.
        return ('Current task agenda (model judgments, not verified truth): '
                + json.dumps(dict(focus=self.focus, goals=self.goals,
                                  recent_evidence=list(self.evidence)[-6:]), ensure_ascii=False)
                + '\nResolve a remaining information gap or execute a remaining requirement. '
                  'Update via task_update on the NEXT tool call; no extra planning call is needed. '
                  'Before submitting, account for every requirement. Do not invent completed work.')
