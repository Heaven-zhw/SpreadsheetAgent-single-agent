"""Deterministic execution-consistency checks for semantic bindings."""
import json
import re


_ACCESS_RE = re.compile(r'__BIND_ACCESS__(\{.*?\})__')
_RESULT_RE = re.compile(r'__BIND_RESULT__(\{.*?\})__')


def collect_binding_access(output, events, stage):
    """Remove access markers and archive the ranges used by context.read/ref."""
    accesses = []

    def record(match):
        try:
            access = json.loads(match.group(1))
        except (TypeError, ValueError):
            access = {'error': 'invalid_access_marker'}
        accesses.append(access)
        return ''

    cleaned = _ACCESS_RE.sub(record, str(output))
    for access in accesses:
        events.append(dict(kind='binding_access', stage=stage, **access))
    results = []

    def record_result(match):
        try:
            result = json.loads(match.group(1))
        except (TypeError, ValueError):
            result = {'status': 'invalid_result_marker'}
        results.append(result)
        return ''

    cleaned = _RESULT_RE.sub(record_result, cleaned)
    for result in results:
        events.append(dict(kind='binding_result', stage=stage, **result))
    return cleaned


def binding_access_report(events, bindings, stage):
    """Check that confirmed bindings were actually read and remained usable."""
    expected = {binding.get('binding_id'): binding for binding in bindings
                if binding.get('binding_id')}
    if not expected:
        return dict(stage=stage, status='not_applicable', expected_bindings=[], accessed_bindings=[],
                    missing_bindings=[], accesses=[], alignment={'aligned': None, 'rows_by_binding': {}},
                    errors=[], warnings=[])
    actual = [event for event in events
              if event.get('kind') == 'binding_access' and event.get('stage') == stage]
    actual_ids = {event['binding_id'] for event in actual if isinstance(event.get('binding_id'), str)}
    errors, warnings = [], []
    missing = sorted(set(expected) - actual_ids)
    if missing:
        # Direct openpyxl reads and exploratory alternatives produce no context markers.
        warnings.append('binding_not_used')
    for event in actual:
        binding = expected.get(event.get('binding_id'))
        if binding is None:
            errors.append('unknown_binding_access')
            continue
        count = event.get('record_count')
        if not isinstance(count, int) or count < 1:
            warnings.append('empty_binding_access')
        if isinstance(count, int) and count != binding.get('record_count'):
            warnings.append('binding_record_count_changed')
        if event.get('data_range') and event.get('data_range') != binding.get('data_range'):
            warnings.append('binding_range_changed')
        if event.get('candidate_id') != binding.get('candidate_id'):
            warnings.append('candidate_id_changed')
        if event.get('excel_rows') and binding.get('excel_rows'):
            if event['excel_rows'] != binding['excel_rows']:
                warnings.append('excel_rows_changed')
    rows_by_binding = {event.get('binding_id'): event.get('excel_rows', []) for event in actual
                       if event.get('binding_id')}
    row_values = [tuple(rows) for rows in rows_by_binding.values() if rows]
    alignment = dict(aligned=(len(set(row_values)) <= 1 if row_values else None),
                     rows_by_binding=rows_by_binding)
    if alignment['aligned'] is False:
        warnings.append('multi_column_row_misalignment')
    return dict(stage=stage, expected_bindings=sorted(expected), accessed_bindings=sorted(actual_ids),
                missing_bindings=missing,
                accesses=actual, alignment=alignment, errors=sorted(set(errors)), warnings=sorted(set(warnings)))


def binding_result_report(events, bindings, stage):
    """Check one Python execution. Keep only the last claim for each calculation."""
    expected = {binding.get('binding_id'): binding for binding in bindings
                if binding.get('binding_id')}
    if not expected:
        return dict(stage=stage, status='not_applicable', alignment={'aligned': None}, errors=[], warnings=[])
    accesses = [event for event in events
                if event.get('kind') == 'binding_access' and event.get('stage') == stage]
    results = {}
    for event in events:
        if event.get('kind') == 'binding_result' and event.get('stage') == stage:
            key = (event.get('operation'), tuple(event.get('binding_ids', [])))
            results[key] = event
    errors, warnings = [], []
    for access in accesses:
        binding = expected.get(access.get('binding_id'))
        if binding is None:
            continue
        if not access.get('data_range') or not isinstance(access.get('record_count'), int):
            warnings.append(dict(type='invalid_binding_access', binding_id=access.get('binding_id')))
        elif access.get('data_range') != binding.get('data_range'):
            warnings.append(dict(type='binding_range_changed', binding_id=access.get('binding_id'),
                                 declared=binding.get('data_range'), actual=access.get('data_range')))
    for result in results.values():
        if result.get('status') == 'mismatch':
            warnings.append(dict(type='binding_result_mismatch', operation=result.get('operation'),
                                 binding_ids=result.get('binding_ids', []),
                                 candidate_ids=result.get('candidate_ids', []),
                                 claimed=result.get('claimed'), expected=result.get('expected')))
        if result.get('status') == 'unverified':
            warnings.append(dict(type='binding_result_unverified', operation=result.get('operation'),
                                 reason=result.get('verification_reason'),
                                 aligned=result.get('aligned')))
    return dict(stage=stage, errors=errors, warnings=warnings)
