"""File adapters for original SpreadsheetBench and its Verified release.

Only paths and test-case counts are adapted here; agents share the native solver.
"""
import json
from pathlib import Path


def _case_file(folder, index, identity, suffix):
    expected = folder / f'{index}_{identity}_{suffix}.xlsx'
    if expected.is_file():
        return expected
    candidates = sorted(p for p in folder.glob(f'{index}_*.xlsx')
                        if p.stem.rstrip().endswith('_' + suffix))
    return candidates[0] if len(candidates) == 1 else expected

def spreadsheet_tasks(dataset='spreadsheet', task_ids=None, data_dir=None):
    data_dir = Path(data_dir) if data_dir else Path(__file__).resolve().parents[1] / 'data'
    # The clean releases are materialized copies with one task directory per
    # ID.  Their metadata still keeps the upstream ``spreadsheet/<id>`` path,
    # so they need the same direct-directory handling as Verified.
    if dataset == 'all_912_clean':
        root = data_dir / 'spreadsheet_clean'
        metadata = data_dir / 'spreadsheet_clean.json'
        materialized = True
        verified_layout = False
    elif dataset == 'verified_400_clean':
        root = data_dir / 'spreadsheet_400_clean'
        metadata = data_dir / 'spreadsheet_400_clean.json'
        materialized = True
        verified_layout = True
    elif dataset == 'spreadsheet_400_complex':
        root = data_dir / 'spreadsheet_400_complex'
        metadata = data_dir / 'spreadsheet_400_complex.json'
        materialized = False
        verified_layout = True
    elif dataset in ('verified', 'spreadsheet_400'):
        root = data_dir / 'spreadsheet_400'
        metadata = data_dir / 'spreadsheet_400.json'
        materialized = False
        verified_layout = True
    else:
        root = data_dir
        metadata = root / 'spreadsheet.json'
        materialized = False
        verified_layout = False

    records = json.loads(metadata.read_text())
    selected = set(map(str, task_ids)) if task_ids else None
    known = {str(d['id']) for d in records}
    if selected and selected - known:
        raise ValueError(f'Unknown task IDs: {sorted(selected - known)}')

    tasks = []
    for record in records:
        record = dict(record)
        if selected and str(record['id']) not in selected:
            continue
        # Metadata retains its upstream "spreadsheet/<id>" value while
        # materialized releases store each task directly under their root.
        folder = (root / str(record['id']) if materialized or verified_layout
                  else root / record['spreadsheet_path'])
        if verified_layout:
            initial = [p for p in folder.glob('*.xlsx') if p.stem.endswith(('_init', '_initial'))
                       or p.stem in ('init', 'initial')]
            golden = [p for p in folder.glob('*.xlsx') if p.stem.endswith('_golden')
                      or p.stem == 'golden']
            if len(initial) != 1 or len(golden) != 1:
                raise ValueError(f'{folder}: expected one initial and one golden workbook')
            cases = [dict(input_file=initial[0].name, answer_file=str(golden[0]),
                          output_file=f"1_{record['id']}_output.xlsx")]
            # Keep dataset loading read-only. The solver mounts this original
            # task directory directly, following the baseline's execution layout.
        else:
            # Keep all three original cases, including missing files as failures.
            cases = [dict(input_file=_case_file(folder, i, record['id'], 'input').name,
                          answer_file=str(_case_file(folder, i, record['id'], 'answer')),
                          output_file=f"{i}_{record['id']}_output.xlsx") for i in range(1, 4)]
        tasks.append(dict(record, dataset=dataset, real_dir=str(folder),
                          input_file=cases[0]['input_file'], output_file=cases[0]['output_file'],
                          test_cases=cases))
    return tasks
