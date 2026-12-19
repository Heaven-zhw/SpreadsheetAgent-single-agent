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
    verified = dataset in ('verified', 'spreadsheet_400', 'spreadsheet_400_complex')
    if dataset == 'spreadsheet_400_complex':
        root = data_dir / 'spreadsheet_400_complex'
        metadata = data_dir / 'spreadsheet_400_complex.json'
    elif verified:
        root = data_dir / 'spreadsheet_400'
        metadata = data_dir / 'spreadsheet_400.json'
    else:
        root = data_dir
        metadata = root / 'spreadsheet.json'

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
        # Verified metadata retains its upstream "spreadsheet/<id>" value;
        # the local clean release is stored directly at spreadsheet_400/<id>.
        folder = root / str(record['id']) if verified else root / record['spreadsheet_path']
        if verified:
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
