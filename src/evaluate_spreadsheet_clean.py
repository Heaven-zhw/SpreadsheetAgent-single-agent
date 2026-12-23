"""Filter an existing full SpreadsheetBench run and score its clean subset.

This script copies saved workbooks. It never calls the model or reruns a
solver. The clean input and golden files are read from ``src/data``.
"""
import argparse
from concurrent.futures import ProcessPoolExecutor, ThreadPoolExecutor
import json
from pathlib import Path
import shutil

from tqdm import tqdm

from core.datasets import spreadsheet_tasks
from core.eval.spreadsheet_modes import VERSIONS, aggregate_scores, evaluation_environment, score_workbooks
from core.eval.spreadsheet_recalc import FormulaCache, MODES, sha256
from core.run_store import save_json


SRC = Path(__file__).resolve().parent
DATA_ROOT = SRC / 'data'
DATASETS = {
    'all_912_clean': ('spreadsheet', 'spreadsheet_clean', 912, 800),
    'verified_400_clean': ('spreadsheet_400', 'spreadsheet_400_clean', 400, 376),
}


def _score_without_recalculation(job):
    """Score one task in a worker process for the non-recalculation modes.

    Workbook parsing is CPU-heavy and openpyxl does not release the GIL
    consistently.  A process pool keeps clean re-evaluation practical for the
    800-task release.  Recalculation modes continue to use the shared threaded
    FormulaCache below.
    """
    task, output_dir, eval_version = job
    return score_workbooks(task, output_dir, eval_version=eval_version, cache=None)


def read_records(path):
    records = json.loads(Path(path).read_text())
    if not isinstance(records, list) or any(not isinstance(row, dict) for row in records):
        raise ValueError(f'Expected a JSON list of records: {path}')
    return records


def read_trace(path):
    return [json.loads(line) for line in Path(path).read_text().splitlines() if line.strip()]


def default_output_root(source):
    if source.parent.name == 'outs':
        return source.parent
    return source.parent.parent


def validate_full_run(source, full_dataset, mode, expected_count, cases):
    tasks = spreadsheet_tasks(full_dataset, data_dir=DATA_ROOT)
    records = read_records(source / f'spreadsheet_eval_{mode}.json')
    ids = {str(task['id']) for task in tasks}
    by_id = {str(row['id']): row for row in records}
    if len(tasks) != expected_count or len(records) != len(by_id) or set(by_id) != ids:
        raise ValueError('Source experiment does not cover every unique ID in the full dataset')
    for task in tasks:
        row = by_id[str(task['id'])]
        bits, messages = row.get('test_case_results'), row.get('test_case_messages')
        if row.get('status') == 'failed' and (bits is None or messages is None):
            message = str(row.get('error') or 'Generation failed')
            bits = [0] * cases if bits is None else bits
            messages = [message] * cases if messages is None else messages
        if len(bits) != cases or len(messages) != cases or any(bit not in (0, 1) for bit in bits):
            raise ValueError(f'Incomplete per-case records: {task["id"]}')
    if not (source / 'spreadsheet').is_dir():
        raise FileNotFoundError(f'Original model outputs not found: {source / "spreadsheet"}')
    return tasks, by_id


def copy_outputs(source, output, tasks, overwrite=False):
    output.mkdir(parents=True, exist_ok=True)
    target_dir = output / 'spreadsheet'
    target_dir.mkdir(exist_ok=True)
    for task in tasks:
        for case in task['test_cases']:
            source_file = source / 'spreadsheet' / case['output_file']
            target_file = target_dir / case['output_file']
            if source_file.is_file():
                if target_file.exists() and not overwrite and sha256(target_file) != sha256(source_file):
                    raise FileExistsError(f'Existing clean output differs: {target_file}')
                if overwrite or not target_file.exists():
                    shutil.copy2(source_file, target_file)
            elif overwrite and target_file.exists():
                # Do not let an output from an older source run survive when
                # the current source run has no corresponding workbook.
                target_file.unlink()


def evaluate(args):
    clean_dataset = args.dataset
    full_dataset, output_dataset, full_count, clean_count = DATASETS[clean_dataset]
    source = args.results_dir.resolve()
    output_root = (args.output_root or default_output_root(source)).resolve()
    output = (args.output_dir or output_root / output_dataset / source.name).resolve()
    if output == source or source in output.parents or output in source.parents:
        raise ValueError('Clean results must be stored separately from the original experiment')
    eval_path = output / f'spreadsheet_eval_{args.eval_version}.json'
    accuracy_path = output / f'spreadsheet_accuracy_{args.eval_version}.json'
    if not args.overwrite and (eval_path.exists() or accuracy_path.exists()):
        raise FileExistsError(f'Clean scores already exist in {output}; use --overwrite')

    full_tasks, full_results = validate_full_run(
        source, full_dataset, args.eval_version, full_count,
        3 if full_dataset == 'spreadsheet' else 1,
    )
    clean_tasks = spreadsheet_tasks(clean_dataset, data_dir=Path(args.clean_data_root))
    if len(clean_tasks) != clean_count:
        raise ValueError(f'Expected {clean_count} clean tasks, got {len(clean_tasks)}')
    full_by_id = {str(task['id']): task for task in full_tasks}
    selected_ids = {str(task['id']) for task in clean_tasks}
    if not selected_ids <= set(full_by_id):
        raise ValueError('Clean dataset contains an ID absent from the full dataset')

    jobs = []
    for clean_task in clean_tasks:
        task = dict(clean_task)
        source_task = full_by_id[str(task['id'])]
        for field in ('instruction', 'instruction_type', 'answer_position', 'answer_sheet'):
            if task.get(field) != source_task.get(field):
                raise ValueError(f'Clean metadata changed for {task["id"]}: {field}')
        task.update(source_dataset=full_dataset, source_results_dir=str(source),
                    scoring_input='existing_full_dataset_outputs', output_dir=str(output / 'spreadsheet'))
        jobs.append(task)

    copy_outputs(source, output, jobs, overwrite=args.overwrite)
    trace_path = source / 'spreadsheet.jsonl'
    if trace_path.is_file():
        tasks_by_id = {str(task['id']): task for task in jobs}
        trace = []
        for record in read_trace(trace_path):
            task = tasks_by_id.get(str(record.get('id')))
            if task is None:
                continue
            item = dict(record)
            item.update(
                dataset=clean_dataset,
                source_dataset=full_dataset,
                source_results_dir=str(source),
                real_dir=task['real_dir'],
                output_dir=task['output_dir'],
                mount_dir={task['real_dir']: '/mnt/data/input', task['output_dir']: '/mnt/data/output'},
            )
            trace.append(item)
        (output / 'spreadsheet.jsonl').write_text(
            ''.join(json.dumps(item, ensure_ascii=False) + '\n' for item in trace)
        )
    context = FormulaCache(soffice=args.eval_soffice) if args.eval_version in MODES else None
    with context if context is not None else _NullContext() as cache:
        if cache is not None:
            cache.require_engine()
        environment = evaluation_environment(args.eval_version, cache) if cache is not None else evaluation_environment(args.eval_version, None)

        def score(task):
            result = score_workbooks(task, output / 'spreadsheet',
                                     eval_version=args.eval_version, cache=cache)
            result['evaluation_environment'] = environment
            return result

        if args.eval_version in MODES:
            # FormulaCache owns shared locks and a LibreOffice session, so its
            # scoring path must stay in the current process.
            with ThreadPoolExecutor(max_workers=args.workers) as pool:
                results = list(tqdm(pool.map(score, jobs), total=len(jobs),
                                    desc=f'{clean_dataset} {source.name}'))
        else:
            process_jobs = [(task, str(output / 'spreadsheet'), args.eval_version)
                            for task in jobs]
            with ProcessPoolExecutor(max_workers=args.workers) as pool:
                results = list(tqdm(pool.map(_score_without_recalculation, process_jobs),
                                    total=len(jobs), desc=f'{clean_dataset} {source.name}'))
            for result in results:
                result['evaluation_environment'] = environment
    scores = aggregate_scores(results)
    output.mkdir(parents=True, exist_ok=True)
    save_json(results, eval_path)
    save_json(scores, accuracy_path)
    print(json.dumps(scores, ensure_ascii=False, indent=2))
    print(f'{clean_dataset}: {len(results)} tasks; results: {output}')


class _NullContext:
    def __enter__(self):
        return None

    def __exit__(self, *exc):
        return False


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--dataset', choices=DATASETS, required=True)
    parser.add_argument('--results_dir', type=Path, required=True,
                        help='Full-dataset experiment directory under src/outs')
    parser.add_argument('--eval_version', choices=VERSIONS, default='augment')
    parser.add_argument('--dataset_root', type=Path, default=DATA_ROOT,
                        help='Directory containing spreadsheet_clean*.json and clean workbook folders')
    parser.add_argument('--output_root', type=Path, default=None,
                        help='Clean result root, defaulting to the source experiment\'s outs directory')
    parser.add_argument('--output_dir', type=Path, default=None)
    parser.add_argument('--eval_soffice', default=None)
    parser.add_argument('--workers', type=int, default=4)
    parser.add_argument('--overwrite', action='store_true')
    args = parser.parse_args()
    args.clean_data_root = args.dataset_root
    if args.workers < 1:
        raise ValueError('--workers must be at least 1')
    evaluate(args)


if __name__ == '__main__':
    main()
