"""Read-only scoring of existing Excel outputs in four fixed evaluation modes."""
import argparse
from concurrent.futures import ThreadPoolExecutor, ProcessPoolExecutor
from contextlib import nullcontext
import hashlib
import json
from pathlib import Path
from multiprocessing import get_context, util

from tqdm import tqdm

from core.datasets import spreadsheet_tasks
from core.eval.spreadsheet_modes import VERSIONS, aggregate_scores, evaluation_environment, score_workbooks
from core.eval.spreadsheet_recalc import FormulaCache, MODES, sha256
from core.run_store import save_json

DATA_ROOT = Path(__file__).resolve().parent / 'data'
DATASET_METADATA = {
    'spreadsheet': 'spreadsheet.json',
    'verified': 'spreadsheet_400.json',
    'spreadsheet_400': 'spreadsheet_400.json',
    'all_912_clean': 'spreadsheet_clean.json',
    'verified_400_clean': 'spreadsheet_400_clean.json',
}
_WORKER_CACHE = None


def _initialize_worker(soffice, version):
    global _WORKER_CACHE
    _WORKER_CACHE = FormulaCache(soffice=soffice, reuse_office=True)
    _WORKER_CACHE.version = version
    util.Finalize(None, _WORKER_CACHE.__exit__, args=(None, None, None), exitpriority=10)


def _evaluate_task_modes(payload):
    """Score one task's modes together, so both recalc rules see the same snapshot."""
    task, output, modes, soffice, version = payload
    return {mode: score_workbooks(task, output, eval_version=mode, cache=_WORKER_CACHE) for mode in modes}


def evaluate_run(results_dir, dataset, modes=('augment',), *, data_root=DATA_ROOT,
                 workers=4, overwrite=False, cache=None, soffice=None):
    root = Path(results_dir).resolve()
    output = root / 'spreadsheet'
    if not output.is_dir():
        raise FileNotFoundError(f'Original model outputs not found: {output}')
    if workers < 1 or any(mode not in VERSIONS for mode in modes):
        raise ValueError('Invalid workers or evaluation mode')
    for mode in modes:
        for name in (f'spreadsheet_eval_{mode}.json', f'spreadsheet_accuracy_{mode}.json'):
            if (root / name).exists() and not overwrite:
                raise FileExistsError(f'{root / name} already exists; --overwrite replaces only selected modes')
    tasks = spreadsheet_tasks(dataset, data_dir=Path(data_root))
    metadata = Path(data_root) / DATASET_METADATA[dataset]
    trace = root / 'spreadsheet.jsonl'
    metadata_hash, trace_hash = sha256(metadata), sha256(trace) if trace.is_file() else None
    needs_cache = any(mode in MODES for mode in modes)
    context = FormulaCache(soffice=soffice) if needs_cache and cache is None else nullcontext(cache)
    scores = {}
    with context as shared:
        if needs_cache:
            shared.require_engine()
        if len(modes) > 1 and workers > 1 and cache is None:
            # Workbook parsing is CPU-bound Python. Group modes by task in separate
            # processes, while keeping its shared recalc snapshot in one process.
            payloads = [(task, output, tuple(modes), shared.soffice if shared else None,
                         shared.version if shared else None) for task in tasks]
            with ProcessPoolExecutor(max_workers=workers, mp_context=get_context('spawn'),
                                     initializer=_initialize_worker,
                                     initargs=(shared.soffice if shared else None, shared.version if shared else None)) as pool:
                grouped = list(tqdm(pool.map(_evaluate_task_modes, payloads), total=len(tasks),
                                    desc=f'{root.name} four modes'))
            for mode in modes:
                environment = evaluation_environment(mode, shared)
                if mode in MODES:
                    environment['office_process_policy'] = 'private_profile_per_worker; close document after each calculateAll/save'
                environment.update(metadata_sha256=metadata_hash, source_jsonl_sha256=trace_hash)
                results = [dict(item[mode], evaluation_environment=environment) for item in grouped]
                save_json(results, root / f'spreadsheet_eval_{mode}.json')
                scores[mode] = aggregate_scores(results)
                save_json(scores[mode], root / f'spreadsheet_accuracy_{mode}.json')
            if trace.is_file() and sha256(trace) != trace_hash:
                raise RuntimeError('Original generation JSONL changed while scoring')
            return scores
        for mode in modes:
            environment = evaluation_environment(mode, shared)
            environment.update(metadata_sha256=metadata_hash, source_jsonl_sha256=trace_hash)

            def evaluate(task):
                result = score_workbooks(task, output, eval_version=mode, cache=shared)
                result['evaluation_environment'] = environment
                return result

            with ThreadPoolExecutor(max_workers=workers) as pool:
                results = list(tqdm(pool.map(evaluate, tasks), total=len(tasks),
                                    desc=f'{root.name} {mode}'))
            save_json(results, root / f'spreadsheet_eval_{mode}.json')
            scores[mode] = aggregate_scores(results)
            save_json(scores[mode], root / f'spreadsheet_accuracy_{mode}.json')
    if trace.is_file() and sha256(trace) != trace_hash:
        raise RuntimeError('Original generation JSONL changed while scoring')
    return scores


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--results_dir', required=True, type=Path)
    parser.add_argument('--dataset', choices=list(DATASET_METADATA), default='spreadsheet')
    parser.add_argument('--dataset_root', type=Path, default=DATA_ROOT)
    parser.add_argument('--eval_version', choices=VERSIONS, default='augment')
    parser.add_argument('--all_modes', action='store_true', help='Score all four modes with one shared recalculation cache')
    parser.add_argument('--eval_soffice', default=None)
    parser.add_argument('--workers', type=int, default=4)
    parser.add_argument('--overwrite', action='store_true')
    args = parser.parse_args()
    scores = evaluate_run(args.results_dir, args.dataset, VERSIONS if args.all_modes else (args.eval_version,),
                          data_root=args.dataset_root, workers=args.workers, overwrite=args.overwrite,
                          soffice=args.eval_soffice)
    print(json.dumps(scores, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
