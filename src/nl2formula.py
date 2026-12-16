"""NL2Formula entry point: native extraction, formula solving, scoring and resume."""
import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
import hashlib
import json
import os

import requests
from tqdm import tqdm

from core.extractor import EXTRACTOR
from core.nl2formula import COORDINATES, DEFAULT_DATA, prepare_table, read_structure, read_tasks
from core.solver.nl2formula import NL2FormulaSolver
from core.eval.nl2formula import summarize
from core.utils import load_checkpoints, save_checkpoint, save_json_atomic


def is_complete(result):
    return bool(result and result.get('error') is None and result.get('solution')
                and isinstance(result.get('eval'), dict))


def preflight(args):
    url = f'http://{args.url}/v1/models'
    response = requests.get(url, timeout=(5, 15))
    response.raise_for_status()
    model = os.getenv('SPREADSHEET_MODEL_NAME', 'Qwen3.5-9B')
    if model not in {entry['id'] for entry in response.json()['data']}:
        raise RuntimeError(f'Model {model} not served at {url}')
    response = requests.post(f'http://{args.code_exec_url}/execute',
                             json=dict(convid='nl2formula_preflight', mount_dir={},
                                       code='print("NL2FORMULA_EXECUTOR_OK")'), timeout=(5, 90))
    response.raise_for_status()
    if 'NL2FORMULA_EXECUTOR_OK' not in response.json().get('result', ''):
        raise RuntimeError('Python execution preflight failed')


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--stage', choices=['prepare', 'extract', 'solve', 'all'], default='all')
    parser.add_argument('--data', type=Path, default=DEFAULT_DATA)
    selection = parser.add_mutually_exclusive_group()
    selection.add_argument('--task_ids', nargs='+')
    selection.add_argument('--limit', type=int)
    parser.add_argument('--url', default='10.26.35.171:33370')
    parser.add_argument('--vision_url')
    parser.add_argument('--excel2image_url', default='127.0.0.1:8007')
    parser.add_argument('--code_exec_url', default='127.0.0.1:18084')
    parser.add_argument('--extractor', choices=['yaml_desc', 'yaml_desc_latex'], default='yaml_desc')
    parser.add_argument('--extract_suffix', default='qwen35_9b_nothink_nl2formula_v1')
    parser.add_argument('--suffix', default='smoke_v1')
    parser.add_argument('--workers', type=int, default=2)
    parser.add_argument('--temperature', type=float, default=0)
    parser.add_argument('--top_p', type=float, default=1)
    args = parser.parse_args()
    if args.workers < 1 or (args.limit is not None and args.limit < 1):
        parser.error('workers and limit must be positive')
    tasks = read_tasks(args.data, args.task_ids, args.limit)
    source_hash = tasks[0]['source_sha256']
    # Input cache identity includes the original file bytes, not only a display name.
    inputs = args.data.resolve().parent / 'inputs' / source_hash[:16]
    for task in tasks:
        task.update(prepare_table(task, inputs))
    root = Path(__file__).resolve().parent
    out = root / 'outs' / f'nl2formula_{args.suffix}'
    out.mkdir(parents=True, exist_ok=True)
    structure_suffix = f'{args.extractor}_{args.extract_suffix}'
    config = dict(source_sha256=source_hash, task_ids=[t['id'] for t in tasks],
                  extractor=structure_suffix, temperature=args.temperature, top_p=args.top_p,
                  model=os.getenv('SPREADSHEET_MODEL_NAME', 'Qwen3.5-9B'), max_tokens=4096,
                  thinking=False, scoring_backend='FormulaSPIN FormulaSimulator')
    signature = hashlib.sha256(json.dumps(config, sort_keys=True).encode()).hexdigest()
    manifest = out / 'manifest.json'
    if manifest.exists() and json.loads(manifest.read_text())['signature'] != signature:
        raise ValueError('Existing run has different data/configuration; choose another --suffix')
    save_json_atomic(dict(config, signature=signature, source_path=str(args.data.resolve()),
                          inputs=str(inputs), coordinates=COORDINATES), manifest)
    if args.stage == 'prepare':
        print(f'Prepared {len(tasks)} questions from {len({t["table_id"] for t in tasks})} tables')
        return
    try:
        preflight(args)
    except Exception as error:
        save_json_atomic(dict(stage='blocked_services', error=str(error)), out / 'stage.json')
        raise
    if args.stage in ('extract', 'all'):
        save_json_atomic(dict(stage='extracting'), out / 'stage.json')
        extractor = EXTRACTOR[args.extractor](
            url=args.url, vision_url=args.vision_url or args.url,
            excel2image_url=args.excel2image_url, code_exec_url=args.code_exec_url,
            temperature=args.temperature, top_p=args.top_p, suffix=structure_suffix)
        # A task-specific clarification; native class, tool set and loop remain unchanged.
        extractor.prompt += '\n\nInput representation:\n' + COORDINATES
        unique = {t['table_id']: t for t in tasks}
        with ThreadPoolExecutor(max_workers=args.workers) as pool:
            futures = [pool.submit(extractor, task) for task in unique.values()]
            for future in tqdm(as_completed(futures), total=len(futures), desc='Extracting tables'):
                future.result()
    # Never score an incomplete structure as a completed extraction.
    invalid = []
    for task in {t['table_id']: t for t in tasks}.values():
        try:
            read_structure(task['real_dir'], structure_suffix)
        except Exception as error:
            invalid.append(dict(table_id=task['table_id'], error=str(error)))
    if invalid:
        save_json_atomic(dict(stage='incomplete_structures', invalid=invalid), out / 'stage.json')
        raise RuntimeError(f'{len(invalid)} tables lack a complete final structure; rerun extraction')
    if args.stage == 'extract':
        save_json_atomic(dict(stage='extracted'), out / 'stage.json')
        return

    solver = NL2FormulaSolver(args.url, args.code_exec_url, structure_suffix,
                             args.temperature, args.top_p)
    cached = load_checkpoints(out, 'nl2formula')
    results = {t['id']: cached[t['id']] for t in tasks if t['id'] in cached}

    def save():
        completed = sum(is_complete(r) for r in results.values())
        save_json_atomic(dict(total=len(tasks), recorded=len(results), completed=completed,
                              remaining=len(tasks) - completed), out / 'progress.json')
        save_json_atomic(summarize(results.values(), len(tasks)), out / 'accuracy.json')

    save_json_atomic(dict(stage='solving'), out / 'stage.json')
    pending = [t for t in tasks if not is_complete(results.get(t['id']))]
    print(f'Resume: {len(tasks) - len(pending)}/{len(tasks)} finished; {len(pending)} to run', flush=True)
    save()
    with ThreadPoolExecutor(max_workers=args.workers) as pool:
        futures = {pool.submit(solver, task): task['id'] for task in pending}
        for future in tqdm(as_completed(futures), total=len(tasks),
                           initial=len(tasks) - len(pending), desc='Solving formulas'):
            result = future.result()
            save_checkpoint(result, out, 'nl2formula', result['id'])
            results[result['id']] = result
            save()
    save_json_atomic([results[t['id']] for t in tasks], out / 'eval.json')
    complete = all(is_complete(r) for r in results.values())
    save_json_atomic(dict(stage='finished' if complete else 'finished_with_errors'), out / 'stage.json')
    print(json.dumps(summarize(results.values(), len(tasks)), indent=2))


if __name__ == '__main__':
    main()
