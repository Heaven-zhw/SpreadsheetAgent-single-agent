import os
import argparse
import traceback

from core.utils import load_jsonl
from core.run_store import save_results, save_json, run_tasks, finish_run
from core.eval.realhit import aggregate_results, build_eval_entry, is_format_valid
from core.solver.realhit import RealHiTSolver
from core.solver.single_agent import add_agent_arguments, record_run, preflight, resolve_run_name

repo_dir = os.path.abspath(os.path.dirname(__file__))

def get_dataset():
    dataset_name = getattr(args, 'dataset', 'realhit')
    data = load_jsonl(os.path.join(repo_dir, 'data', dataset_name + '.json'))
    selected = set(map(str, getattr(args, "task_ids", None) or []))
    known = {str(d["id"]) for d in data["queries"]}
    if selected - known:
        raise ValueError(f"Unknown task IDs: {sorted(selected - known)}")

    outs = []
    for d in data['queries']:
        if selected and str(d['id']) not in selected:
            continue
        d = dict(d)
        real_dir = os.path.join(repo_dir, 'data', 'realhit_complex_800' if dataset_name == 'realhit_complex_800' else 'realhit')
        d.update(dict(
            real_dir=real_dir,
            mount_dir={real_dir: "/mnt/data/input"},
        ))
        outs.append(d)
    
    return outs

def save_summary(out_dir, results):
    save_json([build_eval_entry(r) for r in results], os.path.join(out_dir, 'realhit_eval.json'))
    save_json(aggregate_results(results), os.path.join(out_dir, 'realhit_score.json'))


def solution():
    out_dir = os.path.join(repo_dir, 'outs', args.suffix)
    data = get_dataset()
    save_images = getattr(args, 'save_images', True)
    record_run(out_dir, args, data, dataset=getattr(args, 'dataset', 'realhit'), data_dir=os.path.join(repo_dir, 'data'))
    results = [None] * len(data)
    status, error, services_ready = 'failed', None, False
    try:
        if hasattr(args, 'max_turns'):
            preflight(args)
        services_ready = True
        results, blocked = run_tasks(data, RealHiTSolver(**args.__dict__), out_dir, 'realhit',
                                     workers=getattr(args, 'workers', 2), save_images=save_images,
                                     results=results)
        status = ('blocked_external_service' if blocked else
                  'finished_with_errors' if any(r.get('error') for r in results) else 'finished')
        if blocked:
            raise SystemExit(2)
    except BaseException as exc:
        error = traceback.format_exc()
        if status != 'blocked_external_service':
            status = ('interrupted' if isinstance(exc, KeyboardInterrupt) else
                      'failed' if services_ready else 'blocked_services')
        raise
    finally:
        recorded = [r for r in results if r is not None]
        for result in recorded:
            result['format_valid'] = int(is_format_valid(result))
        save_results(recorded, out_dir, 'realhit', save_images)
        save_summary(out_dir, recorded)
        finish_run(out_dir, status, error)


if __name__ == "__main__":
    parser = argparse.ArgumentParser()

    parser.add_argument('--url', default=os.getenv('MODEL_API_URL', 'http://10.26.33.94:8881/v1'))
    parser.add_argument('--code_exec_url', type=str, default="127.0.0.1:18087")

    parser.add_argument('--top_p', type=float, default=1.0)
    parser.add_argument('--temperature', type=float, default=0)

    parser.add_argument('--task_ids', nargs='+')
    parser.add_argument('--dataset', choices=['realhit', 'realhit_complex_800'], default='realhit')
    add_agent_arguments(parser)


    parser.add_argument('-s', '--suffix', type=str, default='debug')

    args = parser.parse_args()

    import warnings
    warnings.filterwarnings("ignore")

    if args.grounding_mode == 'off':
        args.enable_execution_verification = False
    args.suffix = resolve_run_name(args)

    solution()
