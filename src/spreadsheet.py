import os
import argparse
import traceback
from contextlib import ExitStack

from core.run_store import save_results, save_json, run_tasks, finish_run
from core.solver.spreadsheet import SpreadSheetSolver
from core.datasets import spreadsheet_tasks
from core.eval.spreadsheet_modes import VERSIONS, aggregate_scores
from core.eval.spreadsheet_recalc import FormulaCache, MODES
from core.solver.single_agent import add_agent_arguments, record_run, preflight, resolve_run_name

repo_dir = os.path.abspath(os.path.dirname(__file__))

def get_dataset(output_dir):
    data = spreadsheet_tasks(getattr(args, 'dataset', 'spreadsheet'), getattr(args, 'task_ids', None))

    outs = []
    for d in data:
        real_dir = d['real_dir']
        d.update(dict(
            real_dir=real_dir,
            mount_dir={real_dir: "/mnt/data/input", output_dir: "/mnt/data/output"},
            eval_version=getattr(args, 'eval_version', 'augment'),
            eval_spec=getattr(args, 'eval_version', 'augment'),
            reference_policy='original_metadata',
        ))
        outs.append(d)

    return outs

def save_summary(out_dir, results, eval_version='augment'):
    scored = [dict(r, instruction_type=r.get('instruction_type', ''),
                   total_soft_restriction=r.get('total_soft_restriction', 0),
                   total_hard_restriction=r.get('total_hard_restriction', 0)) for r in results]
    scores = aggregate_scores(scored)
    keys = ['id', 'instruction', 'spreadsheet_path', 'instruction_type', 'answer_position',
            'answer_sheet', 'dataset', 'test_cases', 'status', 'error', 'test_case_results',
            'test_case_messages', 'total_soft_restriction', 'total_hard_restriction',
            'eval_version', 'eval_spec', 'comparison_backend', 'comparison_revision', 'reference_policy',
            'golden_values', 'output_values', 'execution_records', 'evaluation_environment']
    save_json([{k: r.get(k) for k in keys} for r in results], os.path.join(out_dir, f'spreadsheet_eval_{eval_version}.json'))
    save_json(scores, os.path.join(out_dir, f'spreadsheet_accuracy_{eval_version}.json'))


def solution():
    out_dir = os.path.join(repo_dir, 'outs', args.suffix)
    file_dir = os.path.join(out_dir, 'spreadsheet')
    data = get_dataset(file_dir)
    save_images = getattr(args, 'save_images', True)
    record_run(out_dir, args, data, dataset=getattr(args, 'dataset', 'spreadsheet'), data_dir=os.path.join(repo_dir, 'data'))
    os.makedirs(file_dir, exist_ok=True)
    os.chmod(file_dir, 0o777)
    results = [None] * len(data)
    status, error, services_ready = 'failed', None, False
    mode = getattr(args, 'eval_version', 'augment')
    resources = ExitStack()
    try:
        cache = resources.enter_context(FormulaCache(soffice=getattr(args, 'eval_soffice', None))) if mode in MODES else None
        if cache:
            cache.require_engine()
        if hasattr(args, 'max_turns'):
            preflight(args)
        services_ready = True
        results, blocked = run_tasks(data, SpreadSheetSolver(**dict(args.__dict__, eval_cache=cache)), out_dir, 'spreadsheet',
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
        save_results(recorded, out_dir, 'spreadsheet', save_images)
        save_summary(out_dir, recorded, mode)
        finish_run(out_dir, status, error)
        resources.close()


if __name__ == "__main__":
    parser = argparse.ArgumentParser()

    parser.add_argument('--url', default=os.getenv('MODEL_API_URL', 'http://10.26.33.94:8881/v1'))
    parser.add_argument('--code_exec_url', type=str, default="127.0.0.1:18087")
    parser.add_argument('--dataset', choices=['spreadsheet', 'verified', 'spreadsheet_400',
                                              'spreadsheet_400_complex', 'all_912_clean',
                                              'verified_400_clean'], default='spreadsheet')
    parser.add_argument('--eval_version', choices=VERSIONS, default='augment')
    parser.add_argument('--eval_soffice', default=None, help='LibreOffice binary for recalculating output copies')
    parser.add_argument('--task_ids', nargs='+', help='Optional task IDs for a smoke test')

    parser.add_argument('--top_p', type=float, default=1.0)
    parser.add_argument('--temperature', type=float, default=0)

    add_agent_arguments(parser)

    parser.add_argument('-s', '--suffix', type=str, default='debug')

    args = parser.parse_args()

    import warnings
    warnings.filterwarnings("ignore")

    args.suffix = resolve_run_name(args, args.dataset)

    solution()
