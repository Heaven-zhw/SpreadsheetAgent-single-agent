import os
import argparse

from tqdm import tqdm
from concurrent.futures import ThreadPoolExecutor, as_completed

from core.utils import load_jsonl
from core.extractor import EXTRACTOR
from core.datasets import spreadsheet_tasks
from core.solver.single_agent import stage_workbook

repo_dir = os.path.abspath(os.path.dirname(__file__))

def get_files_spreadsheet():
    data = spreadsheet_tasks(getattr(args, 'dataset', 'spreadsheet'), getattr(args, 'task_ids', None))

    outs = []
    for d in data:
        staged = stage_workbook(
            os.path.join(d['real_dir'], d['input_file']),
            os.path.join(repo_dir, 'outs', f'structure_extraction_{args.suffix}', args.dataset,
                         'agent_inputs', str(d['id'])))
        real_dir = str(staged.parent)
        outs.append(dict(
            input_file=staged.name,
            real_dir=real_dir,
            mount_dir={real_dir: "/mnt/data"}
        ))
        
    return outs

def get_files_realhit():
    outs = []

    real_dir = os.path.join(repo_dir, 'data/realhit')
    for file in os.listdir(real_dir):
        if not file.endswith('.xlsx'):
            continue

        staged = stage_workbook(os.path.join(real_dir, file),
                                os.path.join(repo_dir, 'outs', f'structure_extraction_{args.suffix}',
                                             'realhit', 'agent_inputs', os.path.splitext(file)[0]))
        outs.append(dict(
            input_file=staged.name,
            real_dir=str(staged.parent),
            mount_dir={str(staged.parent): "/mnt/data"}
        ))

    return outs

def get_structure():

    data = get_files_spreadsheet() if args.dataset in (
        'spreadsheet', 'verified', 'all_912_clean', 'verified_400_clean'
    ) else get_files_realhit()

    extractor = EXTRACTOR[args.extractor](**args.__dict__)

    with ThreadPoolExecutor(max_workers=16) as executor:
        futures = {executor.submit(extractor, d): i for i, d in enumerate(data)}
        for future in tqdm(as_completed(futures), total=len(data), desc='Extracting structures'):
            future.result()

if __name__ == "__main__":
    parser = argparse.ArgumentParser()

    parser.add_argument('--url', type=str, default=None)
    parser.add_argument('--vision_url', type=str, default=None)

    parser.add_argument('--excel2image_url', type=str, default="localhost:8007")
    parser.add_argument('--code_exec_url', type=str, default="localhost:8081")

    parser.add_argument('--top_p', type=float, default=1.0)
    parser.add_argument('--temperature', type=float, default=0)

    parser.add_argument('-f', '--force', action='store_true')

    parser.add_argument('-e', '--extractor', type=str, default='yaml_desc_verify', choices=list(EXTRACTOR.keys()))
    parser.add_argument('-d', '--dataset', type=str, default="spreadsheet",
                        choices=['spreadsheet', 'verified', 'all_912_clean',
                                 'verified_400_clean', 'realhit'])
    parser.add_argument('--task_ids', nargs='+', help='Optional task IDs for a smoke test')

    parser.add_argument('-s', '--suffix', type=str, default='debug')

    args = parser.parse_args()

    import warnings
    warnings.filterwarnings("ignore")

    if args.suffix:
        args.suffix = f"_{args.suffix}"
    args.suffix = f"{args.extractor}" + args.suffix
    if args.top_p != 1.0 or args.temperature != 0:
        args.suffix += f"_{args.top_p}_{args.temperature}"

    get_structure()
