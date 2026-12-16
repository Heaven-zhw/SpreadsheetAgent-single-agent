"""Rebuild RealHiT summaries from saved per-question scores, without model calls.

Only add/update format_valid in realhit.jsonl and regenerate realhit_eval.json and
realhit_score.json. Answers, QA scores, errors, traces and run config are preserved.
"""
import argparse
import json
import os
from pathlib import Path
import tempfile

from core.eval.realhit import REALHIT_METRICS, aggregate_results, build_eval_entry, is_format_valid
from core.run_store import save_json


def refresh_results(results_dir):
    results_dir = Path(results_dir)
    source = results_dir / 'realhit.jsonl'
    records = []
    with source.open(encoding='utf-8') as stream:
        for line in stream:
            if line.strip():
                record = json.loads(line)
                scores = record.get('eval') or {}
                # Do not silently replace a missing successful QA metric with zero.
                if scores.get('Model_Answer') and not record.get('error'):
                    for key in REALHIT_METRICS:
                        if not isinstance(scores.get(key), (int, float)):
                            raise ValueError(f'{source}: question {record.get("id")} missing saved {key}')
                record['format_valid'] = int(is_format_valid(dict(eval=scores, error=record.get('error'))))
                records.append(record)
    if not records:
        raise ValueError(f'No saved questions: {source}')
    ids = [str(r['id']) for r in records]
    if len(ids) != len(set(ids)):
        raise ValueError(f'Duplicate question IDs: {source}')

    summary = aggregate_results(records)
    entries = [build_eval_entry(r) for r in records]
    temporary = None
    try:
        with tempfile.NamedTemporaryFile(mode='w', encoding='utf-8', dir=results_dir,
                                         suffix='.tmp', delete=False) as stream:
            temporary = stream.name
            for record in records:
                stream.write(json.dumps(record, ensure_ascii=False) + '\n')
            stream.flush()
            os.fsync(stream.fileno())
        os.replace(temporary, source)
    finally:
        if temporary and os.path.exists(temporary):
            os.unlink(temporary)
    save_json(entries, results_dir / 'realhit_eval.json')
    save_json(summary, results_dir / 'realhit_score.json')
    return dict(results_dir=str(results_dir.resolve()), count=len(records), scores=summary)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument('--results_dir', type=Path, help='One experiment directory containing realhit.jsonl')
    group.add_argument('--all', action='store_true', help='Refresh all saved RealHiT runs under src/outs')
    args = parser.parse_args()
    directories = ([args.results_dir] if args.results_dir else
                   sorted(p.parent for p in (Path(__file__).resolve().parent / 'outs').rglob('realhit.jsonl')))
    if not directories:
        parser.error('No saved RealHiT runs found')
    for directory in directories:
        report = refresh_results(directory)
        print(json.dumps(dict(results_dir=report['results_dir'], count=report['count'],
                              Overall=report['scores']['Overall']), ensure_ascii=False))


if __name__ == '__main__':
    main()
