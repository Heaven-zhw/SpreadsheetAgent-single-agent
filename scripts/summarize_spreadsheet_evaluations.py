"""Summarize the four versioned SpreadsheetBench score sets, without rescoring."""
import argparse
import csv
import json
from pathlib import Path

MODES = ('augment', 'official', 'aug_recalc', 'offic_recalc')
ROOT = Path(__file__).resolve().parents[1]


def summarize(out_root, destination):
    records = []
    for run in sorted(Path(out_root).iterdir()):
        if not run.is_dir() or not run.name.startswith('spreadsheetbench'):
            continue
        config = json.loads((run / 'config.json').read_text())
        reference = None
        for mode in MODES:
            score = json.loads((run / f'spreadsheet_accuracy_{mode}.json').read_text())
            evaluated = json.loads((run / f'spreadsheet_eval_{mode}.json').read_text())
            count = 400 if 'verified400' in run.name else 912
            assert len(evaluated) == count and len({str(r['id']) for r in evaluated}) == count
            cases = 1 if count == 400 else 3
            assert all(len(r['test_case_results']) == cases for r in evaluated)
            io = [e for r in evaluated for e in r['execution_records']]
            record = dict(experiment=run.name, dataset='verified_400' if count == 400 else 'all_912',
                          model=config['model'], policy=config['parameters']['agent_policy'], mode=mode,
                          tasks=count, cases=count * cases,
                          hard_correct=sum(r['total_hard_restriction'] == 1 for r in evaluated),
                          passed_cases=sum(sum(r['test_case_results']) for r in evaluated),
                          missing_outputs=sum('source_output_sha256' not in e for e in io),
                          preprocessing_failures=sum(e['message'].startswith('Cannot recalculate generated workbook:') for e in io),
                          **score)
            records.append(record)
            if mode == 'aug_recalc':
                reference = {(str(r['id']), i): e.get('scored_output_sha256')
                             for r in evaluated for i, e in enumerate(r['execution_records'])}
            if mode == 'offic_recalc':
                other = {(str(r['id']), i): e.get('scored_output_sha256')
                         for r in evaluated for i, e in enumerate(r['execution_records'])}
                assert reference == other, f'Recalculating modes used different snapshots: {run}'
        print(run.name, 'four modes / coverage / shared snapshot hashes verified')
    destination = Path(destination)
    with destination.with_suffix('.csv').open('w', encoding='utf-8-sig', newline='') as stream:
        writer = csv.DictWriter(stream, fieldnames=list(records[0]))
        writer.writeheader()
        writer.writerows(records)
    lines = ['# SpreadsheetBench 四种模式重评结果', '',
             '2026-12-13。只读评测现有最终 Excel，没有调用模型、重放 Python 或改写原 JSONL。', '',
             '表格为 **Hard / Soft（%）**。完整逐类指标、通过用例数、缺失输出和预处理失败数见同名 CSV。', '',
             '| 子集 | 模型 | 策略/历史日期 | augment | official | aug_recalc | offic_recalc |',
             '|---|---|---|---|---|---|---|']
    for experiment in dict.fromkeys(r['experiment'] for r in records):
        rows = [r for r in records if r['experiment'] == experiment]
        first = rows[0]
        values = ['{:.2f} / {:.2f}'.format(r['hard_all'] * 100, r['soft_all'] * 100) for r in rows]
        lines.append('| ' + ' | '.join([first['dataset'], first['model'],
                     first['policy'] + ' / ' + experiment.rsplit('__', 1)[-1], *values]) + ' |')
    lines += ['', '全部模式采用相同发布元数据：all_912 为 912 题（561 Cell / 351 Sheet），每题三用例；Verified 为完整 400 题（275 Cell / 125 Sheet），每题一用例。', '',
              '现有 Verified 历史推理只覆盖 398 题，没有补生成缺失的 56225、56274；重评中缺少的输出按失败计入 400 分母。原始 912 发布包缺少的七个用例也保留在固定分母中。', '',
              '两个重算模式已逐用例核对共享快照哈希。Office 固定为 LibreOffice 26.8.3.1；标答保持原缓存，不重算，不应用按题号勘误。原输出、原数据和历史日志的哈希由执行批次另外核验。', '',
              '原目录中的无模式后缀评分保留为历史口径，不与这里的新结果混用。模式之间的差异来自评分规则及公式重算，不是重新运行模型产生的提升。']
    destination.with_suffix('.md').write_text('\n'.join(lines) + '\n')
    return records


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--outs', type=Path, default=ROOT / 'src/outs')
    parser.add_argument('--output', type=Path, default=ROOT / 'SpreadsheetBench四种评测结果_20261213')
    args = parser.parse_args()
    summarize(args.outs, args.output)
