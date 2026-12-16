"""Explain existing cached-to-recalculated score transitions without rerunning Office."""
import argparse
import csv
import hashlib
import json
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
DEFAULT_CLEAN_ROOT = Path('/mnt/data/zhw/table_baselines/SpreadsheetBench/data')
PAIRS = (('augment', 'aug_recalc'), ('official', 'offic_recalc'))
OUTSIDE = {
    'CF_19190': 'Office另存改变填充色属性，触发CF原始颜色比较',
    '54105': 'Office将A1:XFD4合并写成1:4，openpyxl合并解析失败',
    '33935': '残留错误公式原本无缓存，重算暴露错误非空结果',
    '51313': '残留单次MATCH公式原本无缓存，重算后重复返回首个姓名',
    '56419': '残留INDIRECT公式重算传播#N/A，标答在此处返回空字符串',
    '37378': '第三用例原输入B2非空、标答B2为空，输入标答存在额外不一致',
    '57113': '残留公式在无第二个标签时产生#VALUE!，原无缓存误判为空',
}


def metrics(rows, identities):
    n = len(identities)
    hard = sum(rows[k]['total_hard_restriction'] for k in identities)
    soft = sum(rows[k]['total_soft_restriction'] for k in identities)
    return dict(tasks=n, hard_correct=int(hard), hard=hard / n * 100, soft=soft / n * 100)


def analyze(clean_root, destination):
    transitions, summary = [], []
    for run in sorted((ROOT / 'src/outs').iterdir()):
        if not run.is_dir() or not run.name.startswith('spreadsheetbench'):
            continue
        subset = 'verified_400_cleaned' if 'verified400' in run.name else 'all_912_cleaned'
        clean_path = Path(clean_root) / subset
        excluded = {str(r['id']): r for r in json.loads((clean_path / 'excluded_samples.json').read_text())}
        keep_ids = {str(r['id']) for r in json.loads((clean_path / 'dataset.json').read_text())}
        config = json.loads((run / 'config.json').read_text())
        for base, recalc in PAIRS:
            before = {str(r['id']): r for r in json.loads((run / f'spreadsheet_eval_{base}.json').read_text())}
            after = {str(r['id']): r for r in json.loads((run / f'spreadsheet_eval_{recalc}.json').read_text())}
            assert set(before) == set(after) == keep_ids | set(excluded)
            down, up, hard_down, hard_up = [], [], [], []
            for identity, row in before.items():
                new = after[identity]
                if row['total_hard_restriction'] > new['total_hard_restriction']:
                    hard_down.append(identity)
                elif row['total_hard_restriction'] < new['total_hard_restriction']:
                    hard_up.append(identity)
                for index, (old, value) in enumerate(zip(row['test_case_results'], new['test_case_results']), 1):
                    if old == value:
                        continue
                    direction = 'down' if old > value else 'up'
                    (down if direction == 'down' else up).append((identity, index))
                    risk = excluded.get(identity, {})
                    transitions.append(dict(experiment=run.name, model=config['model'], base=base,
                                            recalculated=recalc, id=identity, case=index, direction=direction,
                                            listed_risk=identity in excluded,
                                            risk_reasons=';'.join(risk.get('reasons', [])),
                                            category=risk.get('instruction_type', row['instruction_type']),
                                            diagnosis=(OUTSIDE.get(identity, '') if direction == 'down' and not risk else ''),
                                            before_message=row['test_case_messages'][index-1],
                                            after_message=new['test_case_messages'][index-1]))
            full_before, full_after = metrics(before, list(before)), metrics(after, list(after))
            clean_before, clean_after = metrics(before, sorted(keep_ids)), metrics(after, sorted(keep_ids))
            summary.append(dict(experiment=run.name, model=config['model'], base=base, recalculated=recalc,
                                down_cases=len(down), listed_down_cases=sum(k in excluded for k, _ in down),
                                up_cases=len(up), hard_down=len(hard_down), hard_up=len(hard_up),
                                listed_hard_down=sum(k in excluded for k in hard_down),
                                outside_down_ids=sorted({k for k, _ in down if k not in excluded}),
                                full_before=full_before, full_after=full_after,
                                cleaned_before=clean_before, cleaned_after=clean_after,
                                full_hard_delta_pp=full_after['hard']-full_before['hard'],
                                cleaned_hard_delta_pp=clean_after['hard']-clean_before['hard'],
                                full_hard_relative_change_pct=(full_after['hard']/full_before['hard']-1)*100,
                                cleaned_hard_relative_change_pct=(clean_after['hard']/clean_before['hard']-1)*100))
    destination = Path(destination)
    with destination.with_suffix('.csv').open('w', encoding='utf-8-sig', newline='') as stream:
        writer = csv.DictWriter(stream, fieldnames=list(transitions[0]))
        writer.writeheader();writer.writerows(transitions)
    destination.with_suffix('.json').write_text(json.dumps(dict(summary=summary), ensure_ascii=False, indent=2)+'\n')
    text = '''# SpreadsheetBench 重算退分归因

2026-12-13。读取现存四种模式结果、重算快照及用户指定的 cleaned 风险清单进行配对分析，没有调用模型、重新执行程序或 Office，也没有改写任何实验分数。cleaned 下的数字是按既定 ID 集合过滤现存逐题分数后计算的诊断，不替换原全集结果。

**结论：已知问题清单解释了35B/912整组净下降，但不能解释全部单题回退。** 排除112题后，35B的augment/official两组净下降均转为上升；清单外仍有格式序列化副作用、openpyxl读取兼容、错误公式原无缓存造成的假通过，以及一处新的输入/标答不一致。

## 1. 所有实验的配对变化

计数单位区分用例与题：912每题三个用例，400每题一个。Hard回退是某题从全部通过变为非全部通过；一个用例回退不一定改变Hard。

| 实验 | 比较 | 用例回退 | 回退中命中风险清单 | 用例改善 | Hard回退题 | Hard改善题 |
|---|---|---:|---:|---:|---:|---:|
'''
    for row in summary:
        tag = row['experiment'].rsplit('__', 1)[-1]
        subset = '400' if 'verified400' in row['experiment'] else '912'
        text += f"| {row['model']} / {subset} / {tag} | {row['base']} → {row['recalculated']} | {row['down_cases']} | {row['listed_down_cases']} | {row['up_cases']} | {row['hard_down']} | {row['hard_up']} |\n"
    text += '''
## 2. 为什么35B/912会整组下降

| 比较 | 全集Hard | 全集Soft | 排除已知问题后Hard（800题） | 排除后Soft |
|---|---|---|---|---|
'''
    for r in summary:
        if 'all912__qwen3_5_35b_a3b' not in r['experiment']:
            continue
        values = [f"{r[a]['hard']:.2f} → {r[b]['hard']:.2f}" for a,b in [('full_before','full_after')]]
        values += [f"{r['full_before']['soft']:.2f} → {r['full_after']['soft']:.2f}",
                   f"{r['cleaned_before']['hard']:.2f} → {r['cleaned_after']['hard']:.2f}",
                   f"{r['cleaned_before']['soft']:.2f} → {r['cleaned_after']['soft']:.2f}"]
        text += '| '+r['base']+' → '+r['recalculated']+' | '+' | '.join(values)+' |\n'
    text += '''
35B/912的augment有31个用例回退，其中22个（70.97%）命中既有清单；official有28个回退，其中22个（78.57%）命中。两种比较中各有7道Hard回退题属于已知清单。augment全集Hard损失4题，cleaned反而净增3题；official全集损失2题，cleaned净增5题。因此已列风险足以解释该组净下降，但不等于所有清单样例的分数变化都由同一种原因导致。

按旧结果逐题过滤后，cleaned集合是all_912的800题、Verified的376题。相关instruction/answer_position/answer_sheet与本项目元数据逐条一致。过滤不修改模式规则。完整数值和相对变化见同名JSON。

## 3. 已列清单中的明确机制

- **105-13 / Calculation!C11**：gold与模型原输出均为公式 `=1+1`，`<v>`为空，data_only读成None；原比较None==None通过。模型输出重算后值为2，gold保持原缓存None，转为失败。相同公式并没有被模型改坏，这是单侧重算与缺标答缓存造成的评分回退。
- **151-13 / Combined!I1**：两侧公式均为 `=COUNTA(B6:B192)`，原缓存都为空，重算输出变成22而gold仍为None，同样回退。
- 时间和冲突公式也可能改变结果。例如444-27在评分范围中读取到随时间变化的公式结果；保留旧标答缓存时，不应把这种变化简单归为新模型推理错误。

这里证明的是具体缓存和比较机制，并未证明这些题的整个模型答案都语义正确。尤其重算结果为#N/A等情况，仍可能同时有模型/公式问题。

## 4. 清单外的全部回退题

| ID | 数据集 | 核查到的直接原因 | 能否归为既有清单问题 |
|---|---|---|---|
| CF_19190 | 912 | Summary!B3文本仍是Mon；Office把填充bgColor从indexed=64改成RGB=FFC0C0C0。augment按原始.rgb属性比较，三个用例均失败；official不比颜色，因此没有该回退 | 未列入；Office格式序列化与CF比较副作用，不能直接说是算错 |
| 54105 | 912 | 原输出合并范围A1:XFD4，Office另存成整行1:4。openpyxl 3.1.5加载合并范围时报expected int；两个比较器都在读取阶段失败 | 未列入；重算文件与读取器兼容问题，不是已经定位的公式计算错误 |
| 33935 | 912 | gold的A3=no，N3应为空；模型输出仍有不检查YES且跨范围查找的旧公式。原无缓存被读成None，重算N3变成PEPEPEPEPE | 未列入；重算揭示原输出的错误残留公式 |
| 51313 | 912 | 第三用例Sheet5!B6，gold通过IFERROR返回空，输出仍是单次INDEX/MATCH，重算再次返回Benedict | 未列入；原无缓存掩盖了重复匹配错误 |
| 56419 | 912 | gold的H12通过IFERROR返回空，模型输出仍是INDIRECT("A"&G12)，重算将G12的#N/A传播到H12 | 未列入；错误公式原缓存为空造成假通过 |
| 57113 | 400 | A2只有一个#Corn，B2已是Corn；gold的C2为空。输出C2仍从B2找#，重算FIND失败得到#VALUE! | 未列入；错误残留公式被重算暴露，不应把退分一概认作标答问题 |
| 37378 | 912 | 第三用例输入B2为“、”，gold却把B2置空。输出保留输入B2，COUNTA重算A2=1，gold公式根据被清空的B2缓存为空 | 未列入；发现输入与标答在非目标列上不一致，值得新增数据审计候选，但本次不扩大排除集合 |

`t="str"`且空`<v>`可能表示合法的公式空字符串，不能只看data_only得到None就判断“标答缺缓存”。33935、51313、56419、57113需要结合公式和实际数据区分，不能自动补进缺缓存风险清单。

## 5. 对论文和后续实验的含义

1. 全集与用户预先固定的cleaned集合分别报告，明确分母；不要仅为让某组分数上升而临时扩充删除名单。
2. 优先单独解决Office整行合并输出的读取兼容与CF颜色属性比较问题。修正应作为新评测口径记录，对全部模型统一重评，保留现有结果以供对照。
3. 将37378列为新的待核验数据候选；对照完整输入、标答与官方来源再决定是否纳入下一版清理策略。
4. 缺标答缓存、正常空字符串、模型错误公式、重算序列化失败分开统计。单侧重算不是分数单调增加的操作。

本次结果来自固定历史输出的配对观察，不是多随机种子实验，不做显著性或模型能力因果提升的声明。逐用例增减、失败信息与清单命中见同名CSV；单元格XML证据见单独的证据JSON。
'''
    destination.with_suffix('.md').write_text(text)
    print('Saved',destination.with_suffix('.md'))
    print('Transition rows:',len(transitions),'run/mode pairs:',len(summary))


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--clean_root', type=Path, default=DEFAULT_CLEAN_ROOT)
    parser.add_argument('--output', type=Path, default=ROOT / 'SpreadsheetBench重算退分分析_20261213')
    args = parser.parse_args()
    analyze(args.clean_root, args.output)
