# 全量评测结果目录

2026-12-13 整理：只保留 10 组完整数据集评测。小样本、同题测试、策略子集、工具联调、补跑及其控制/统计目录已删除。现有 10 组目录的内部也已统一为精简格式；没有重新请求模型、重新评分或重算统计。

命名统一为：`<数据集>__<模型>__<策略/版本>__<日期>`。

- `spreadsheetbench_all912`：原始 912 题，每题通常 3 个用例。
- `realhitbench_2384`：项目打包的 RealHiT 2384 题；结构类分数衡量原表/swap 一致性。
- `spreadsheetbench_verified400`：发布包 400 题，遵循排除标记，评测 398 题。
- `qwen3_5_9b`、`qwen3_5_35b_a3b`、`gemma4_26b_a4b_it`：历史模型标签。
- `react_v1`：最早一版单 agent 的历史标签，不是当前 CLI 的策略选项，也不等同于当前 autonomous。

表中条数是历史推理 JSONL 的记录数，包含异常项；Verified 历史记录为 398 条，但四种新模式重评均使用完整 400 分母。全量并不代表全部正常完成或答对。评分文件保持原字节，已有评测口径问题见项目的代码审查说明。

| 数据集 | 模型 | 策略/版本 | 日期 | 记录数 | 目录 |
|---|---|---|---|---:|---|
| spreadsheetbench_all912 | qwen3_5_9b | legacy | 20261122 | 912 | [打开](src/outs/spreadsheetbench_all912__qwen3_5_9b__legacy__20261122) |
| realhitbench_2384 | qwen3_5_9b | legacy | 20261122 | 2384 | [打开](src/outs/realhitbench_2384__qwen3_5_9b__legacy__20261122) |
| spreadsheetbench_all912 | qwen3_5_35b_a3b | legacy | 20261130 | 912 | [打开](src/outs/spreadsheetbench_all912__qwen3_5_35b_a3b__legacy__20261130) |
| realhitbench_2384 | qwen3_5_35b_a3b | legacy | 20261130 | 2384 | [打开](src/outs/realhitbench_2384__qwen3_5_35b_a3b__legacy__20261130) |
| spreadsheetbench_all912 | gemma4_26b_a4b_it | legacy | 20261202 | 912 | [打开](src/outs/spreadsheetbench_all912__gemma4_26b_a4b_it__legacy__20261202) |
| realhitbench_2384 | gemma4_26b_a4b_it | legacy | 20261202 | 2384 | [打开](src/outs/realhitbench_2384__gemma4_26b_a4b_it__legacy__20261202) |
| spreadsheetbench_verified400 | qwen3_5_35b_a3b | legacy | 20261203 | 398 | [打开](src/outs/spreadsheetbench_verified400__qwen3_5_35b_a3b__legacy__20261203) |
| spreadsheetbench_verified400 | gemma4_26b_a4b_it | legacy | 20261203 | 398 | [打开](src/outs/spreadsheetbench_verified400__gemma4_26b_a4b_it__legacy__20261203) |

## 每组保留的文件

```text
config.json
spreadsheet.jsonl / realhit.jsonl
spreadsheet_eval.json / realhit_eval.json
spreadsheet_score.json / realhit_score.json
spreadsheet/    # 最终 Excel，如有
images/         # 实际存在且被对话引用的图片，如有
```

- 原 spreadsheet_accuracy.json 已统一改名为 spreadsheet_score.json，内容保持原样。
- 输入副本、试跑输出、重复的正式输出、provenance、源码副本和运行日志已移除。
- provenance 中能核实的旧配置、原目录名、源码哈希和数据指纹合入 config.json。缺失的历史配置用 null 表示，不填入当前默认参数。
- JSONL 按统一规则缩短长文本，去掉重复对话；最终答案、程序、错误及评分字段保持一致。完整规则见 [实验输出说明](实验输出说明.md)。
- 原始记录仍保留历史路径作为证据；图片原文件若未复制到本机，则明确标为 missing，不伪造图片。
- 全部最终 Excel 的内容哈希及原评分文件哈希已核对一致。config.normalization 保存此次格式转换的验证指纹；此操作不是重新评测。

全量目录索引：[全量结果索引](全量结果索引.csv)。

## 当前支持的四种策略

| 参数 | 实际含义 | 图片 / LaTeX 是否有强制门槛 | 任务清单 |
|---|---|---|---|
| `legacy` | 合作者旧的强制多视图单 agent 策略；不是原版两阶段 SpreadsheetAgent | 有：视觉关键词要求截图，选区合并要求 LaTeX，复杂合并再要求截图 | 无 |
| `autonomous` | 根据当前问题与未解决的信息需求按需选工具 | 没有模态配额 | 无 |
| `agenda` | autonomous 加上可更新的子目标/完成状态/证据 ID | 没有模态配额 | 有，模型通过 task_update 更新 |
| `adaptive` | 读表后按结构和视觉线索推荐一个局部视图，可跳过 | 无 | 无 |

四种策略共用首轮读表、轮次上限和执行错误反馈。`adaptive` 在倒数第三轮和倒数第二轮提示剩余预算，最后一轮指定提交。`agenda` 检查目标和证据引用是否存在，不验证语义是否正确，也不要求所有目标完成才能提交。

CLI 当前默认是 agenda；历史保留的较新全量结果是 legacy。若希望从最简单的按需选择工具的 ReAct 开始研究，可显式选择 autonomous。本次清理不改变策略默认值或推理行为。

## 后续运行命名

两个数据集入口新增可选的 `--run_name`，它直接指定 src/outs 下的目录名，覆盖旧 --suffix 前缀规则。例如：

```bash
python spreadsheet.py --dataset spreadsheet \
  --agent_policy autonomous \
  --run_name spreadsheetbench_all912__gemma4_12b_it__autonomous__20261213 \
  --url http://10.26.35.37:33374/v1 \
  --code_exec_url 127.0.0.1:18087 --excel2image_url 127.0.0.1:18007
```

实际还需设置 SPREADSHEET_MODEL_NAME、SPREADSHEET_API_KEY 等运行配置，详见 Linux 截图服务与运行说明。run_name 只是目录标签，模型和策略仍由实际参数决定。新配置使用新名字；同配置的断点恢复使用同一名字。未提供 --run_name 时，旧的 --suffix 用法仍兼容。

本轮四种模式重评使用带模式后缀的评分文件，并共享 recalc_spreadsheet/。规则和命令见 [四种评测说明](SpreadsheetBench四种评测说明.md)。
