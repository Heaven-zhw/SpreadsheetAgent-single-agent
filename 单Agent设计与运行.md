# 单 Agent 设计与运行

更新日期：2026-12-14。本文以当前代码为准，项目路径为 `/mnt/data/zhw/SpreadsheetAgent-single-agent`。如果第一次接触这个项目，先读第1–4节了解流程，再按第5–6节运行，最后通过第7节查看结果。

## 1. 这个项目做什么

本项目基于 `/mnt/data/zhw/table_baselines/SpreadsheetAgent` 修改，目的是让用户问题从一开始就参与电子表格理解和推理。

基线的主要思路是先提取结构、保存中间表示，再处理下游任务；当前 SpreadsheetBench 和 RealHiT 求解入口则把**原问题、Excel 路径和少量原始单元格预览**直接交给主模型，让它边读取、边计算、边决定下一步。

```text
原问题 + Excel 路径 + 原始单元格预览
                  ↓
          主模型决定下一步动作
                  ↓
  读区域 / 执行 Python / 看图片 / 看 LaTeX
                  ↓
       工具结果返回同一模型会话
                  ↓
    继续调用工具，或提交最终答案/程序
                  ↓
          执行和离线评分
```

这是一种 ReAct 工具循环：模型根据已经获得的观察选择后续动作。“单 Agent”指一段任务会话由同一个主模型决策，不代表只请求模型一次。RealHiT结构题的原表和交换表会分别启动独立会话。

**当前实现需要分清的一点：图片和 LaTeX 工具直接返回表示，由主模型自行理解。** 它们内部没有另外调用 LLM/MLLM 输出结构描述。因此使用截图工具时，主模型需要支持图片输入。这与“主 Agent 调用辅助模型获取局部结构描述”的设想还有区别，后者尚未接入主链路。

正常运行当前单 Agent 不需要先执行 `extractor.py`，也不需要准备 YAML 或结构 JSON。旧提取器和 NL2Formula 支线仍保留在代码中，不能用它们的旧命令推断当前入口行为。

## 2. 与旧版相比，哪些地方已经改变

| 环节 | 旧版说明中的做法 | 当前实现 |
|---|---|---|
| 截图 | Windows Excel服务 + SSH反向隧道 | Linux本机LibreOffice截图服务，端口18007 |
| Python执行 | 旧机器虚拟环境、18085等端口 | `conda activate spreadsheetagent`，通过启动脚本监听18087，代码仍在Docker执行 |
| 输入文件 | 复制到agent_inputs/evaluation_inputs | 直接挂载原始数据目录 |
| Excel输出 | 试跑、正式执行和最终输出多层复制 | 直接写入本次运行的spreadsheet/ |
| Verified范围 | 遵循exclude，评398题 | 完整400题，exclude仅保留注释 |
| SpreadsheetBench评分 | 单一旧比较器，部分目标引用被修订 | 四种显式模式，默认augment，保留发布的原始引用字段 |
| 运行记录 | manifest、checkpoint、progress、独立trace | config.json、精简JSONL、逐题评分、汇总评分，以及可选图片和最终Excel |
| 再次执行 | 自动恢复断点 | 不恢复；新实验使用新run_name |

旧结果属于当时的模型、参数和评测口径，不能只凭目录名直接与新实验混用。历史全量目录见 [结果目录说明](outs结果目录说明.md)。

## 3. 模型能调用哪些工具

| 工具 | 做什么 | 返回给模型的内容 |
|---|---|---|
| `read_excel_region` | 按工作表名和区域读表 | 原始值、Excel行列坐标、合并区域及锚点 |
| `execute_python` | 运行模型生成的Python | 实际输出或运行错误；适合搜索、统计、计算和编辑Excel |
| `convert_excel_to_image` | 渲染指定区域 | 图片，由主模型看图理解布局、颜色等信息 |
| `convert_excel_to_latex` | 将指定区域转成LaTeX | LaTeX文本，由主模型理解表头和合并关系 |

另有 `submit_result`，用于提交最终答案或完整Python程序，它是结束动作。

这些工具的 `question` 参数表示模型当前想解决的局部问题，不会让工具自动寻找相关区域。区域工具仍需要明确的 `path`、`sheet_name`、`range`；Python工具需要真实的 `code`。

几个常用规则：

- 第一轮要求调用 `read_excel_region`，具体页名和区域由模型选择。单次最多读400个单元格，大表检索可用Python。
- Python会话在探索过程中保留变量；不同题目的会话独立。
- LaTeX使用保存的缓存值，不等于公式源码，也不完整表示字体和颜色。公式源码可以通过Python读取。
- 达到轮次上限却没有有效提交，会记录失败。接近末尾的轮次主要留给提交及运行错误修复。
- 模型客户端依赖服务提供 `/tokenize`，按实际上下文容量分配输出预算。4096是默认单次输出上限，不是固定的总上下文长度。

Linux图片由“区域复制到临时工作簿 → LibreOffice导出PDF → 转PNG”产生，与Windows Excel原生截图可能存在字体、布局、公式显示和条件格式差异。这里的临时渲染文件会清理，不是长期保存的输入副本。

### 三种策略是什么

通过 `--agent_policy` 指定：

| 策略 | 选择工具的方式 | 适合怎样理解 |
|---|---|---|
| `legacy` | 视觉关键词触发截图要求；相关选区有合并时要求LaTeX，复杂合并再要求截图 | 合作者的强制多视图单Agent版本，**不是原两阶段基线** |
| `autonomous` | 模型按当前信息需要决定是否看图或LaTeX，没有模态种类配额 | 较简单的自主工具选择版本 |
| `agenda` | autonomous基础上增加子目标、状态和证据ID，可通过task_update更新 | 增加任务清单，帮助模型记录还有什么没做 |

**代码默认是agenda；本文命令显式使用legacy，延续合作者的实验设置。** 三种策略共用首轮读表、轮次上限和末轮提交安排。任务清单只检查引用是否存在，不验证语义正确，也不强制所有目标完成才能提交。

## 4. 数据、执行与评分怎样连接

### 数据从哪里读

下列路径都相对于项目的 `src/`：

| 数据集 | 入口和参数 | 问题元数据 | 工作簿位置 | 题量 |
|---|---|---|---|---:|
| RealHiTBench | `realhit.py` | data/realhit.json | data/realhit/ | 打包子集2384 |
| SpreadsheetBench原始集合 | `spreadsheet.py --dataset spreadsheet` | data/spreadsheet.json | data/spreadsheet/&lt;id&gt;/ | 912 |
| SpreadsheetBench Verified | `spreadsheet.py --dataset verified` | data/spreadsheet_400.json | data/spreadsheet_400/&lt;id&gt;/ | 400 |

`--dataset spreadsheet_400`与`verified`是同一子集的别名。Verified文件按目录中唯一的 `*_init.xlsx` 和 `*_golden.xlsx` 定位，包括个别文件名编号不一致的情况；不要求手工改名。

### Python仍在Docker中执行

```text
主程序发起HTTP执行请求
    → 本机Python执行服务（18087）
    → Docker内的Jupyter执行代码
    → stdout或异常返回主模型
```

SpreadsheetBench按基线方式将原始题目目录挂载为 `/mnt/data/input`，将本次运行的 `spreadsheet/` 挂载为 `/mnt/data/output`；RealHiT挂载原始 `data/realhit/`。这些是原路径的映射，不是复制文件。Docker挂载沿用基线读写方式；模型程序应按任务提示读input、将结果另存到output。

离线评测器从原数据目录读取标答，和模型输出比较。题目目录中标答文件可见不等于流程主动读取它：正常求解提示指定输入文件，标答比较发生在评测器中，不把分数回传给模型继续解题。

### 两类任务怎样结束

**SpreadsheetBench：** 模型提交完整独立Python程序 → 在第一份已见输入上用新内核试执行 → 若报错，把运行错误返回同一会话修改 → 接受提交后，用同一程序分别处理正式用例 → 离线评分。每个正式用例使用新内核，避免依赖探索变量。正式执行前清除同名旧输出，防止把试跑文件误当正式结果。

原始912每题固定三个用例；Verified每题一个用例。Soft是用例通过率，Hard是全部用例通过。缺失输出和失败用例保留在分母。

**RealHiT：** Fact Checking和Numerical Reasoning将最终答案与参考答案计算EM/F1等指标。Structure Comprehending分别求解原表和 `_swap` 表，比较两次回答的一致性。**结构一致性不等于标准答案准确率。**

`realhit_score.json` 先列 `Overall`，再列上述三类；每组均包含 F1、EM、ROUGE-L、SacreBLEU 和 FormatValid，数值为百分制。Overall按全部已记录题目求平均，失败题保留在分母并计0，不是三个类别分数的简单平均。ROUGE-L和SacreBLEU也沿用基线的逐题分数平均方式。

逐题 `format_valid` 为0或1：沿用现有解析器，解析出非空答案且没有任务错误时为1；不要求固定答案前缀，也不等于答案正确。已有结果可在 `src/` 下执行 `python reevaluate_realhit.py --all` 更新三份结果文件；此命令读取已保存的逐题分数，不调用模型，不修改原答案或历史运行配置。也可用 `--results_dir outs/实验目录` 更新一组。

### SpreadsheetBench四种评测模式

通过 `--eval_version` 选择，默认augment。这个参数只适用于SpreadsheetBench，不要传给RealHiT。

| 模式 | 模型输出使用什么值 | 比较规则 |
|---|---|---|
| `augment` | 原输出保存的缓存值 | 增强区域解析、文本strip、CF题的静态样式比较 |
| `official` | 原输出保存的缓存值 | 官方比较器语义，不strip，不检查颜色，未写表名时取标答首表 |
| `aug_recalc` | Office重算后的输出副本 | 同一个augment比较器 |
| `offic_recalc` | 同一套输出重算流程 | 同一个official比较器 |

标答始终读取原缓存，不重算、不按题号修订引用。augment当前修订标记是 `augment_fill_merge_20261213`：填充按类型比较有效颜色，兼容Office整行/整列合并写法。它仍只检查基础静态样式，不能据此宣称完整验证动态条件格式。

两个重算模式共用 `recalc_spreadsheet/`，不覆盖原 `spreadsheet/`。普通augment/official不需要Office；重算模式要求LibreOffice7.5+，本机 `src/recalc_config.json` 已配置26.8.3.1，可用 `--eval_soffice PATH`覆盖。后者与Linux截图服务的Office选择是两个配置入口。

具体可移植规则见基线目录的 [augment口径](../table_baselines/SpreadsheetAgent/SpreadsheetBench_augment评测口径.md) 和 [aug_recalc口径](../table_baselines/SpreadsheetAgent/SpreadsheetBench_aug_recalc评测口径.md)。

## 5. 启动服务：两个终端分别运行

以下是本机命令。若conda命令尚未初始化，先执行 `source /mnt/data/zhw/miniconda3/etc/profile.d/conda.sh`。

### 终端A：截图服务

```bash
conda activate spreadsheetagent
cd /mnt/data/zhw/SpreadsheetAgent-single-agent/src
python -u core/excel2image_linux.py --host 127.0.0.1 --port 18007 --dpi 200
```

### 终端B：Python执行服务

```bash
conda activate spreadsheetagent
cd /mnt/data/zhw/SpreadsheetAgent-single-agent/src/code_exec_docker
bash start_jupyter_server.sh
```

默认监听18087；可用 `bash start_jupyter_server.sh 18090`指定其他端口，任务中的 `--code_exec_url`也要对应修改。执行器需要Docker及 `docker.io/xingyaoww/codeact-executor` 镜像。

两个终端保持运行；关闭服务终端会影响任务。长时间运行可使用tmux。已启动的服务无需重复启动。

## 6. 运行实验：在第三个终端执行

推荐使用根目录的 [run_single_agent.sh](run_single_agent.sh)：模型、推理参数和数据集选择集中在开头，自动生成符合现有规则的run_name。激活环境后执行 `bash run_single_agent.sh --dry-run` 预览，执行 `bash run_single_agent.sh` 开始实验。换模型时可复制脚本到同一项目目录再修改配置。下方保留手动命令说明。

### 6.1 先设置公共参数

当前命令示例使用你提供的Gemma服务；服务地址和key应以实际部署为准。

```bash
conda activate spreadsheetagent
cd /mnt/data/zhw/SpreadsheetAgent-single-agent/src

export no_proxy='127.0.0.1,localhost,10.26.35.37'

# 每次新实验生成一个标签，避免与已有目录冲突。
RUN_TAG="$(TZ=Asia/Shanghai date +%Y%m%d_%H%M%S)"

COMMON_ARGS=(
  --url http://10.26.35.37:33374/v1
  --model_name gemma-4-12B-it
  --api_key 1234
  --code_exec_url 127.0.0.1:18087
  --excel2image_url 127.0.0.1:18007
  --agent_policy legacy
  --workers 2
  --max_turns 20
  --max_tokens 4096
  --no-thinking
  --temperature 0
  --top_p 1
  --save_images
)
```

**下面的任务命令必须在定义COMMON_ARGS的同一终端执行。** 它是Bash数组，不会自动继承到新终端、tmux窗口或子bash。新开窗口时完整重做6.1，不要只复制任务命令。可以用 `declare -p COMMON_ARGS`检查它是否存在。

| 常用参数 | 含义 |
|---|---|
| `--model_name` | 请求模型、服务预检与config.json使用同一个模型名；覆盖旧模型环境变量 |
| `--api_key` | 优先使用此参数，未传时读取API_KEY；none/null关闭认证；不写入config.json |
| `--workers 2` | 同时求解两道题，不是两个协作Agent |
| `--max_turns 20` | 每次会话最多20轮 |
| `--max_tokens 4096` | 单次生成上限，客户端可能按剩余上下文缩小 |
| `--no-thinking` | 关闭模型服务支持的thinking生成模式 |
| `--save_images` | 保存对话引用的图片，默认开启；关闭用 `--no-save_images` |
| `--run_name` | 精确指定outs下的实验目录名；覆盖旧suffix自动前缀规则 |

模型服务需要支持工具调用、图片输入和 `/tokenize`。API key支持 `--api_key`，未传时读取 `API_KEY`，均未设置则不携带认证头；不再读取 `SPREADSHEET_API_KEY`。模型名优先使用 `--model_name`，未传时仍兼容 `SPREADSHEET_MODEL_NAME`、`MODEL_NAME`，最后使用默认模型 `Qwen3.5-2B`。Key不写入config.json。旧的 `SPREADSHEET_TRACE_IMAGE_STORE` 不再需要设置。

### 6.2 选择要跑的数据集

三个命令是三个独立实验，按需要选择；也可顺序运行。

RealHiTBench，2384题：

```bash
python -u realhit.py "${COMMON_ARGS[@]}" \
  --run_name "realhitbench_2384__gemma4_12b_it__legacy__${RUN_TAG}"
```

SpreadsheetBench，原始912题：

```bash
python -u spreadsheet.py "${COMMON_ARGS[@]}" \
  --dataset spreadsheet --eval_version augment \
  --run_name "spreadsheetbench_all912__gemma4_12b_it__legacy__${RUN_TAG}"
```

SpreadsheetBench，Verified完整400题：

```bash
python -u spreadsheet.py "${COMMON_ARGS[@]}" \
  --dataset verified --eval_version augment \
  --run_name "spreadsheetbench_verified400__gemma4_12b_it__legacy__${RUN_TAG}"
```

若改策略或模型，请同步修改实际参数和目录标签。目录名只是标签，里面写legacy并不会自动选择legacy。

新实验目录必须为空或不存在。中断后不能按旧规则恢复，再次运行应换新RUN_TAG/run_name；不要把新运行写进已有历史结果。控制台会显示任务进度，但不会额外保存progress文件。

需要小样本排查时可自行添加 `--task_ids`，且使用带debug标识的新目录，避免与完整数据集成绩混淆。例如：

```bash
python -u spreadsheet.py "${COMMON_ARGS[@]}" \
  --dataset verified --task_ids 105-24 --eval_version augment \
  --run_name "debug_verified__gemma4_12b_it__legacy__${RUN_TAG}"
```

### 6.3 只重评已有Excel，不重新调用模型

只读重评不依赖截图和Python执行服务，也不执行保存的solution。完成推理后，能用同一批最终Excel比较不同评测模式。

例如，对刚才的Verified实验一次计算四种分数：

```bash
python reevaluate_spreadsheet.py \
  --dataset verified \
  --results_dir "outs/spreadsheetbench_verified400__gemma4_12b_it__legacy__${RUN_TAG}" \
  --all_modes --workers 16 --overwrite
```

原始912实验对应改成 `--dataset spreadsheet` 和它的结果目录即可。只评一种模式时，用 `--eval_version aug_recalc`等参数替换 `--all_modes`。

`--overwrite`只允许替换所选模式的评分JSON，不覆盖推理JSONL或原始Excel。上例已存在augment分数，因此显式允许替换。重算模式会准备输出副本；正常重评可能再次计算时间/随机公式，与仅复用已验证旧快照的“规则变更回归对照”要区分。

## 7. 最后会保存什么，先看哪个文件

SpreadsheetBench一次新实验的典型结果：

```text
src/outs/<run_name>/
  config.json
  spreadsheet.jsonl
  spreadsheet_eval_augment.json
  spreadsheet_accuracy_augment.json
  spreadsheet/                 最终输出Excel
  images/                      实际引用的图片，如有且开启保存
```

额外评其他模式时会多出对应的 `spreadsheet_eval_<模式>.json`、`spreadsheet_accuracy_<模式>.json`。重算模式另有共享 `recalc_spreadsheet/`。

RealHiT的新实验对应：

```text
src/outs/<run_name>/
  config.json
  realhit.jsonl
  realhit_eval.json
  realhit_score.json
  images/                      如有且开启保存
```

| 想知道什么 | 看哪里 |
|---|---|
| 实际用了哪个模型、策略、数据和代码版本 | config.json |
| 总体/分类正确率 | SpreadsheetBench的accuracy文件，或realhit_score.json |
| 哪道题失败、哪个用例不同 | xxx_eval.json及JSONL中的error/工具事件 |
| 模型最终答案/程序、工具调用和观察 | xxx.jsonl |
| 最终生成的表格 | spreadsheet/ |

completed表示求解/执行流程完成，不代表答对；正确性看具体指标。出现blocked_services通常表示还没通过服务预检，可先看config.json中的error。JSONL随单题完成写入，最后按数据顺序整理；异常中断时可能只保留部分已完成记录，不能把部分结果冒充全量。

### 保存的日志会截断，模型实际输入不因此改变

- 原问题、路径、目标区域和输出约束完整保留；用户提示中的表格预览最多约2000字符。
- 后续普通用户反馈最多约2000字符；助手解释、工具长文本和执行输出通常最多约4000字符，保留首尾并注明省略。
- 工具参数保持可解析JSON；最终solution、错误及评分完整保留。
- 系统提示放在config.json，RealHiT对话只在runs中保存一份；事件用tool_call_id引用已有消息，避免重复大段内容。
- 图片默认单独存盘并去重，JSONL引用相对路径；关闭存图也不影响模型接收图片。

因此JSONL适合浏览和错误分析，不能直接当成未截断的完整请求重放。主入口不再保存checkpoint、progress、manifest或独立traces。

## 8. 常见问题

| 现象 | 原因与处理 |
|---|---|
| 连8007或旧模型地址失败 | 可能没在当前终端设置COMMON_ARGS；重做6.1。截图当前默认18007，显式参数优先 |
| FileExistsError | run_name指向非空目录；换新实验标签，不恢复、不覆盖旧运行 |
| 端口已占用 | 已有服务监听；确认地址后复用，或换端口并同步任务参数 |
| curl能连，模型仍拒绝请求 | 端口通不代表图片、工具调用和tokenize都兼容；查看实际HTTP错误 |
| 超过400个单元格 | 缩小read_excel_region范围，或让模型用Python搜索/汇总 |
| 重算模式报Office版本不足 | 指定7.5+二进制或检查recalc_config.json；系统默认Office可能与本机配置不是同一个版本 |
| 任务已completed但分数为0 | 程序能运行和答案正确是两件事；查看逐例失败原因 |

## 9. 想读代码，从哪些文件开始

| 文件 | 职责 |
|---|---|
| [src/core/solver/spreadsheet.py](src/core/solver/spreadsheet.py) | 一题电子表格任务：构造提示、挂载、提交试跑、正式执行和评分 |
| [src/core/solver/single_agent.py](src/core/solver/single_agent.py) | 主模型工具循环、三种策略、提交条件、预检和参数 |
| [src/core/utils.py](src/core/utils.py) | 模型HTTP请求、上下文预算、原值/Python/图像/LaTeX工具 |
| [src/core/solver/realhit.py](src/core/solver/realhit.py) | 问答提示、答案解析、原表/swap会话及QA评分 |
| [src/core/datasets.py](src/core/datasets.py) | 912/400元数据和用例路径适配，不创建数据副本 |
| [src/core/eval/spreadsheet_modes.py](src/core/eval/spreadsheet_modes.py) | 四种评分模式的统一路由和统计 |
| [src/core/eval/spreadsheet_style_compat.py](src/core/eval/spreadsheet_style_compat.py) | augment的填充色和合并范围读取兼容 |
| [src/core/run_store.py](src/core/run_store.py) | 配置及精简日志保存、图片开关和任务结果落盘 |
| [src/code_exec_docker/start_jupyter_server.sh](src/code_exec_docker/start_jupyter_server.sh) | 执行服务启动入口 |
| [src/code_exec_docker/jupyter.py](src/code_exec_docker/jupyter.py) | 创建Docker容器和执行Jupyter代码 |
