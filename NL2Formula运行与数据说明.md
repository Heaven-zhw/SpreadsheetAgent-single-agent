# NL2Formula 在当前 SpreadsheetAgent 仓库中的接口

## 当前状态

2026-11-19：已加入原始测试数据、输入适配、原生提取调用、公式 Solver、官方模拟器评分与逐题断点。没有修改其他数据集的 Agent 轮数、提示或评分。数据与后端读取已经实测；原 10.26.35.171:33370 不可达。用户随后提供 Qwen3.5-4B 接口 `http://10.26.35.37:8881/v1/`；从 NLP-169 直接连接该端口及带 Authorization 请求模型列表均返回 Connection refused，四题入口也在服务预检处停止。记录见 `src/outs/nl2formula_qwen35_4b_smoke4_v1/stage.json`。当前 home 仓库的 Python 执行服务 18084 可连接，截图通道 8007 不可连接。因此尚无本次模型生成或准确率结果，参考公式自检不能当成模型成绩。

## 数据没有被重写

- 原始公开 `dataset/test.json` 按字节复制为 `src/data/nl2formula/test.json`，SHA256 为 `63c20a139ffac17dcec8cd26515c337848f303f2ee2d655a5a2ca1ba72d4d983`。
- 3,136 个表格对象，10,111 道问题；一个表格可以对应多个问题，不是三组测试用例。
- 原始 Table、Question、Formula、Formula2、Level 均按发布内容读取；不清洗拼写、货币符号、空字符串、数值字符串、行列顺序。
- 每个题目 ID 采用原文件位置，如 `t00000_q000`。这是本地索引，原 TableName 保留。
- 原始 Table 数组含展示用行号、列字母。为复用原 Excel 提取器，将完整数组逐格写入 `table.xlsx`，所有单元格均保留为字符串。没有删除首行首列，也没有把 `001` 改为数字 1。
- 这份 Excel 是查看副本，没有伪造原始样式和合并关系。数据集坐标 A1 对应查看副本物理单元格 B2，A2 对应 B3；映射明确进入提取和求解提示。最终公式使用原始数据集坐标。
- 各表的 `raw_table.json` 仅含原 TableName 和 Table，不含问题答案。Python 容器只挂载当前表的输入目录，不能从该挂载读取原始测试文件里的 Formula/Formula2。
- 结构缓存与实验清单绑定源文件指纹；不同模型应使用不同提取后缀和实验后缀。

## 这是什么表格：真实样例

第一个 TableName 为 `train_2-10535445-3`，是舞蹈比赛组合的排名、分数统计表。它的完整原始 Table 为 12 行、7 列，含一行列字母和一列行号；实际业务表有 6 列、10 条记录、1 行表头。

以下为原始表格的前四条记录，省略展示坐标列：

| Rank by average | Place | Couple | Total | Number of dances | Average |
|---|---|---|---|---|---|
| 1 | 1 | Drew & Cheryl | 305 | 11 | 27.7 |
| 1 | 3 | Stacy & Tony | 305 | 11 | 27.7 |
| 3 | 4 | Lisa & Louis | 197 | 8 | 24.6 |
| 4 | 2 | Jerry & Anna | 254 | 11 | 23.1 |

问题原文：

> What was the lowest rank by average of a couple who had an average of 23 and a total of 115?

要求筛选 Average 为 23 且 Total 为 115 的记录，取 Rank by average 的最小值。任务答案是公式，例如原标答的显式范围表示：

```text
MIN(FILTER(A2:A11, (F2:F11=23)*(D2:D11=115)))
```

官方模拟器执行结果为 5.0；这是标答自检结果，不是模型推理结果。HTML 原始数组预览位于 `src/outs/nl2formula_smoke4_v1/原始表格预览.html`，副本则位于该实验 manifest.json 中 inputs 指向的目录。

另选的两个真实表格分别是电视剧各集的导演、编剧、首播时间、观众数表，以及 ACI 财务表。后者含货币字符串、空表头及重复日期表头；因此并非每张表都是简单人员名单，但公开 JSON 并没有 Excel 原始字体、边框、图片和合并单元格信息。

## 与之前数据集的区别

| 项目 | NL2Formula | 原 SpreadsheetBench | RealHiTBench |
|---|---|---|---|
| 原始发布形式 | JSON 二维字符串数组、问题、公式 | xlsx 工作簿及任务元数据 | xlsx 工作簿及问题元数据 |
| 典型内容 | 比赛成绩、影视资料、财务数据等查询/计算 | 日期金额合并、国家员工计数、格式和工作表编辑 | 就业、农业等复杂结构表格问答 |
| 布局信息 | 有行列位置；JSON 不提供字体、颜色、合并等完整属性 | 保留实际工作簿信息 | 保留实际工作簿信息 |
| 输出对象 | 公式字符串 | 修改后的 Excel | 问答文本，当前子集主要如此 |
| 评分 | EM/EA/ESR/FSM | 指定表、区域与标答比较 | 文本 EM/F1；结构题为一致性 |

## 最小新增链路和文件

```text
src/data/nl2formula/test.json
  → src/nl2formula.py：选择原始题目、准备输入副本、断点与阶段调度
  → core/nl2formula.py：无损读取、输入目录、坐标说明、结构缓存检查
  → 原 core/extractor/base.py + desc.py + utils.py：结构提取
  → core/solver/nl2formula.py：原始表格＋原问题＋结构，原工具循环最多 5 轮
  → 原 utils.model_resp：不提供工具的最终公式提交
  → core/eval/nl2formula.py：公式指标
  → core/eval/formulaspin_reference/：原样保存的官方执行引擎和模拟器
  → outs/nl2formula_<suffix>/：对话、公式、执行结果、评分、断点
```

没有新增另一套 Agent 框架。最终要求改成公式，因而没有复用 SpreadsheetBench 中“禁止 Excel 公式”的提示。提取模式默认沿用 `yaml_desc`，Python/视觉/LaTeX 三种工具都可用，不启用独立验证 Agent。也支持原生 `yaml_desc_latex` 模式，但需要单独标注配置，不能默认为三工具实验。

评分采用当前 FormulaSPIN evaluate.py 的定义：Formula 和 Formula2 均作为可接受参考；EM 只去两端空白；EA 执行比较；ESR 衡量能否执行；FSM 按官方正则替换引用/数字。源代码与指纹见 `formulaspin_reference/SOURCE.json`，其中 evaluate.py 只供对齐审计，不导入它的模型训练依赖。最终输出保留模型原文，不替模型修公式。模拟器自身的括号修复等行为仍属于官方后端，应与真实 Excel 语法兼容区分。

官方执行引擎会提示未安装 xlcalculator，但其当前默认实际执行代码调用的是随附 FormulaSimulator，已在本地实测成功；本接口不依赖 xlcalculator 完成这些模拟执行。EA 是单表上的结果相等，不保证对所有表格恒等。

## 指令

仅准备输入，不请求模型：

```bash
source /home/jiaoyaotian/.venvs/spreadsheetagent-repro/bin/activate
cd /home/jiaoyaotian/SpreadsheetAgent-repro/src
python nl2formula.py --stage prepare \
  --task_ids t00000_q000 t00001_q000 t00001_q002 t02759_q000 \
  --suffix smoke4_v1
```

用户提供的通用环境变量可写成下面形式（URL 是纯文本，不带 Markdown 链接符号）。本项目的 `--url` 参数另需转换为 `IP:端口`，模型名使用 `SPREADSHEET_MODEL_NAME`。接口恢复后还需核对模型列表实际返回的 ID：

```bash
export MODEL_NAME='Qwen3.5-4B'
export MODEL_API_URL='http://10.26.35.37:8881/v1/'
export API_KEY='123'
export NL2FORMULA_API_ADDR='10.26.35.37:8881'
export SPREADSHEET_MODEL_NAME="$MODEL_NAME"
export NO_PROXY="${NO_PROXY:+$NO_PROXY,}${NL2FORMULA_API_ADDR%:*},localhost,127.0.0.1,::1"
export no_proxy="$NO_PROXY"

python -u nl2formula.py --stage all \
  --task_ids t00000_q000 t00001_q000 t00001_q002 t02759_q000 \
  --url "$NL2FORMULA_API_ADDR" --vision_url "$NL2FORMULA_API_ADDR" \
  --code_exec_url 127.0.0.1:18084 --excel2image_url 127.0.0.1:8007 \
  --extractor yaml_desc --extract_suffix qwen35_4b_nothink_nl2formula_v1 \
  --suffix qwen35_4b_smoke4_v1 --workers 2 --temperature 0 --top_p 1
```

原 Windows 截图服务在模型需要视觉工具时仍需保持启动；Python 执行服务为当前 home 仓库的 18084。运行前入口会实测模型列表与 Python 执行服务；若不可用，stage.json 记 blocked_services，不能宣称已经评测。

注意：原 `core/utils.py:model_resp` 当前不读取通用的 `MODEL_API_URL` 或 `API_KEY`，而是根据 `--url` 拼接地址，并读取 `SPREADSHEET_MODEL_NAME`。它也尚未发送 Authorization 请求头；如果服务启用密钥校验，需要在接口恢复后根据真实的 401 响应补上认证支持。此次失败发生在 TCP 连接阶段，尚未到 HTTP 认证或工具调用阶段。

四题分别覆盖 easy、medium、hard、Calculation，涉及 3 张原始表。同配置重复同命令可续跑，正常完成但答错的题不会自动重做，接口失败或最终输出截断的题会重试。

全测试集命令：去掉 `--task_ids ...`，把 `--suffix` 改为 `qwen35_4b_test_v1`，其余配置保持一致；即跑 10,111 题。不要将小样本结果当成全量结果。当前尚未启动全量。

结果文件：`manifest.json`、`stage.json`、`progress.json`、`accuracy.json`、`eval.json`、`checkpoints/nl2formula/*.json`。进程中断时以逐题断点和 progress 为准，eval.json 在整批返回时生成。仅 prepare 不会生成模型成绩。

## 已完成的核验

- 四项新增测试覆盖真实 JSON/Excel 逐格一致、字符串和坐标保留、与官方评分函数一致、截断与无效结构不能当成功。
- 连同原有测试，共 11 项通过。
- 真实 Docker 后端读取第一个表的两种输入，输出 ALL_CELLS_IDENTICAL。
- 四题参考公式执行自检均成功，结果分别为 5.0、["\"No Excuses\"" ]、空列表、0.027012987012987013。空列表也属于该原始参考公式在当前模拟器上的结果，没有替换问题或修正标答。
- `reference_checks.json` 与 `real_executor_fidelity.json` 是后端核验记录；明确不是模型作答结果。

## 原始来源

- https://github.com/timetub/NL2Formula/blob/main/dataset/test.json
- https://github.com/xTronzZ/FormulaSPIN
- https://arxiv.org/pdf/2607.19354
