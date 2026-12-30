# 问题驱动的单 Agent SpreadsheetAgent

本项目基于本机 `/mnt/data/zhw/table_baselines/SpreadsheetAgent` 修改。当前主链路把原问题和Excel预览交给同一个模型，通过读表、Python、区域图片和LaTeX工具持续求解，再离线评分。

**第一次使用请读 [单Agent设计与运行](单Agent设计与运行.md)**。文档介绍当前流程、数据位置、四种 Agent 策略、四种评测模式、服务启动、实验运行和结果查看。

`realhit.py` 和 `spreadsheet.py` 均支持 `--model_name`、`--api_key`。
API key优先使用命令行参数，未传时读取 `API_KEY`，均未设置则不携带认证头；`--api_key none` 可关闭认证，不再读取 `SPREADSHEET_API_KEY`。

- [run_single_agent.sh](run_single_agent.sh)：在文件开头修改模型、推理参数和数据集数组，自动生成实验目录名；支持 `bash run_single_agent.sh --dry-run` 预览。
- 用 `AGENT_POLICY=adaptive bash run_single_agent.sh --dry-run` 预览自适应策略。读表后按需推荐局部 LaTeX 或截图，模型可直接提交。脚本默认仍为 `legacy`。
- [结果目录说明](outs结果目录说明.md)：历史全量目录的命名与索引。历史生成范围和当时评测口径需单独确认。


当前数据入口为 `realhit.py` 和 `spreadsheet.py`。SpreadsheetBench支持完整912/400题，评测模式为augment（默认）、official、aug_recalc、offic_recalc。Python代码仍在Docker执行，原始数据直接挂载；Linux截图服务替代旧Windows通道。

新实验不恢复断点，只保存配置、精简交互、逐题评分、汇总评分、最终Excel及可选图片。模型仍直接接收图片和LaTeX，尚未接入独立的LLM/MLLM结构描述工具。
