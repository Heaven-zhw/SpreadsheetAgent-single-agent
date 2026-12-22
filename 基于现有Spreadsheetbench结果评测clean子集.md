
用途：在已有verified_400和all_912推理评测结果情况下，取其clean子集进行评测
命令示例：

# verified_400_clean
python src/evaluate_spreadsheet_clean.py \
  --dataset verified_400_clean \
  --results_dir src/outs/spreadsheetbench_verified400__gemma4_12b_it__legacy__20261215_112812 \
  --eval_version augment \
  --workers 8 \
  --overwrite

# all_912_clean
python src/evaluate_spreadsheet_clean.py \
  --dataset all_912_clean \
  --results_dir src/outs/spreadsheetbench_all912__gemma4_12b_it__legacy__20261215_160933 \
  --eval_version augment \
  --workers 8 \
  --overwrite

此时输出路径会放在
src/outs/spreadsheet_400_clean/<完整实验名>
src/outs/spreadsheet_clean/<完整实验名>

而直接在clean子集推理评测的结果在src/outs/<新完整实验名>，以加以区分

