#!/usr/bin/env bash
# 用法：激活 spreadsheetagent 环境、启动服务，然后 bash run_single_agent.sh。
# 新模型：将本脚本复制到同一项目目录，修改下面的配置即可。
set -euo pipefail

# ==================== 1. 每次实验修改这里 ====================

MODEL_NAME="gemma-4-12B-it"
MODEL_URL="http://10.26.35.37:33374/v1"
# MODEL_NAME="Qwen3.5-9B"
# MODEL_URL="http://10.26.35.37:33370/v1"

# 空字符串表示根据 MODEL_NAME 自动命名；也可以手动指定目录标签。
# gemma-4-12B-it -> gemma4_12b_it；Qwen3.5-35B-A3B -> qwen3_5_35b_a3b
MODEL_TAG="gemma4_12b_it"
# MODEL_TAG="qwen3_5_9b"

AGENT_POLICY="${AGENT_POLICY:-legacy}"  # legacy / autonomous / agenda

# 独立开关，可在运行命令前设置同名环境变量。
ENABLE_REGION_PROBE="${ENABLE_REGION_PROBE:-0}"
GROUNDING_MODE="${GROUNDING_MODE:-off}"
ENABLE_EXECUTION_VERIFICATION="${ENABLE_EXECUTION_VERIFICATION:-0}"
STRICT_EXECUTION_VERIFICATION="${STRICT_EXECUTION_VERIFICATION:-0}"
ENABLE_OUTPUT_AUDIT="${ENABLE_OUTPUT_AUDIT:-0}"

# 按数组顺序依次运行；只跑一项或两项时，删除不需要的名称。
# realhit     = RealHiTBench，2384题
# spreadsheet = SpreadsheetBench，原始912题
# verified    = SpreadsheetBench Verified，完整400题
# all_912_clean = SpreadsheetBench，清洗后的800题
# verified_400_clean = SpreadsheetBench Verified，清洗后的376题
# DATASETS=(realhit spreadsheet verified)
DATASETS=(realhit_complex_800 spreadsheet_400_complex)
# DATASETS=(verified)

# 只用于 SpreadsheetBench，RealHiT 不传这个参数。
EVAL_VERSION="augment"  # augment / official / aug_recalc / offic_recalc


RUN_TAG="$(TZ=Asia/Shanghai date +%Y%m%d_%H%M%S)"
PYTHON_BIN="python"  # 使用当前已激活环境中的 Python

COMMON_ARGS=(
  --url "$MODEL_URL"
  --model_name "$MODEL_NAME"
  --api_key 1234
  --code_exec_url 127.0.0.1:18087
  --excel2image_url 127.0.0.1:18007
  --agent_policy "$AGENT_POLICY"
  --workers 8
  --max_turns 20
  --max_tokens 4096
  --no-thinking
  --temperature 0
  --top_p 1
  --save_images
)
# 使用环境变量认证：删除 --api_key 1234，运行前 export API_KEY='你的密钥'。
# 关闭认证：--api_key none。启用思考：--thinking。不保存图片：--no-save_images。

# ==================== 2. 自动生成目录名 ====================

SCRIPT_DIR="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
SRC_DIR="$SCRIPT_DIR/src"

DRY_RUN=0
case "${1:-}" in
  "") ;;
  --dry-run) DRY_RUN=1; shift ;;
  *) echo "用法：bash $0 [--dry-run]" >&2; exit 1 ;;
esac
if (( $# != 0 )); then
  echo "用法：bash $0 [--dry-run]" >&2
  exit 1
fi

if [[ -z "$MODEL_TAG" ]]; then
  MODEL_TAG="$(printf '%s' "$MODEL_NAME" | LC_ALL=C tr '[:upper:]' '[:lower:]' |
    sed -E 's/^gemma-([0-9])/gemma\1/; s/[^a-z0-9]+/_/g; s/^_+//; s/_+$//')"
fi
for TAG in "$MODEL_TAG" "$RUN_TAG"; do
  if [[ ! "$TAG" =~ ^[a-z0-9][a-z0-9_.-]*$ ]]; then
    echo "MODEL_TAG 和 RUN_TAG 只能包含小写字母、数字、下划线、点和短横线，且以字母或数字开头。" >&2
    exit 1
  fi
done
case "$AGENT_POLICY" in
  legacy|autonomous|agenda) ;;
  *) echo "不支持的 AGENT_POLICY：$AGENT_POLICY" >&2; exit 1 ;;
esac
case "$GROUNDING_MODE" in
  off|header|hierarchical|candidate) ;;
  *) echo "GROUNDING_MODE 仅支持 off/header/hierarchical/candidate" >&2; exit 1 ;;
esac
if [[ ! "$ENABLE_REGION_PROBE$ENABLE_EXECUTION_VERIFICATION$STRICT_EXECUTION_VERIFICATION$ENABLE_OUTPUT_AUDIT" =~ ^[01]{4}$ ]]; then
  echo "功能开关仅支持 0 或 1" >&2
  exit 1
fi
FEATURE_TAG=""
if [[ "$ENABLE_REGION_PROBE" == 1 ]]; then
  COMMON_ARGS+=(--enable_region_probe)
  FEATURE_TAG+="__probe"
fi
if [[ "$GROUNDING_MODE" != off ]]; then
  COMMON_ARGS+=(--grounding_mode "$GROUNDING_MODE")
  FEATURE_TAG+="__${GROUNDING_MODE}"
fi
if [[ "$STRICT_EXECUTION_VERIFICATION" == 1 ]]; then
  COMMON_ARGS+=(--strict_execution_verification)
  FEATURE_TAG+="__strict_ecv"
fi
if [[ "$ENABLE_OUTPUT_AUDIT" == 1 ]]; then
  COMMON_ARGS+=(--enable_output_audit)
  FEATURE_TAG+="__output_audit"
fi
if [[ "$ENABLE_EXECUTION_VERIFICATION" == 1 ]]; then
  COMMON_ARGS+=(--enable_execution_verification)
  FEATURE_TAG+="__audit"
fi
case "$EVAL_VERSION" in
  augment|official|aug_recalc|offic_recalc) ;;
  *) echo "不支持的 EVAL_VERSION：$EVAL_VERSION" >&2; exit 1 ;;
esac
if (( ${#DATASETS[@]} == 0 )); then
  echo "请在 DATASETS 中至少选择一个数据集。" >&2
  exit 1
fi

# 在开始实验前检查所有名称，spreadsheet_400 与 verified 是同一数据集。
declare -A SEEN_DATASETS=()
for DATASET in "${DATASETS[@]}"; do
  case "$DATASET" in
    realhit|realhit_complex_800|spreadsheet|verified|spreadsheet_400_complex|all_912_clean|verified_400_clean) ;;
    spreadsheet_400) DATASET="verified" ;;
    *) echo "不支持的数据集：$DATASET" >&2; exit 1 ;;
  esac
  if [[ -n "${SEEN_DATASETS[$DATASET]:-}" ]]; then
    echo "重复选择了数据集：$DATASET" >&2
    exit 1
  fi
  SEEN_DATASETS[$DATASET]=1
done

# ==================== 3. 按选择依次运行 ====================

cd "$SRC_DIR"
for DATASET in "${DATASETS[@]}"; do
  case "$DATASET" in
    realhit) PREFIX="realhitbench_2384" ;;
    realhit_complex_800) PREFIX="realhitbench_complex_800" ;;
    spreadsheet) PREFIX="spreadsheetbench_all912" ;;
    all_912_clean) PREFIX="spreadsheetbench_all912_clean" ;;
    verified|spreadsheet_400) PREFIX="spreadsheetbench_verified400" ;;
    verified_400_clean) PREFIX="spreadsheetbench_verified400_clean" ;;
    spreadsheet_400_complex) PREFIX="spreadsheetbench_complex" ;;
  esac
  EXTRA_ARGS=()
  TAG="$FEATURE_TAG"
  RUN_NAME="${PREFIX}__${MODEL_TAG}__${AGENT_POLICY}${TAG}__${RUN_TAG}"

  if [[ "$DATASET" == realhit* ]]; then
    COMMAND=("$PYTHON_BIN" -u realhit.py "${COMMON_ARGS[@]}" "${EXTRA_ARGS[@]}" --dataset "$DATASET" --run_name "$RUN_NAME")
  else
    COMMAND=("$PYTHON_BIN" -u spreadsheet.py "${COMMON_ARGS[@]}"
      "${EXTRA_ARGS[@]}" --dataset "$DATASET" --eval_version "$EVAL_VERSION" --run_name "$RUN_NAME")
  fi

  printf '\n数据集：%s\n模型：%s\n结果目录：%s/outs/%s\n' "$DATASET" "$MODEL_NAME" "$SRC_DIR" "$RUN_NAME"
  if (( DRY_RUN )); then
    # 预览参数时隐藏 key；实际执行仍使用原始参数。
    HIDE_NEXT=0
    for ARG in "${COMMAND[@]}"; do
      if (( HIDE_NEXT )); then
        printf '%q ' '<hidden>'
        HIDE_NEXT=0
      else
        printf '%q ' "$ARG"
        if [[ "$ARG" == "--api_key" ]]; then HIDE_NEXT=1; fi
      fi
    done
    printf '\n'
  else
    # 某条命令以非零状态退出时停止，后续数据集不再启动。
    "${COMMAND[@]}"
  fi
done
