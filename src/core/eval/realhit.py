"""RealHiTBench aggregation matching the SpreadsheetAgent baseline.

Overall is the mean over questions, including failed questions as zero. Per-question
format_valid is 0/1; aggregate FormatValid is a percentage like the QA metrics.
Format validity follows the existing parser, not strict label syntax or correctness.
"""

from collections import defaultdict


OVERALL_SCORE_KEY = "Overall"
REALHIT_METRICS = ("F1", "EM", "ROUGE-L", "SacreBLEU")
REALHIT_SCORE_ORDER = (
    OVERALL_SCORE_KEY,
    "Fact Checking",
    "Numerical Reasoning",
    "Structure Comprehending",
)


def new_score_lists():
    return defaultdict(lambda: defaultdict(list))


def is_format_valid(result):
    if "format_valid" in result:
        return bool(result["format_valid"])
    eval_scores = result.get("eval", {}) or {}
    model_answer = str(eval_scores.get("Model_Answer") or "").strip()
    return bool(model_answer) and not result.get("error")


def add_scores(score_lists, result):
    question_type = result.get("QuestionType", "Unknown")
    eval_scores = result.get("eval", {}) or {}
    format_valid = 100.0 if is_format_valid(result) else 0.0

    for bucket in (OVERALL_SCORE_KEY, question_type):
        for metric_name in REALHIT_METRICS:
            score_lists[bucket][metric_name].append(eval_scores.get(metric_name))
        score_lists[bucket]["FormatValid"].append(format_valid)


def average_scores(score_lists):
    scores = {}
    ordered_buckets = [
        bucket for bucket in REALHIT_SCORE_ORDER if bucket in score_lists
    ]
    ordered_buckets.extend(
        bucket
        for bucket in sorted(score_lists)
        if bucket not in REALHIT_SCORE_ORDER
    )

    for bucket in ordered_buckets:
        scores[bucket] = {}
        for metric_name in (*REALHIT_METRICS, "FormatValid"):
            values = score_lists[bucket].get(metric_name, [])
            numeric = [value for value in values if value is not None]
            scores[bucket][metric_name] = (
                sum(numeric) / len(values) if values else 0.0
            )
    return scores


def build_eval_entry(result):
    return {
        key: result.get(key, None)
        for key in (
            "id",
            "Question",
            "QuestionType",
            "SubQType",
            "FileName",
            "format_valid",
            "error",
            "eval",
        )
    }


def aggregate_results(results):
    score_lists = new_score_lists()
    for result in results:
        if result is not None:
            add_scores(score_lists, result)
    return average_scores(score_lists)
