"""FormulaSPIN's EM/EA/ESR/FSM definitions with its unmodified execution backend."""
import re

from .formulaspin_reference.execution_engine import FormulaExecutor, ExecutionStatus


def references(task):
    return list(dict.fromkeys(task[k] for k in ('Formula', 'Formula2') if task.get(k)))


def sketch(formula):
    return re.sub(r'\b\d+\b', 'Num', re.sub(r'[A-Z]+\d+', 'Cell', formula))


def score_formula(prediction, task):
    executor = FormulaExecutor(use_xlwings=False)
    refs = references(task)
    if not refs:
        raise ValueError('Question has no reference formula')
    pred_result = executor.execute_formula(prediction, task['Table'])
    ref_results = [executor.execute_formula(ref, task['Table']) for ref in refs]
    return dict(
        exact_match=100.0 * any(prediction.strip() == ref.strip() for ref in refs),
        execution_accuracy=100.0 * any(executor.compare_results(pred_result, r)
                                     for r in ref_results),
        execution_success_rate=100.0 * (pred_result.status == ExecutionStatus.SUCCESS),
        sketch_match=100.0 * any(sketch(prediction) == sketch(ref) for ref in refs),
        prediction_status=pred_result.status.value,
        prediction_value=pred_result.value,
        prediction_error=pred_result.error,
        reference_results=[dict(formula=f, status=r.status.value, value=r.value, error=r.error)
                           for f, r in zip(refs, ref_results)],
    )


METRICS = ('exact_match', 'execution_accuracy', 'execution_success_rate', 'sketch_match')


def summarize(results, total):
    return {key: sum((r.get('eval') or {}).get(key, 0) for r in results) / total
            for key in METRICS}
