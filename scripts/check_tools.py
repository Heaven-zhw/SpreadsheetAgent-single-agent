"""Real model + real workbook tool roundtrip; NOT a benchmark accuracy test."""
import argparse
from pathlib import Path
import sys

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from core import utils
from core.solver.single_agent import SingleAgent, stage_workbook


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--input', required=True)
    parser.add_argument('--sheet', required=True)
    parser.add_argument('--range', required=True)
    parser.add_argument('--out', required=True)
    parser.add_argument('--url', default='http://10.26.33.94:8881/v1')
    parser.add_argument('--code_exec_url', default='127.0.0.1:18085')
    parser.add_argument('--excel2image_url', default='127.0.0.1:8007')
    args = parser.parse_args()
    out = Path(args.out).resolve()
    workbook = stage_workbook(args.input, out / 'input')
    messages, events = [], []
    required = {'read_excel_region', 'convert_excel_to_latex', 'convert_excel_to_image', 'execute_python'}

    def receive(answer):
        seen = {e.get('name') for e in events if e.get('status') == 'ok'}
        if missing := required - seen:
            raise ValueError('Tool integration check still needs successful calls: ' + ', '.join(sorted(missing)))
        return {'required_observation_tools_returned': True}

    prompt = (f'This is a TOOL INTEGRATION CHECK, not a benchmark score. '
              f'Workbook: /mnt/data/input/{workbook.name}; sheet: {args.sheet}; range: {args.range}. '
              'Use all FOUR observation tools on that same small region in this order: '
              'read_excel_region, convert_excel_to_latex, convert_excel_to_image, execute_python. '
              'Inspect the image when it returns. Python should print the actual cell values. '
              'Then submit_result with a short description of the visible values. '
              'Keep actions concise. Do not read other ranges. No reference answer exists.')
    report = dict(kind='tool_integration_check_not_benchmark', input=str(Path(args.input).resolve()),
                  sheet=args.sheet, range=args.range, model_url=args.url)
    try:
        answer = SingleAgent(url=args.url, code_exec_url=args.code_exec_url,
                             excel2image_url=args.excel2image_url, thinking=False,
                             max_turns=12, max_tokens=2048).run(
            prompt, {str(workbook.parent): '/mnt/data/input'}, messages, events,
            out / 'trace.json', submit=receive)
        report.update(status='submitted', answer=answer)
    except Exception as error:
        report.update(status='failed', error=str(error))
    report['successful_tools'] = sorted({e['name'] for e in events if e.get('status') == 'ok' and e.get('name')})
    utils.save_json_atomic(report, out / 'result.json')
    print(report, flush=True)
    return 0 if report['status'] == 'submitted' else 1


if __name__ == '__main__':
    raise SystemExit(main())
