"""Replay saved screenshot requests and check image feedback; not a benchmark score."""
import argparse
import base64
import io
import json
from pathlib import Path
import sys

from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'src'))
from core import utils
from core.solver.single_agent import SingleAgent, stage_workbook


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--checkpoints', required=True)
    parser.add_argument('--out', required=True)
    parser.add_argument('--url', default='http://10.26.33.159:33370/v1')
    parser.add_argument('--excel2image_url', default='127.0.0.1:8007')
    args = parser.parse_args()
    out = Path(args.out).resolve()
    out.mkdir(parents=True, exist_ok=True)
    rows, model_case = [], None
    for path in sorted(Path(args.checkpoints).glob('*.json')):
        record = json.loads(path.read_text())
        for event in record.get('events', []):
            if event.get('name') != 'convert_excel_to_image':
                continue
            parameters = event['arguments']
            parameters = json.loads(parameters) if isinstance(parameters, str) else parameters
            folder = out / str(record['id'])
            workbook = stage_workbook(Path(record['real_dir']) / record['input_file'], folder / 'input')
            mounts = {str(workbook.parent): '/mnt/data/input'}
            row = dict(id=record['id'], original_error=event.get('error'), arguments=parameters)
            try:
                result = utils.convert_excel_to_image(parameters, mount_dir=mounts,
                                                      excel2image_url=args.excel2image_url)
                encoded = result['image_message']['content'][1]['image_url']['url'].split(',', 1)[1]
                pixels = base64.b64decode(encoded)
                with Image.open(io.BytesIO(pixels)) as image:
                    image.load()
                    row.update(status='ok', dimensions=list(image.size))
                (folder / 'screenshot.png').write_bytes(pixels)
                row['observation'] = json.loads(result['content'])
                if str(record['id']) == '73-45':
                    model_case = (parameters, mounts)
            except Exception as error:
                row.update(status='error', error=str(error))
            rows.append(row)
            utils.save_json_atomic(dict(kind='screenshot_replay_not_benchmark', requests=rows), out / 'result.json')
            print(f"[{len(rows)}/13] {record['id']}: {row['status']}", flush=True)

    model_result = dict(status='not_run')
    if model_case:
        parameters, mounts = model_case
        agent = SingleAgent(url=args.url, excel2image_url=args.excel2image_url, max_turns=8, max_tokens=2048)
        # This integration check requires image evidence; formal evaluation still
        # uses the unchanged autonomous tool selection policy.
        agent.tools = [tool for tool in agent.tools if tool['function']['name'] in
                       ('read_excel_region', 'convert_excel_to_image', 'submit_result')]
        messages, events = [], []

        def receive(answer):
            if not any(e.get('name') == 'convert_excel_to_image' and e.get('status') == 'ok' for e in events):
                raise ValueError('Inspect the actual screenshot before submitting this integration check')
            return dict(image_observation_returned=True)

        prompt = (f'This is an image-tool integration check, not a benchmark answer. '
                  f"Read {parameters['path']}, sheet {parameters['sheet_name']}, range {parameters['range']}; "
                  'then call convert_excel_to_image on exactly that region and inspect the returned image. '
                  'Submit a brief description of the visible text and whether any cells use bold red text. '
                  'If you cannot determine a detail, say so. Do not submit before viewing the image.')
        try:
            answer = agent.run(prompt, mounts, messages, events, out / 'model_image_trace.json', submit=receive)
            model_result = dict(status='submitted', answer=answer)
        except Exception as error:
            model_result = dict(status='error', error=str(error))
        model_result['successful_tools'] = [e.get('name') for e in events if e.get('status') == 'ok' and e.get('name')]
    utils.save_json_atomic(dict(kind='screenshot_replay_not_benchmark', requests=rows,
                               model_check=model_result), out / 'result.json')
    print(json.dumps(model_result, ensure_ascii=False), flush=True)
    return 0 if all(row['status'] == 'ok' for row in rows) and model_result['status'] == 'submitted' else 1


if __name__ == '__main__':
    raise SystemExit(main())
