"""Read unchanged NL2Formula JSON and make an input-only Excel viewing copy."""
import hashlib
import json
from pathlib import Path

from openpyxl import Workbook

from .utils import save_json_atomic

DEFAULT_DATA = Path(__file__).resolve().parents[1] / 'data/nl2formula/test.json'

# The raw array includes a display row and column of coordinate labels.
COORDINATES = (
    'raw_table.json contains the original Table array, unchanged. Its first row '
    'contains column labels, and its first column contains row labels. table.xlsx '
    'is a literal viewing copy of this array, including those labels; every value '
    'remains a string. Dataset coordinate A1 is therefore physical Excel cell B2; '
    'dataset A2 is physical B3. Do not confuse display labels with table data. '
    'Explicit-range formulas use the dataset coordinates. In the benchmark short '
    'notation, A1 denotes the entire A data column, excluding its header. '
    'Use the original dataset coordinates in your final formula, never the '
    'one-row/one-column offset coordinates of the viewing workbook.'
)


def read_tasks(path=DEFAULT_DATA, task_ids=None, limit=None):
    """IDs are original zero-based table/question indexes, not rewritten questions."""
    path = Path(path).resolve()
    digest = hashlib.sha256(path.read_bytes()).hexdigest()
    tables = json.loads(path.read_text(encoding='utf-8'))
    selected = set(task_ids) if task_ids else None
    tasks = []
    known = set()
    for ti, table in enumerate(tables):
        for qi, question in enumerate(table['t5Formulas']):
            task_id = f't{ti:05d}_q{qi:03d}'
            known.add(task_id)
            if selected and task_id not in selected:
                continue
            tasks.append(dict(question, id=task_id, table_id=f't{ti:05d}',
                              TableName=table['TableName'], Table=table['Table'],
                              source_sha256=digest))
    if selected and selected - known:
        raise ValueError(f'Unknown task IDs: {sorted(selected - known)}')
    if limit is not None:
        tasks = tasks[:limit]
    if not tasks:
        raise ValueError('No NL2Formula questions selected')
    return tasks


def prepare_table(task, input_root):
    """Only raw table data is mounted; questions and reference formulas stay outside."""
    folder = Path(input_root).resolve() / task['table_id']
    folder.mkdir(parents=True, exist_ok=True)
    payload = dict(TableName=task['TableName'], Table=task['Table'])
    raw = folder / 'raw_table.json'
    changed = not raw.exists() or json.loads(raw.read_text()) != payload
    if changed:
        # Never silently overwrite inputs under existing structure caches.
        if list(folder.glob('table_*_*.json')):
            raise ValueError(f'Input changed under structure cache: {folder}')
        save_json_atomic(payload, raw)
    # Atomic JSON writes default to mode 0600; the native Docker kernel uses a
    # different UID and must be able to read this input-only, answer-free file.
    raw.chmod(0o644)
    workbook = folder / 'table.xlsx'
    if changed or not workbook.exists():
        book = Workbook()
        sheet = book.active
        sheet.title = 'Table'
        for ri, row in enumerate(task['Table'], 1):
            for ci, value in enumerate(row, 1):
                if not isinstance(value, str):
                    raise ValueError('Expected original string cells; refusing type conversion')
                cell = sheet.cell(ri, ci, value)
                cell.data_type = 's'  # Preserve leading = as text, not an Excel formula.
        book.save(workbook)
        book.close()
    return dict(input_file='table.xlsx', real_dir=str(folder),
                mount_dir={str(folder): '/mnt/data'})


def read_structure(folder, suffix):
    path = Path(folder) / f'table_Table_{suffix}.json'
    data = json.loads(path.read_text())
    messages = data.get('messages') or []
    last = messages[-1] if messages else {}
    text = data.get('structure')
    if (data.get('error') is not None or not isinstance(text, str) or not text.strip()
            or last.get('role') != 'assistant' or last.get('tool_calls')
            or last.get('content') != text or 'Traceback (most recent call last)' in text):
        raise ValueError(f'Incomplete structure: {path}')
    return text
