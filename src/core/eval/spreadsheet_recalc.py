"""Shared output-only recalculation, matching the local baseline implementation.

No reference fixes or independent comparison rules are applied here.
"""
import hashlib
import html
import io
import json
import os
from pathlib import Path
import re
import signal
import shutil
import subprocess
import tempfile
import threading
import selectors
import zipfile
from xml.etree import ElementTree as ET

from . import spreadsheet_augment as augment
from . import spreadsheet_official as official

SPEC = 'aug_recalc'
PREPROCESSING = 'output_formula_recalculation'
MODES = {'aug_recalc': augment, 'offic_recalc': official}


class _OfficeSession:
    """One private Office profile; the same UNO helper closes each document."""
    def __init__(self, soffice, helper):
        self.work = tempfile.TemporaryDirectory(prefix='recalc_office_worker_')
        self.errors = tempfile.TemporaryFile(mode='w+t')
        bundled_python = Path(soffice).resolve().parent / 'python'
        python = str(bundled_python) if bundled_python.is_file() else '/usr/bin/python3'
        self.process = subprocess.Popen([
            python, str(helper), '--soffice', soffice, '--profile', self.work.name, '--serve'],
            stdin=subprocess.PIPE, stdout=subprocess.PIPE, stderr=self.errors,
            text=True, start_new_session=True)
        try:
            if self.read(70).strip() != 'READY':
                raise RuntimeError('Office worker did not become ready')
        except BaseException:
            self.close()
            raise

    def read(self, timeout):
        with selectors.DefaultSelector() as selector:
            selector.register(self.process.stdout, selectors.EVENT_READ)
            if not selector.select(timeout):
                raise RuntimeError(f'LibreOffice recalculation timed out ({timeout} seconds)')
        line = self.process.stdout.readline()
        if not line:
            self.errors.seek(0)
            raise RuntimeError('Office worker exited: ' + self.errors.read()[-1000:])
        return line

    def calculate(self, source, outdir):
        self.process.stdin.write(json.dumps(dict(source=str(source), outdir=str(outdir))) + '\n')
        self.process.stdin.flush()
        result = json.loads(self.read(120))
        if not result.get('ok'):
            raise RuntimeError(result.get('error', 'Office recalculation failed'))

    def close(self):
        if self.process.poll() is None:
            try:
                self.process.stdin.close()
            except OSError:
                pass
            try:
                self.process.wait(timeout=5)
            except subprocess.TimeoutExpired:
                os.killpg(self.process.pid, signal.SIGKILL)
                self.process.wait()
        self.process.stdout.close()
        if not self.process.stdin.closed:
            self.process.stdin.close()
        self.errors.close()
        self.work.cleanup()
def sha256(path):
    return hashlib.sha256(Path(path).read_bytes()).hexdigest()



def _without_empty_cells(data):
    data = re.sub(rb'<c\b[^>]*(?:/>|>\s*(?:<v\s*/>|<v>\s*</v>)?\s*</c>)', b'', data)
    return re.sub(rb'<row\b[^>]*>\s*</row>', b'', data)



def _formula_cells(path):
    """Return formulas whose caches need verification, using the XLSX XML."""
    result = {}
    ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    with zipfile.ZipFile(path) as archive:
        for name in archive.namelist():
            if name.startswith('xl/worksheets/') and name.endswith('.xml'):
                data = archive.read(name)
                if not re.search(rb'<(?:[A-Za-z_][\w.-]*:)?f(?:\s|>)', data):
                    continue
                with io.BytesIO(_without_empty_cells(data)) as stream:
                    for _, cell in ET.iterparse(stream, events=('end',)):
                        if cell.tag == '{'+ns['m']+'}c':
                            if cell.find('m:f', ns) is not None:
                                cached = cell.find('m:v', ns)
                                valid = cached is not None and (cached.text is not None or cell.get('t') == 'str')
                                result[(name, cell.get('r'))] = valid
                            cell.clear()
                        elif cell.tag == '{'+ns['m']+'}row':
                            cell.clear()
    return result



def _network_formula(archive):
    # Examine formula elements only, never plain worksheet text such as
    # "Didde (Jobs)". Quoted Excel string literals are not function calls.
    for name in archive.namelist():
        if not (name.startswith('xl/worksheets/') and name.endswith('.xml')):
            continue
        for raw in re.findall(rb'<(?:[\w]+:)?f(?:\s[^>]*)?>(.*?)</(?:[\w]+:)?f>', archive.read(name), re.S):
            formula = html.unescape(raw.decode('utf-8'))
            formula = re.sub(r'"(?:[^"]|"")*"', '""', formula)
            if re.search(r'\b(?:WEBSERVICE|RTD|DDE|IMPORTXML|IMPORTDATA)\s*\(', formula, re.I):
                return True
    return False



class FormulaCache:
    """Content-addressed recalculated output copies; never prepare golden files."""

    def __init__(self, root=None, soffice=None, reuse_office=False):
        self.temporary = tempfile.TemporaryDirectory(prefix='recalc_cache_') if root is None else None
        self.root = Path(self.temporary.name if self.temporary else root).resolve()
        config = Path(__file__).resolve().parents[2] / 'recalc_config.json'
        if soffice is None and config.is_file():
            soffice = json.loads(config.read_text())['soffice']
        self.soffice = soffice or shutil.which('libreoffice') or shutil.which('soffice')
        self.version = None
        self.lock = threading.RLock()
        self.file_locks = {}
        self.prepared_copies = {}
        self.reuse_office = reuse_office
        self.office_session = None
        self.office_lock = threading.Lock()

    def __enter__(self):
        return self

    def __exit__(self, *args):
        if self.office_session:
            self.office_session.close()
        if self.temporary:
            self.temporary.cleanup()

    def require_engine(self):
        if self.version is None:
            if not self.soffice:
                raise RuntimeError('recalc requires LibreOffice >= 7.5; use --eval_soffice PATH')
            result = subprocess.run([self.soffice, '--version'], capture_output=True, text=True,
                                    timeout=30, check=True)
            version = result.stdout.strip()
            match = re.search(r'LibreOffice\s+(\d+)\.(\d+)', version)
            if not match or tuple(map(int, match.groups())) < (7, 5):
                raise RuntimeError(f'recalc requires LibreOffice >= 7.5, found {version!r}; '
                                   'use --eval_soffice PATH')
            self.version = version
            print(f'recalc formula engine: {version} ({self.soffice})', flush=True)
        return self.version

    def prepare(self, source):
        # Different workbooks can recalculate concurrently; identical sources share a lock.
        with self.lock:
            file_lock = self.file_locks.setdefault(sha256(source), threading.RLock())
        with file_lock:
            return self._prepare(source)

    def prepare_copy(self, source, output_copy):
        """Reuse the same verified output snapshot across both scoring modes."""
        source, output_copy = Path(source).resolve(), Path(output_copy).resolve()
        if source == output_copy:
            raise ValueError('Recalculated copy must not overwrite the source workbook')
        identity = {'source_sha256': sha256(source), 'engine': self.require_engine(),
                    'helper_sha256': sha256(Path(__file__).with_name('recalc_recalculate.py'))}
        with self.lock:
            entry = self.prepared_copies.get(str(output_copy), {})
            if (all(entry.get(k) == v for k, v in identity.items()) and output_copy.is_file()
                    and entry.get('scored_sha256') == sha256(output_copy)):
                return output_copy
        prepared = self.prepare(source)
        output_copy.parent.mkdir(parents=True, exist_ok=True)
        with self.lock:
            shutil.copy2(prepared, output_copy)
            self.prepared_copies[str(output_copy)] = dict(identity, scored_sha256=sha256(output_copy))
        return output_copy

    def _prepare(self, source):
        source = Path(source).resolve()
        formulas = _formula_cells(source)
        if not formulas:
            return source
        version = self.require_engine()
        with zipfile.ZipFile(source) as archive:
            if _network_formula(archive):
                raise ValueError('Network-accessing formula recalculation is disabled for recalc')
        helper = Path(__file__).with_name('recalc_recalculate.py')
        key = hashlib.sha256((sha256(source) + version + PREPROCESSING + sha256(helper)).encode()).hexdigest()
        target = self.root / key / 'workbook.xlsx'
        if target.is_file():
            metadata = json.loads(target.with_suffix('.json').read_text())
            if metadata['sha256'] != sha256(target):
                raise RuntimeError(f'Formula cache fingerprint mismatch: {target}')
            return target
        self.root.mkdir(parents=True, exist_ok=True)
        # Office profiles create many small files; use the system temporary
        # filesystem instead of the (potentially slow) result/data volume.
        with tempfile.TemporaryDirectory(prefix='recalc_recalc_') as tmp:
            work = Path(tmp)
            inputs, converted = work / 'input', work / 'converted'
            inputs.mkdir(); converted.mkdir()
            shutil.copy2(source, inputs / 'workbook.xlsx')
            # An independent profile also prevents concurrent soffice jobs sharing state.
            bundled_python = Path(self.soffice).resolve().parent / 'python'
            python = str(bundled_python) if bundled_python.is_file() else '/usr/bin/python3'
            if self.reuse_office:
                with self.office_lock:
                    if self.office_session is None:
                        self.office_session = _OfficeSession(self.soffice, helper)
                    try:
                        self.office_session.calculate(inputs / 'workbook.xlsx', converted)
                    except Exception:
                        self.office_session.close()
                        self.office_session = None
                        raise
                returncode, stderr = 0, ''
            else:
                process = subprocess.Popen([
                    python, str(helper), '--soffice', self.soffice, '--profile', str(work / 'profile'),
                    '--outdir', str(converted), str(inputs / 'workbook.xlsx'),
                ], stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True, start_new_session=True)
                try:
                    stdout, stderr = process.communicate(timeout=120)
                except subprocess.TimeoutExpired:
                    os.killpg(process.pid, signal.SIGKILL)
                    process.communicate()
                    raise RuntimeError('LibreOffice recalculation timed out (120 seconds)')
                returncode = process.returncode
            generated = converted / 'workbook.xlsx'
            if returncode or not generated.is_file() or not zipfile.is_zipfile(generated):
                raise RuntimeError('LibreOffice recalculation failed: ' + stderr[-1000:])
            generated.with_suffix('.json').write_text(json.dumps({
                'source_sha256': sha256(source), 'sha256': sha256(generated),
                'engine': version, 'preprocessing': PREPROCESSING,
            }, indent=2))
            # Publish workbook+metadata atomically on the cache filesystem.
            with tempfile.TemporaryDirectory(prefix='.publish_', dir=self.root) as staging:
                published = Path(staging)/'entry'
                shutil.copytree(converted, published)
                try:
                    os.rename(published, target.parent)
                except OSError:
                    if not target.is_file() or not target.with_suffix('.json').is_file():
                        raise
                    metadata = json.loads(target.with_suffix('.json').read_text())
                    if (metadata['source_sha256'] != sha256(source) or metadata['engine'] != version
                            or metadata['sha256'] != sha256(target)):
                        raise RuntimeError(f'Conflicting formula cache: {target}')
        return target



def compare_workbooks(gt_file, proc_file, instruction_type, answer_position, answer_sheet='', *, cache,
                      output_copy=None, eval_version=SPEC):
    """Prepare one output, then delegate all scoring rules to its base mode."""
    backend = MODES[eval_version]
    def compare(path):
        if backend is augment:
            return augment.compare_workbooks(gt_file, path, instruction_type, answer_position, answer_sheet,
                                             compare_format='CF' in str(proc_file))
        return official.compare_workbooks(gt_file, path, instruction_type, answer_position)
    if not Path(proc_file).is_file():
        return compare(proc_file)
    try:
        prepared_output = (cache.prepare_copy(proc_file, output_copy) if output_copy is not None
                           else cache.prepare(proc_file))
    except Exception as exc:
        return False, f'Cannot recalculate generated workbook: {exc}'
    return compare(prepared_output)

