"""Storage-compatible static fill comparison and in-memory merge normalization."""
import colorsys
import io
import re
import zipfile
import hashlib
from functools import lru_cache
from pathlib import Path
from xml.etree import ElementTree as ET

import openpyxl
from openpyxl.styles.colors import COLOR_INDEX
from openpyxl.utils import get_column_letter, column_index_from_string

STYLE_SPEC = 'augment_fill_merge_20261213'
THEME_ORDER = ('lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3',
               'accent4', 'accent5', 'accent6', 'hlink', 'folHlink')


@lru_cache(maxsize=1)
def comparison_environment():
    here = Path(__file__).resolve().parent
    return dict(comparison_revision=STYLE_SPEC, openpyxl=openpyxl.__version__,
                implementation_sha256={name: hashlib.sha256((here / name).read_bytes()).hexdigest()
                    for name in ('spreadsheet_style_compat.py', 'spreadsheet_augment.py', 'spreadsheet_regions.py')})


def _rgb(value):
    value = str(value).upper()
    if len(value) not in (6, 8) or not re.fullmatch('[0-9A-F]+', value):
        raise ValueError(f'Invalid cell RGB color: {value}')
    # Cell styles do not use the ARGB alpha channel as visual transparency.
    return value[-6:]


def _theme_colors(workbook):
    cache = getattr(workbook, '_augment_theme_colors', None)
    if cache is not None:
        return cache
    cache = {}
    if workbook.loaded_theme:
        ns = {'a': 'http://schemas.openxmlformats.org/drawingml/2006/main'}
        scheme = ET.fromstring(workbook.loaded_theme).find('a:themeElements/a:clrScheme', ns)
        if scheme is not None:
            for child in scheme:
                name = child.tag.rsplit('}', 1)[-1]
                if name in THEME_ORDER and len(child):
                    node = child[0]
                    cache[THEME_ORDER.index(name)] = node.get('lastClr') or node.get('val')
    workbook._augment_theme_colors = cache
    return cache


def resolve_color(color, workbook=None):
    """Resolve RGB/indexed/theme+tint; keep system colors as explicit tokens."""
    if color is None:
        return None
    kind, tint = color.type, float(color.tint or 0)
    if kind == 'rgb':
        rgb = _rgb(color.rgb)
    elif kind == 'indexed':
        index = color.indexed
        if index in (64, 65):
            return ('system_foreground' if index == 64 else 'system_background', tint)
        palette = getattr(workbook, '_colors', None) or COLOR_INDEX
        if index < 0 or index >= len(palette):
            raise ValueError(f'Invalid indexed color: {index}')
        rgb = _rgb(palette[index])
    elif kind == 'theme':
        palette = _theme_colors(workbook) if workbook is not None else {}
        if color.theme not in palette:
            raise ValueError(f'Cannot resolve theme color: {color.theme}')
        rgb = _rgb(palette[color.theme])
    elif kind == 'auto':
        return ('automatic', bool(color.auto), tint)
    else:
        raise ValueError(f'Unsupported color type: {kind}')
    if tint:
        # Excel tint uses HLS luminance on a 0..240 scale. Round luminance
        # before/after tint to avoid inconsequential Office tint serialization.
        h, luminance, saturation = colorsys.rgb_to_hls(*(int(rgb[i:i+2], 16) / 255 for i in (0, 2, 4)))
        luminance = round(luminance * 240)
        luminance = luminance * (1 + tint) if tint < 0 else luminance * (1 - tint) + 240 * tint
        rgb = ''.join(f'{round(c * 255):02X}' for c in colorsys.hls_to_rgb(
            h, min(240, max(0, round(luminance))) / 240, saturation))
    return rgb


def fill_signature(fill, workbook=None):
    pattern = getattr(fill, 'patternType', None)
    if fill.tagname != 'patternFill':
        raise ValueError('Gradient fills are outside the static pattern-fill scoring contract')
    if pattern in (None, 'none'):
        return ('none',)
    if pattern == 'solid':
        return ('solid', resolve_color(fill.fgColor, workbook))
    return (pattern, resolve_color(fill.fgColor, workbook), resolve_color(fill.bgColor, workbook))


def compare_fill_color(left, right, workbook_left=None, workbook_right=None):
    return fill_signature(left, workbook_left) == fill_signature(right, workbook_right)


def _bounded_merge(reference):
    rows = re.fullmatch(r'\$?(\d+):\$?(\d+)', reference)
    if rows:
        first, last = map(int, rows.groups())
        if not 1 <= first <= last <= 1048576:
            raise ValueError(f'Invalid merged row range: {reference}')
        return f'A{first}:XFD{last}'
    columns = re.fullmatch(r'\$?([A-Za-z]+):\$?([A-Za-z]+)', reference)
    if columns:
        first, last = (column_index_from_string(c.upper()) for c in columns.groups())
        if not 1 <= first <= last <= 16384:
            raise ValueError(f'Invalid merged column range: {reference}')
        return f'{get_column_letter(first)}1:{get_column_letter(last)}1048576'
    return reference


def load_augment_workbook(path, data_only=True):
    """Normalize only full-row/column merge references in an in-memory ZIP.

    Merge bindings are irrelevant to target-cell value/style comparisons and can
    allocate billions of blank placeholders. Skip binding for these ranges while
    keeping actual cell records and worksheet dimensions unchanged.
    """
    changes = {}
    merge_ref = re.compile(rb'(<(?:[\w]+:)?mergeCell\b[^>]*\bref=")([^"]+)(")')
    with zipfile.ZipFile(path) as source:
        for name in source.namelist():
            if name.startswith('xl/worksheets/') and name.endswith('.xml'):
                raw = source.read(name)
                converted = []

                def normalize(match):
                    original = match[2].decode()
                    bounded = _bounded_merge(original)
                    if bounded != original:
                        converted.append(bounded)
                    return match[1] + bounded.encode() + match[3]

                patched = merge_ref.sub(normalize, raw)
                if converted:
                    # Preserve all real cells/styles. Avoid creating MergedCell
                    # placeholders across entire rows/columns during loading.
                    def skip_full_span(match):
                        reference = re.search(rb'\bref="([^"]+)"', match[0])
                        return b'' if reference and reference[1].decode() in converted else match[0]
                    patched = re.sub(rb'<(?:[\w]+:)?mergeCell\b[^>]*/>', skip_full_span, patched)
                    changes[name] = patched
        if not changes:
            return openpyxl.load_workbook(path, data_only=data_only)
        buffer = io.BytesIO()
        with zipfile.ZipFile(buffer, 'w', compression=zipfile.ZIP_STORED) as target:
            for item in source.infolist():
                target.writestr(item, changes.get(item.filename, source.read(item.filename)))
    buffer.seek(0)
    return openpyxl.load_workbook(buffer, data_only=data_only)
