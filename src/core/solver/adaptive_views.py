"""Optional view suggestions from the original question and a single raw read."""
import re

from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.cell_range import CellRange


LATEX = 'convert_excel_to_latex'
IMAGE = 'convert_excel_to_image'

# Look for input appearance, e.g. "sum highlighted cells". Verbs such as
# "highlight", or a color name on its own, often describe an output edit.
_STYLE = r'red|blue|green|yellow|orange|purple|pink|gr[ae]y|bold|italic|underlined'
_INPUT_STYLE = re.compile(
    r'\b(?:highlighted|shaded|colou?red|indented|bolded)\b|'
    rf'\b(?:{_STYLE})'
    r'[- ]+(?:font\s+)?(?:cells?|rows?|columns?|entries|values?|numbers?|text|labels?|ranges?|headers?)\b|'
    r'\b(?:which|what|how many|find|count|sum|identify|select|extract|based on|according to)\b'
    r'(?:(?!\b(?:apply|set|make|format|highlight|then|and)\b)[^.?!\n]){0,60}'
    rf'\b(?:colou?rs?|font|background|fill colou?r|borders?|indentation|(?:is|are|in|with) (?:{_STYLE}))\b|'
    r'\b(?:visual(?:ly)? group(?:s|ing|ed)?|side[ -]by[ -]side tables|colou?r coding|by indentation)\b|'
    r'(?:高亮|加粗|斜体|下划线|缩进|底色|阴影|[红黄绿蓝橙紫灰]色)的?(?:单元格|行|列|区域|数值|数据|文字)|'
    r'(?:哪些|什么|根据|按照|按|统计|查找|筛选|识别).{0,20}(?:颜色|高亮|加粗|字体|底色|边框|缩进)|视觉分组',
    re.I)


def _structure_hint(rows, merges, left, top, question):
    """Inspect a few leading rows for label ambiguity without building a header tree."""
    for row, *values in rows[:5]:
        below_header = any(y2 == row - 1 and x1 < x2 for x1, _, x2, y2 in merges)
        if not below_header and (row != top or any(isinstance(v, (float, int)) for v in values)):
            continue
        labels = {}
        for col, value in enumerate(values, left):
            if value is None or str(value).startswith('='):
                continue
            label = ' '.join(str(value).casefold().split())
            if any(c.isalnum() for c in label):
                labels.setdefault(label, []).append(f'{get_column_letter(col)}{row}')
        repeated = [label for label, cells in labels.items() if len(cells) > 1]
        if repeated:
            label = max(repeated, key=lambda s: (s in question, len(s)))
            cells = ', '.join(labels[label][:4])
            return 2, 'repeated_labels', f'{cells} share a label. Check their parent headers.', row
    vertical = [y for _, y, _, end in merges if end > y]
    if vertical:
        return 2, 'row_span', 'A label spans several rows. Check which records belong to it.', min(vertical)
    # Repeated full-width titles and footnotes are weak evidence of a hierarchy.
    if len({(x1, x2) for x1, _, x2, _ in merges}) > 1:
        row = min(y for _, y, _, _ in merges)
        return 1, 'merged_headers', 'Merged ranges may group columns under different headers.', row
    return None


def _separate_blocks(rows):
    """A persistent gap between two populated column groups is a weak layout hint."""
    if len(rows) < 2:
        return False
    columns = zip(*(row[1:] for row in rows))
    # Require two adjacent populated columns on each side of a blank gap.
    pattern = ''.join('x' if any(v is not None for v in col) else ' ' for col in columns)
    return bool(re.search('xx +xx', pattern))


def _focus(bounds, row, height, merges=()):
    left, top, right, bottom = bounds
    start = first_row = max(top, row - 2)
    end = min(bottom, first_row + height - 1)
    # A read can intersect a merged cell with its anchor just outside the read.
    # Include nearby anchors in LaTeX, without expanding into a huge selection.
    for x1, y1, _, y2 in merges:
        if y1 <= end and y2 >= first_row:
            left = min(left, x1)
            start = min(start, y1)
    if (right - left + 1) * (end - start + 1) > 400:
        return None
    return CellRange(min_col=left, min_row=start, max_col=right, max_row=end)


class AdaptiveViews:
    """One instance per conversation, including separate original and swap runs."""

    def __init__(self, question):
        self.visual = bool(_INPUT_STYLE.search(question or ''))
        self.question = ' '.join((question or '').casefold().split())
        self.suggested = {}
        self.viewed = {}

    def recommend(self, observation, arguments, turn=0):
        area = observation.get('returned_range', arguments['range'])
        if not area:
            return []
        bounds = range_boundaries(area)
        left, top, _, _ = bounds
        rows = observation.get('rows') or []
        merges = [range_boundaries(m) for m in observation.get('merged_ranges') or []]
        # At most one recommendation per read. A direct style question takes
        # precedence over structure, then a strong header cue over a layout guess.
        structure = _structure_hint(rows, merges, left, top, self.question)
        if self.visual:
            tool, level, reason = IMAGE, 2, 'input_style'
            detail = 'Input appearance may determine which cells to use.'
            region = _focus(bounds, top, 12)
        elif (not structure or structure[0] == 1) and _separate_blocks(rows):
            tool, level, reason = IMAGE, 1, 'separate_blocks'
            detail = 'A gap between column groups may separate tables.'
            region = _focus(bounds, top, 12)
        elif structure:
            tool = LATEX
            level, reason, detail, row = structure
            region = _focus(bounds, row, 6, merges)
        else:
            return []

        source = (tool, arguments['path'], arguments['sheet_name'])
        if region is None or any(view.issuperset(region) for view in self.viewed.get(source, [])):
            return []
        key = (source, region.coord, reason)
        if key in self.suggested:
            return []
        hint = dict(tool=tool, level=level, reason=reason, detail=detail,
                    sheet_name=arguments['sheet_name'], range=region.coord)
        self.suggested[key] = (turn, hint)
        return [hint]

    def record_view(self, name, arguments, turn):
        """Attribute only successful calls in the same workbook and worksheet."""
        source = (name, arguments['path'], arguments['sheet_name'])
        try:
            area = CellRange(arguments['range'].rsplit('!', 1)[-1])
        except (TypeError, ValueError):
            return
        self.viewed.setdefault(source, []).append(area)
        for (target, region, _), (issued, hint) in self.suggested.items():
            # Calls from the same response cannot be reactions to this hint.
            if turn <= issued or target != source or 'matched_turn' in hint:
                continue
            if not area.isdisjoint(CellRange(region)):
                hint['matched_turn'] = turn

    @staticmethod
    def message(hint):
        advice = 'Recommended' if hint['level'] == 2 else 'Optional'
        return (f"{advice} if still unclear: {hint['tool']} on {hint['sheet_name']}!{hint['range']}. "
                f"{hint['detail']} Skip this view if existing evidence suffices.")
