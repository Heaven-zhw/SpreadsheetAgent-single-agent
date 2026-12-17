"""Bounded hints for a region already read by read_excel_region."""
from collections import defaultdict
import re


def _color(color):
    if color is not None:
        return f'{color.type}:{color.value}' + (f'@{color.tint:g}' if color.tint else '')


def region_probe(sheet, bounds, merge_anchors):
    left, top, right, bottom = bounds
    labels, styles = defaultdict(list), defaultdict(list)
    totals = []
    for row in sheet.iter_rows(min_row=top, max_row=bottom, min_col=left, max_col=right):
        for cell in row:
            if cell.value is None and not cell.has_style:
                continue
            font, fill = cell.font, cell.fill
            fill_color = _color(fill.fgColor) if getattr(fill, 'patternType', None) else None
            signature = ((font.name or '')[:40], font.sz, font.bold, font.italic, font.underline, _color(font.color),
                         fill_color, cell.alignment.indent)
            styles[signature].append(cell.coordinate)
            if isinstance(cell.value, str) and cell.data_type != 'f':
                text = cell.value.strip()
                if text:
                    labels[text].append(cell.coordinate)
                if re.search(r'小计|合计|总计|\b(?:sub\s*total|grand\s+total|totals?)\b', text, re.I):
                    totals.append([cell.coordinate, text[:40]])
    for anchor in merge_anchors:
        value = anchor['anchor_value']
        if not anchor['anchor_in_returned_range'] and isinstance(value, str) and value.strip():
            labels[value.strip()].append(anchor['anchor_coordinate'])

    hints = {}
    repeats = [[text[:40], coords[:6]] for text, coords in labels.items() if len(coords) > 1]
    if repeats:
        hints['repeated_labels'] = repeats[:6]
    if totals:
        hints['possible_totals'] = totals[:8]
    if len(styles) > 1:
        keys = ('font', 'size', 'bold', 'italic', 'underline', 'font_color', 'fill', 'indent')
        varying = [i for i in range(len(keys)) if len({s[i] for s in styles}) > 1]
        hints['style_groups'] = [
            dict(count=len(coords), examples=coords[:3], **{keys[i]: values[i] for i in varying})
            for values, coords in sorted(styles.items(), key=lambda item: -len(item[1]))[:4]]
    return hints
