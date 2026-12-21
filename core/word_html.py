"""Apply Word HTML formatting omitted by the generic HTML reader."""

import re
from collections import defaultdict, deque
from html.parser import HTMLParser
from io import BytesIO
from pathlib import Path

import aspose.words as aw
from aspose.pydrawing import Color

from core.utils.docs_util import hex_to_color


def _properties(css: str) -> dict[str, str]:
    properties = {}
    for entry in css.split(';'):
        key, separator, value = entry.partition(':')
        if not separator:
            continue
        name = key.strip().lower()
        value = value.strip()
        if name == 'margin':
            # Expand before merging rules so later declarations win across both forms.
            lengths = value.split()
            if not 1 <= len(lengths) <= 4:
                continue
            name = 'margin-left'
            value = lengths[1] if len(lengths) == 3 else lengths[-1]
        properties[name] = value if name == 'mso-level-text' else value.lower()
    return properties


_POINTS_PER_UNIT = {
    'pt': 1,
    'in': 72,
    'cm': 72 / 2.54,
    'mm': 72 / 25.4,
    'pc': 12,
    'px': 72 / 96,
}


def _points(value: str) -> float | None:
    if value == '0':
        return 0.0
    match = re.fullmatch(r'(-?(?:\d{1,5}(?:\.\d+)?|\.\d+))([a-z]+)', value)
    if match and match[2] in _POINTS_PER_UNIT:
        return float(match[1]) * _POINTS_PER_UNIT[match[2]]
    return None


def _visible_text(paragraph: aw.Paragraph) -> str:
    text = paragraph.get_text()
    # Text export includes field results without the hyperlink instructions.
    if aw.ControlChar.FIELD_START_CHAR in text:
        return paragraph.to_string(aw.SaveFormat.TEXT)
    return text


def _normalized(text: str) -> str:
    return ' '.join(text.split())


_PARAGRAPH_TAGS = {'p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6'}


class _WordHtml(HTMLParser):
    def __init__(self):
        super().__init__()
        self.css = []
        self.classes = []
        self.items = []
        self.in_style = False
        self.style = None
        self.label = []
        self.body = []
        self.label_depth = 0

    def handle_starttag(self, tag, attrs):
        attributes = dict(attrs)
        style = _properties(attributes.get('style') or '')
        if tag == 'style':
            self.in_style = True
        elif tag == 'div':
            self.classes.extend((attributes.get('class') or '').lower().split())
        elif tag in _PARAGRAPH_TAGS:
            self.paragraph_tag = tag
            self.paragraph_classes = (attributes.get('class') or '').split()
            self.style = style
            self.label, self.body = [], []
            self.label_depth = 0
        elif tag == 'br':
            self.handle_data('\v')
        elif tag == 'span' and (self.label_depth or style.get('mso-list') == 'ignore'):
            self.label_depth += 1

    def handle_data(self, data):
        if self.in_style:
            self.css.append(data)
        elif self.style is not None:
            (self.label if self.label_depth else self.body).append(data)

    def handle_endtag(self, tag):
        if tag == 'style':
            self.in_style = False
        elif tag == 'span' and self.label_depth:
            self.label_depth -= 1
        elif self.style is not None and tag == self.paragraph_tag:
            self.items.append(
                (tag, self.paragraph_classes, self.style, ''.join(self.label), ''.join(self.body))
            )
            self.style = None


_TAB_TYPES = {
    'list': None,
    'left': aw.TabAlignment.LEFT,
    'center': aw.TabAlignment.CENTER,
    'right': aw.TabAlignment.RIGHT,
    'decimal': aw.TabAlignment.DECIMAL,
    'bar': aw.TabAlignment.BAR,
}

_NUMBER_STYLES = {
    'bullet': aw.NumberStyle.BULLET,
    'decimal': aw.NumberStyle.ARABIC,
    'alpha-lower': aw.NumberStyle.LOWERCASE_LETTER,
    'alpha-upper': aw.NumberStyle.UPPERCASE_LETTER,
    'roman-lower': aw.NumberStyle.LOWERCASE_ROMAN,
    'roman-upper': aw.NumberStyle.UPPERCASE_ROMAN,
}


def _ordered_indices(expected, actual, indices):
    # An unmatched source paragraph
    # must not consume any of the remaining document paragraphs.
    positions = defaultdict(deque)
    for order, index in enumerate(indices):
        positions[actual[index]].append((order, index))
    previous = -1
    matches = []
    for text in expected:
        candidates = positions[text]
        while candidates and candidates[0][0] <= previous:
            candidates.popleft()
        if candidates:
            previous, index = candidates.popleft()
            matches.append(index)
        else:
            matches.append(None)
    return matches


def _number_format(pattern: str) -> str:
    if pattern.startswith(('"', "'")) and pattern.endswith(pattern[0]):
        pattern = pattern[1:-1]
    # Word HTML uses %1 through %9 where ListLevel uses characters 0 through 8.
    return re.sub(
        r'\\(.)|%([1-9])',
        lambda match: match[1] or chr(int(match[2]) - 1),
        pattern,
    )


def _apply_lists(doc, items, rules):
    # Include ordinary paragraphs in the alignment. A list paragraph is identifiable
    # only if the earliest and latest source-order matches agree on its node.
    paragraphs = [
        node.as_paragraph()
        for section in doc.sections
        for node in section.as_section().body.get_child_nodes(aw.NodeType.PARAGRAPH, True)
    ]
    visible = [_visible_text(p) for p in paragraphs]
    actual = [_normalized(text) for text in visible]
    expected = [_normalized(label + body) for _, label, body in items]
    indices = range(len(actual))
    earliest = _ordered_indices(expected, actual, indices)
    latest = _ordered_indices(reversed(expected), actual, reversed(indices))
    lists = {}
    initialized_levels = set()
    for (style, label, body), first, last in zip(items, earliest, reversed(latest), strict=True):
        if first is None or first != last:
            continue
        match = re.fullmatch(r'(l\d+)\s+level([1-9])\s+(lfo\d+)', style.get('mso-list', ''))
        if not match:
            continue
        name, depth, instance = match.groups()
        definition = rules.get(f'@list {name}:level{depth}')
        if not definition:
            continue
        numbering = _NUMBER_STYLES.get(definition.get('mso-level-number-format', 'decimal'))
        if numbering is None:
            continue
        paragraph = paragraphs[first]
        if paragraph.list_format.is_list_item:
            continue

        # Remove only the separate runs that Word marks as a browser-only label.
        runs = list(paragraph.runs)
        prefix = ''
        count = 0
        marker = _normalized(label)
        while count < len(runs) and len(_normalized(prefix)) < len(marker):
            prefix += runs[count].get_text()
            count += 1
        if _normalized(prefix) != marker:
            continue
        # Word separates the marker and its spacing. HTML collapses source indentation.
        if label[-1:].isspace():
            while count < len(runs) and runs[count].get_text().isspace():
                prefix += runs[count].get_text()
                count += 1
        if not paragraph.get_text().startswith(prefix):
            continue
        if _normalized(visible[first].removeprefix(prefix)) != _normalized(body):
            continue
        for run in runs[:count]:
            run.remove()

        key = (name, instance)
        if key not in lists:
            lists[key] = doc.lists.add(aw.lists.ListTemplate.NUMBER_DEFAULT)
        index = int(depth) - 1
        level = lists[key].list_levels[index]
        level.number_style = numbering
        if numbering == aw.NumberStyle.BULLET:
            # The displayed glyph also resolves Word's CSS escapes and HTML entities.
            level.number_format = marker or _number_format(definition.get('mso-level-text', '•'))
        elif pattern := definition.get('mso-level-text'):
            level.number_format = _number_format(pattern)
        if (key, index) not in initialized_levels:
            initialized_levels.add((key, index))
            start = definition.get('mso-level-start-at', '')
            # A copied fragment can start midway through a Word list.
            if (
                not start
                and numbering == aw.NumberStyle.ARABIC
                and not definition.get('mso-level-text')
                and (number := re.fullmatch(r'([0-9]{1,5})\.', marker))
            ):
                start = number[1]
            if re.fullmatch(r'[0-9]{1,5}', start) and int(start) <= 32767:
                level.start_at = int(start)
        level.alignment = {
            'right': aw.lists.ListLevelAlignment.RIGHT,
            'center': aw.lists.ListLevelAlignment.CENTER,
        }.get(definition.get('mso-level-number-position'), aw.lists.ListLevelAlignment.LEFT)
        left = _points(definition.get('margin-left', ''))
        indent = _points(definition.get('text-indent', ''))
        if left is not None:
            level.text_position = left
        if indent is not None:
            level.number_position = level.text_position + indent
        tab = definition.get('mso-level-tab-stop', '')
        if tab == 'none':
            level.tab_position = 0
        elif (position := _points(tab)) is not None:
            level.tab_position = position

        # Retain Aspose's resolved values for relative or unknown CSS lengths.
        fmt = paragraph.paragraph_format
        left = fmt.left_indent
        indent = fmt.first_line_indent
        paragraph.list_format.list = lists[key]
        paragraph.list_format.list_level_number = index
        margin = style.get('margin-left')
        hanging = style.get('mso-text-indent-alt', style.get('text-indent'))
        if margin is None:
            left = level.text_position
        elif (points := _points(margin)) is not None:
            left = points
        if hanging is None:
            indent = level.number_position - level.text_position
        elif (points := _points(hanging)) is not None:
            indent = points
        fmt.left_indent = left
        fmt.first_line_indent = indent
        # A 'list' stop belongs to the numbering definition, not the paragraph.
        alignment = aw.TabAlignment.LEFT
        for token in style.get('tab-stops', '').split():
            if (position := _points(token)) is None:
                alignment = _TAB_TYPES.get(token, alignment)
            elif alignment is None:
                level.tab_position = position
                alignment = aw.TabAlignment.LEFT
            else:
                fmt.tab_stops.add(position, alignment, aw.TabLeader.NONE)
                alignment = aw.TabAlignment.LEFT


def _style_rules(css: str):
    rules = {}
    paragraph_rules = []
    css = re.sub(r'/\*.*?\*/|<!--|-->', '', css, flags=re.DOTALL)
    for selectors, content in re.findall(r'([^{}]+)\{([^{}]*)\}', css):
        properties = _properties(content)
        for selector in selectors.split(','):
            selector = ' '.join(selector.split())
            match = re.fullmatch(r'([pP]|[hH][1-6])?\.([\w-]+)', selector)
            if match:
                paragraph_rules.append(((match[1] or '').lower(), match[2], properties))
            else:
                rules.setdefault(selector.lower(), {}).update(properties)
    # Apply .class before tag.class, retaining source order within each specificity.
    paragraph_rules.sort(key=lambda rule: bool(rule[0]))
    return rules, paragraph_rules


_BORDER_STYLES = {
    'solid': aw.LineStyle.SINGLE,
    'double': aw.LineStyle.DOUBLE,
    'dotted': aw.LineStyle.DOT,
    'dashed': aw.LineStyle.DASH_LARGE_GAP,
    'inset': aw.LineStyle.INSET,
    'outset': aw.LineStyle.OUTSET,
}


def _apply_border(side: aw.Border, border: str) -> None:
    if border == 'none':
        side.line_style = aw.LineStyle.NONE
        return
    tokens = border.split()
    if len(tokens) != 3:
        return
    style, color_name, length = tokens
    line_style = _BORDER_STYLES.get(style)
    width = _points(length)
    if line_style is None or width is None or not 0 < width <= 12:
        return
    color = None
    if color_name.startswith('#'):
        color = hex_to_color(color_name)
    elif color_name != 'windowtext':
        named = Color.from_name(color_name)
        if named.is_known_color:
            color = named

    side.line_style = line_style
    side.line_width = width
    if color is not None:
        side.color = color


def _apply_page_border(setup: aw.PageSetup, rule: dict[str, str]) -> None:
    default = rule.get('mso-border-alt', rule.get('border', ''))
    borders = setup.borders
    for name, side in (
        ('top', borders.top),
        ('bottom', borders.bottom),
        ('left', borders.left),
        ('right', borders.right),
    ):
        value = rule.get(f'mso-border-{name}-alt', rule.get(f'border-{name}', default))
        if value:
            _apply_border(side, value)

    offset = rule.get('mso-page-border-offset-from')
    if offset == 'page':
        setup.border_distance_from = aw.PageBorderDistanceFrom.PAGE_EDGE
    elif offset == 'text':
        setup.border_distance_from = aw.PageBorderDistanceFrom.TEXT


def apply_word_html_formatting(doc: aw.Document, source: Path) -> None:
    html = source.read_bytes()
    if b'urn:schemas-microsoft-com:office:word' not in html[:4096].replace(b'\x00', b''):
        return
    encoding = aw.FileFormatUtil.detect_file_format(BytesIO(html)).encoding or 'utf-8'
    text = html.decode(encoding, errors='replace')
    if 'urn:schemas-microsoft-com:office:word' not in text[:4096]:
        return
    parser = _WordHtml()
    parser.feed(text.replace('\r\n', '\n').replace('\r', '\n'))
    parser.close()
    css = '\n'.join(parser.css)
    rules, paragraph_rules = _style_rules(css)
    pages = [
        rules[f'div.{name}']['page']
        for name in parser.classes
        if 'page' in rules.get(f'div.{name}', {})
    ]
    if len(pages) == doc.sections.count:
        for index, page in enumerate(pages):
            _apply_page_border(doc.sections[index].page_setup, rules.get(f'@page {page}', {}))

    items = []
    for tag, classes, inline, label, body in parser.items:
        style = {}
        for element, name, properties in paragraph_rules:
            if (not element or element == tag) and name in classes:
                style.update(properties)
        style.update(inline)
        items.append((style, label, body))
    if any('mso-list' in style for style, _, _ in items):
        _apply_lists(doc, items, rules)
