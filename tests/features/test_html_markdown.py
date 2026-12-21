import asyncio
from pathlib import Path

import aspose.words as aw
import pytest
from fastmcp import Client, FastMCP

import mcp_server as srv
from core import io
from core.store import DocumentStore
from core.utils import docs_util


def test_insert_html_variants():
    r = srv.tool_create_document('p0-html.docx')
    did = r['docId']
    srv.tool_insert_html_end(did, '<p>Html End</p>')
    srv.tool_insert_html_start(did, '<p>Html Start</p>')
    srv.tool_insert_html_at_paragraph(did, '<p>Html P0</p>', paragraph_index=0)
    paras = srv.tool_read_paragraphs(did)['paragraphs']
    joined = '\n'.join(paras)
    for needle in ('Html End', 'Html Start', 'Html P0'):
        assert needle in joined


def test_insert_markdown_variants():
    r = srv.tool_create_document('p0-md.docx')
    did = r['docId']
    srv.tool_insert_markdown_end(did, '# MD End\n\nText E')
    srv.tool_insert_markdown_start(did, '# MD Start\n\nText S')
    srv.tool_insert_markdown_at_paragraph(did, '# MD P0\n\nText P', paragraph_index=0)
    paras = srv.tool_read_paragraphs(did)['paragraphs']
    joined = '\n'.join(paras)
    for token in ('MD End', 'MD Start', 'MD P0'):
        assert token in joined


def _word_formatting(doc):
    assert doc.sections.count == 1
    section = doc.sections[0]
    borders = section.page_setup.borders
    sides = (borders.top, borders.bottom, borders.left, borders.right)
    formatting: dict[str, object] = {
        'border_distance_from': section.page_setup.border_distance_from,
        'borders': [(side.line_style, side.line_width) for side in sides],
    }
    for label in ('A1', 'C2'):
        # Word's fallback labels may appear as literal text if list import fails.
        (paragraph,) = (
            node.as_paragraph()
            for node in section.body.paragraphs
            if node.get_text().strip().endswith(label)
        )
        fmt = paragraph.paragraph_format
        listing = paragraph.list_format
        positions = None
        if listing.is_list_item:
            level = listing.list_level
            positions = (
                listing.list_level_number,
                level.number_position,
                level.text_position,
                level.tab_position,
            )
        formatting[label] = {
            'indents': (fmt.left_indent, fmt.first_line_indent),
            'tabs': [tab.position for tab in fmt.tab_stops],
            'level': positions,
        }
    return formatting


_WORD_HTML = Path(__file__).parents[1] / 'fixtures' / 'word-list.htm'


def _import_word_html(tmp_path, monkeypatch, content):
    monkeypatch.setattr(docs_util, '_DATA_DIR', tmp_path)
    monkeypatch.setattr(srv, 'document_store', DocumentStore())
    monkeypatch.setattr(srv, 'mcp', FastMCP('Word HTML import'))
    srv.register_tools()
    source = tmp_path / 'word-list.htm'
    source.write_bytes(content)

    async def run():
        async with Client(srv.mcp) as client:
            result = await client.call_tool('import_document', {'filename': source.name})
            return result.data

    result = asyncio.run(run())
    assert result['name'] == source.name
    managed = aw.Document(str(tmp_path / f'{result["docId"]}.docx'))
    assert managed.original_load_format == aw.LoadFormat.DOCX
    direct = aw.Document(str(source))
    assert direct.original_load_format == aw.LoadFormat.HTML
    return managed


@pytest.mark.parametrize('newline', [b'\n', b'\r\n'])
def test_import_word_html(tmp_path, monkeypatch, newline):
    content = _WORD_HTML.read_text().encode().replace(b'\n', newline)
    managed = _import_word_html(tmp_path, monkeypatch, content)
    actual = _word_formatting(managed)
    assert managed.lists.count == 1
    reference = Path(__file__).parents[1] / 'fixtures' / 'word-list-reference.xml'
    assert actual == _word_formatting(aw.Document(str(reference)))

    # Reduced from CKEditor 5's Word 2016 input.word2016.html and nested.docx:
    # packages/ckeditor5-paste-from-office/tests/_data/list/nested at 06e27bb4a7.
    # Word numbering.xml nsid 58847A0D has left 720/1440 and hanging 360 twips.
    # Office HTML and XML Reference (ofconbullets, ofconwhitespace, ofconbordersshading
    # and ofconstyletable at https://stigmortenmyre.no/mso/html/concepts/) distinguishes
    # the @list stop from paragraph tabs. The unmodified DOCX has no list stops.
    # The added Word page borders are 12 eighths of a point. In Word twips, the
    # paragraph override is left 960 / hanging 240, the custom stops are 2400,
    # 3360 and 3840, and level 2 has a numbering stop at 1680.
    managed.update_list_labels()
    assert [
        (p.as_paragraph().list_label.label_string, p.get_text().strip())
        for p in managed.first_section.body.paragraphs
        if p.as_paragraph().list_format.is_list_item
    ] == [('1.', 'A1'), ('a.', 'C2')]
    assert actual == {
        'border_distance_from': aw.PageBorderDistanceFrom.PAGE_EDGE,
        'borders': [(aw.LineStyle.SINGLE, 1.5)] * 4,
        'A1': {'indents': (48, -12), 'tabs': [120, 168], 'level': (0, 18, 36, 0)},
        'C2': {'indents': (72, -18), 'tabs': [192], 'level': (1, 54, 72, 84)},
    }


@pytest.mark.parametrize(
    ('border', 'line_style', 'rgb'),
    [
        ('solid #FF0000', aw.LineStyle.SINGLE, (255, 0, 0)),
        ('double windowtext', aw.LineStyle.DOUBLE, None),
        ('dotted blue', aw.LineStyle.DOT, (0, 0, 255)),
    ],
)
def test_import_word_html_page_border(tmp_path, monkeypatch, border, line_style, rgb):
    html = _WORD_HTML.read_text().replace('solid windowtext', border)
    managed = _import_word_html(tmp_path, monkeypatch, html.encode())
    setup = managed.first_section.page_setup
    assert setup.border_distance_from == aw.PageBorderDistanceFrom.PAGE_EDGE
    borders = setup.borders
    for side in (borders.top, borders.bottom, borders.left, borders.right):
        assert (side.line_style, side.line_width) == (line_style, 1.5)
        if rgb is not None:
            assert (side.color.r, side.color.g, side.color.b) == rgb


def test_import_word_html_top_border(tmp_path, monkeypatch):
    html = (
        _WORD_HTML.read_text()
        .replace('border:', 'border-top:')
        .replace('mso-border-alt:', 'mso-border-top-alt:')
    )
    managed = _import_word_html(tmp_path, monkeypatch, html.encode())
    setup = managed.first_section.page_setup
    assert setup.border_distance_from == aw.PageBorderDistanceFrom.PAGE_EDGE
    borders = setup.borders
    assert (borders.top.line_style, borders.top.line_width) == (aw.LineStyle.SINGLE, 1.5)
    for side in (borders.bottom, borders.left, borders.right):
        assert (side.line_style, side.line_width) == (aw.LineStyle.NONE, 0)


def test_import_word_html_border_overrides(tmp_path, monkeypatch):
    html = _WORD_HTML.read_text().replace(
        'mso-page-border-offset-from:page',
        'border-left:none;mso-border-right-alt:double windowtext 3pt;'
        'mso-page-border-offset-from:page',
    )
    managed = _import_word_html(tmp_path, monkeypatch, html.encode())
    borders = managed.first_section.page_setup.borders
    assert borders.left.line_style == aw.LineStyle.NONE
    assert (borders.right.line_style, borders.right.line_width) == (aw.LineStyle.DOUBLE, 3)
    for side in (borders.top, borders.bottom):
        assert (side.line_style, side.line_width) == (aw.LineStyle.SINGLE, 1.5)


@pytest.mark.parametrize(
    ('class_margin', 'inline_margin'),
    [
        ('margin-left:36pt;', 'margin:0cm 0cm 0cm 48.0pt;'),
        ('margin:0cm 0cm 0cm 48.0pt;', ''),
        ('margin:0 24pt;', 'margin-left:48pt;'),
        ('margin-left:36pt;', 'margin-left:24pt;margin:0 48pt 0;'),
        ('margin-left:36pt;', 'margin:24pt;margin-left:48pt;'),
    ],
)
def test_import_word_html_margin(tmp_path, monkeypatch, class_margin, inline_margin):
    html = _WORD_HTML.read_text().replace('margin-left:48.0pt;', inline_margin)
    html = html.replace('{margin-left:36.0pt;}', '{' + class_margin + '}')
    managed = _import_word_html(tmp_path, monkeypatch, html.encode())
    assert _word_formatting(managed)['A1'] == {
        'indents': (48, -12),
        'tabs': [120, 168],
        'level': (0, 18, 36, 0),
    }


@pytest.mark.parametrize('class_list', [False, True], ids=['inline-list', 'class-list'])
def test_import_word_html_paragraph_class(tmp_path, monkeypatch, class_list):
    formatting = 'margin-left:48.0pt;text-indent:-12.0pt;tab-stops:120.0pt 168.0pt;'
    membership = 'mso-list:l0 level1 lfo1'
    inline = '' if class_list else f" style='{membership}'"
    html = _WORD_HTML.read_text().replace(f" style='{formatting}{membership}'", inline)
    # The grouped rule applies to both paragraphs. C2's inline values take precedence.
    rule = formatting + (membership if class_list else '')
    html = html.replace('{margin-left:36.0pt;}', '{' + rule + '}')
    managed = _import_word_html(tmp_path, monkeypatch, html.encode())
    reference = aw.Document(str(_WORD_HTML.with_name('word-list-reference.xml')))
    assert _word_formatting(managed) == _word_formatting(reference)
    managed.update_list_labels()
    assert [
        (p.as_paragraph().list_label.label_string, p.get_text().strip())
        for p in managed.first_section.body.paragraphs
        if p.as_paragraph().list_format.is_list_item
    ] == [('1.', 'A1'), ('a.', 'C2')]


@pytest.mark.parametrize('bullet', [False, True], ids=['indented-labels', 'bullet'])
def test_import_word_html_fallback_labels(tmp_path, monkeypatch, bullet):
    html = _WORD_HTML.read_text()
    if bullet:
        html = html.replace(
            'mso-level-tab-stop:none',
            'mso-level-number-format:bullet;mso-level-text:•;mso-level-tab-stop:none',
        ).replace('>1.<', '>•<')
    else:
        html = html.replace('\n</span>', '\n    </span>')
    managed = _import_word_html(tmp_path, monkeypatch, html.encode())
    reference = aw.Document(str(_WORD_HTML.with_name('word-list-reference.xml')))
    assert _word_formatting(managed) == _word_formatting(reference)
    managed.update_list_labels()
    first, second = [
        p.as_paragraph()
        for p in managed.first_section.body.paragraphs
        if p.as_paragraph().list_format.is_list_item
    ]
    if bullet:
        assert first.list_format.list_level.number_style == aw.NumberStyle.BULLET
    assert (first.list_label.label_string, first.get_text().strip()) == (
        '•' if bullet else '1.',
        'A1',
    )
    assert (second.list_label.label_string, second.get_text().strip()) == ('a.', 'C2')


def test_import_html_without_word_metadata(tmp_path, monkeypatch):
    monkeypatch.setattr(docs_util, '_DATA_DIR', tmp_path)
    source = tmp_path / 'ordinary.html'
    fixture = Path(__file__).parents[1] / 'fixtures' / 'word-list.htm'
    source.write_text(fixture.read_text().replace('urn:schemas-microsoft-com:office:word', ''))
    direct = aw.Document(str(source))
    doc_id, _ = io.import_from_file(source.name)
    managed = aw.Document(str(tmp_path / f'{doc_id}.docx'))
    assert _word_formatting(managed) == _word_formatting(direct)


def test_word_html_inherited_indent_and_word_override(tmp_path, monkeypatch):
    monkeypatch.setattr(docs_util, '_DATA_DIR', tmp_path)
    source = tmp_path / 'inherited.htm'
    fixture = Path(__file__).parents[1] / 'fixtures' / 'word-list.htm'
    # Original A1 inherits level 1. Word exports right-aligned Roman F3 with
    # a browser indent of -108pt and a Word indent of -9pt (numbering.xml).
    html = fixture.read_text().replace('margin-left:48.0pt;text-indent:-12.0pt;', '')
    html = html.replace('level2', 'level3').replace('alpha-lower', 'roman-lower')
    html = html.replace('margin-left:72.0pt;', 'margin-left:108.0pt;')
    html = html.replace(
        'text-indent:-18.0pt;mso-list:', 'text-indent:-108pt;mso-text-indent-alt:-9pt;mso-list:'
    )
    html = html.replace('list 84.0pt 192.0pt', 'list 84pt right 192pt')
    html = html.replace(
        '84.0pt;\nmso-level-number-position:left;\ntext-indent:-18.0pt;',
        '84pt;\nmso-level-number-position:right;\ntext-indent:-9pt;',
    )
    source.write_text(html.replace('>a.<', '>i.<'))
    doc_id, _ = io.import_from_file(source.name)
    managed = aw.Document(str(tmp_path / f'{doc_id}.docx'))
    items = [
        node.as_paragraph()
        for node in managed.first_section.body.paragraphs
        if node.as_paragraph().list_format.is_list_item
    ]
    first, third = items
    assert first.paragraph_format.left_indent == 36
    assert first.paragraph_format.first_line_indent == -18
    assert third.paragraph_format.left_indent == 108
    assert third.paragraph_format.first_line_indent == -9
    level = third.list_format.list_level
    assert level.alignment == aw.lists.ListLevelAlignment.RIGHT
    assert (level.number_position, level.text_position, level.tab_position) == (99, 108, 84)
    assert third.paragraph_format.tab_stops[0].alignment == aw.TabAlignment.RIGHT


def test_import_word_html_duplicate_text(tmp_path, monkeypatch):
    html = _WORD_HTML.read_text().replace(
        '<p class=MsoListParagraphCxSpFirst',
        '<p><span>1.</span>&nbsp;&nbsp;&nbsp;&nbsp; A1</p><p class=MsoListParagraphCxSpFirst',
    )
    managed = _import_word_html(tmp_path, monkeypatch, html.encode())
    ordinary, item = [
        p.as_paragraph()
        for p in managed.first_section.body.paragraphs
        if p.get_text().strip().endswith('A1')
    ]
    assert ' '.join(ordinary.get_text().split()) == '1. A1'
    assert not ordinary.list_format.is_list_item
    assert ordinary.paragraph_format.tab_stops.count == 0
    assert item.get_text().strip() == 'A1'
    assert item.list_format.is_list_item
    assert [tab.position for tab in item.paragraph_format.tab_stops] == [120, 168]


@pytest.mark.parametrize('encoding', ['windows-1252', 'utf-16', 'utf-8-sig'])
def test_import_word_html_encoding(tmp_path, monkeypatch, encoding):
    html = _WORD_HTML.read_text().replace('A1', 'Café')
    if encoding == 'windows-1252':
        html = html.replace('charset=utf-8', 'charset=windows-1252')
    managed = _import_word_html(tmp_path, monkeypatch, html.encode(encoding))
    (item,) = (
        p.as_paragraph()
        for p in managed.first_section.body.paragraphs
        if p.get_text().strip() == 'Café'
    )
    assert item.list_format.is_list_item
    fmt = item.paragraph_format
    assert (fmt.left_indent, fmt.first_line_indent) == (48, -12)
    assert [tab.position for tab in fmt.tab_stops] == [120, 168]


@pytest.mark.parametrize(
    ('start', 'expected'), [(' 5 ', 5), ('0', 0), ('', 1), ('invalid', 1), ('32768', 1)]
)
def test_import_word_html_list_start(tmp_path, monkeypatch, start, expected):
    html = _WORD_HTML.read_text().replace(
        'mso-level-tab-stop:none', f'MSO-LEVEL-START-AT:{start};mso-level-tab-stop:none'
    )
    managed = _import_word_html(
        tmp_path, monkeypatch, html.replace('>1.<', f'>{expected}.<').encode()
    )
    managed.update_list_labels()
    first, second = [
        p.as_paragraph()
        for p in managed.first_section.body.paragraphs
        if p.as_paragraph().list_format.is_list_item
    ]
    assert first.list_format.list_level.start_at == expected
    assert (first.list_label.label_string, first.get_text().strip()) == (f'{expected}.', 'A1')
    assert second.list_label.label_string == 'a.'


@pytest.mark.parametrize(
    'intro',
    ['Introduction<br>Details', 'Introduction<a href="#details">Details</a>'],
)
def test_import_word_html_after_intro(tmp_path, monkeypatch, intro):
    html = _WORD_HTML.read_text().replace(
        '<div class=WordSection1>', f'<div class=WordSection1><p>{intro}</p>'
    )
    managed = _import_word_html(tmp_path, monkeypatch, html.encode())
    reference = aw.Document(str(_WORD_HTML.with_name('word-list-reference.xml')))
    assert _word_formatting(managed) == _word_formatting(reference)
    assert managed.lists.count == 1


def test_import_word_html_number_format(tmp_path, monkeypatch):
    html = (
        _WORD_HTML.read_text()
        .replace(
            'mso-level-tab-stop:none',
            r'MSO-LEVEL-TEXT:"%1\)";mso-level-start-at:5;mso-level-tab-stop:none',
        )
        .replace(
            'mso-level-number-format:alpha-lower',
            r'mso-level-text:"Part %1\.%2\)";mso-level-number-format:alpha-lower',
        )
    )
    html = html.replace('>1.<', '>5)<').replace('>a.<', '>Part 5.a)<')
    managed = _import_word_html(tmp_path, monkeypatch, html.encode())
    managed.update_list_labels()
    assert [
        (p.as_paragraph().list_label.label_string, p.get_text().strip())
        for p in managed.first_section.body.paragraphs
        if p.as_paragraph().list_format.is_list_item
    ] == [('5)', 'A1'), ('Part 5.a)', 'C2')]


@pytest.mark.parametrize(
    ('margin', 'tab', 'expected_left'),
    [('1in', '2in', 72), ('2.54cm', '50.8mm', 72), ('6pc', '192px', 72), ('5em', '2in', 60)],
)
def test_import_word_html_lengths(tmp_path, monkeypatch, margin, tab, expected_left):
    html = _WORD_HTML.read_text().replace('48.0pt', margin).replace('168.0pt', tab)
    managed = _import_word_html(tmp_path, monkeypatch, html.encode())
    assert _word_formatting(managed)['A1'] == {
        'indents': (expected_left, -12),
        'tabs': [120, 144],
        'level': (0, 18, 36, 0),
    }


def test_import_word_html_list_hyperlink(tmp_path, monkeypatch):
    html = _WORD_HTML.read_text().replace('A1', '<a href="#details">A1</a>')
    managed = _import_word_html(tmp_path, monkeypatch, html.encode())
    managed.update_list_labels()
    (item,) = (
        p.as_paragraph()
        for p in managed.first_section.body.paragraphs
        if p.to_string(aw.SaveFormat.TEXT).strip().endswith('A1')
    )
    assert item.list_format.is_list_item
    assert item.list_format.list_level_number == 0
    assert item.list_label.label_string == '1.'
    assert item.to_string(aw.SaveFormat.TEXT).strip() == '1. A1'
    (field,) = item.range.fields
    link = field.as_field_hyperlink()
    assert (link.sub_address, link.result) == ('details', 'A1')
    fmt = item.paragraph_format
    assert (fmt.left_indent, fmt.first_line_indent) == (48, -12)
    assert [tab.position for tab in fmt.tab_stops] == [120, 168]


def test_import_word_html_continued_numbering(tmp_path, monkeypatch):
    html = _WORD_HTML.read_text()
    start = html.index('<p class=MsoListParagraphCxSpFirst')
    end = html.index('</p>', start) + len('</p>')
    first = html[start:end].replace('>1.<span', '>12.<span')
    second = first.replace('>12.<span', '>13.<span').replace('A1', 'A2')
    managed = _import_word_html(
        tmp_path, monkeypatch, (html[:start] + first + second + html[end:]).encode()
    )
    managed.update_list_labels()
    assert [
        (p.as_paragraph().list_label.label_string, p.get_text().strip())
        for p in managed.first_section.body.paragraphs
        if p.as_paragraph().list_format.is_list_item
    ] == [('12.', 'A1'), ('13.', 'A2'), ('a.', 'C2')]


@pytest.mark.parametrize('tag', ['p', 'h1', 'h6'])
def test_import_word_html_list_continuity(tmp_path, monkeypatch, tag):
    html = _WORD_HTML.read_text()
    start = html.index('<p class=MsoListParagraphCxSpFirst')
    end = html.index('</p>', start) + len('</p>')
    item = html[start:end]
    following = item.replace('>1.<span', '>2.<span')
    if tag == 'p':
        first = item.replace('A1<o:p>', '<o:p>&nbsp;')
        expected_text = ''
    else:
        first = item.replace('<p ', f'<{tag} ').replace('</p>', f'</{tag}>')
        expected_text = 'Heading'
        first = first.replace('A1', expected_text)
    content = html[:start] + first + '\n' + following + html[end:]
    managed = _import_word_html(tmp_path, monkeypatch, content.encode())
    managed.update_list_labels()
    items = [
        p.as_paragraph()
        for p in managed.first_section.body.paragraphs
        if p.as_paragraph().list_format.is_list_item
    ]
    assert [(p.list_label.label_string, p.get_text().strip()) for p in items] == [
        ('1.', expected_text),
        ('2.', 'A1'),
        ('a.', 'C2'),
    ]
    for paragraph in items[:2]:
        assert paragraph.list_format.list_level_number == 0
        fmt = paragraph.paragraph_format
        assert (fmt.left_indent, fmt.first_line_indent) == (48, -12)
        assert [tab.position for tab in fmt.tab_stops] == [120, 168]
    if tag != 'p':
        assert items[0].paragraph_format.style_name == f'Heading {tag[1]}'
