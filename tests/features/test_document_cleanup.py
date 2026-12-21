import asyncio
from datetime import datetime

import aspose.words as aw
import pytest
from fastmcp import Client, FastMCP
from fastmcp.exceptions import ToolError

import mcp_server as srv
from core import io
from core.utils.docs_util import docx_path

FLAGS = (
    'symbolic_fonts',
    'unused_styles',
    'unused_lists',
    'duplicate_style',
    'unused_builtin_styles',
)
SYMBOLS = '\uf061\uf062'


@pytest.fixture
def stored_document():
    doc_id, _ = io.create_document()
    path = docx_path(doc_id)
    doc = aw.Document()
    builder = aw.DocumentBuilder(doc)
    builder.write('Ordinary text ')
    builder.font.name = 'Symbol'
    builder.write(SYMBOLS)
    doc.built_in_document_properties.title = 'Sample'
    doc.styles.add(aw.StyleType.PARAGRAPH, 'Unused')
    doc.lists.add(aw.lists.ListTemplate.NUMBER_DEFAULT)
    doc.save(str(path), aw.SaveFormat.DOCX)
    return doc_id, path


@pytest.mark.parametrize(
    'flags',
    [
        {'symbolic_fonts': True},
        {'unused_styles': True},
        {'unused_lists': True, 'symbolic_fonts': False},
        dict.fromkeys(FLAGS, True),
    ],
)
def test_cleanup_round_trip(stored_document, flags):
    doc_id, path = stored_document
    assert srv.tool_cleanup_document(doc_id, **flags) == {}
    saved = aw.Document(str(path))
    expected = 'αβ' if flags.get('symbolic_fonts') else SYMBOLS
    assert 'Ordinary text ' + expected in saved.get_text()
    assert (saved.styles.get_by_name('Unused') is None) == flags.get('unused_styles', False)
    assert saved.lists.count == (0 if flags.get('unused_lists') else 1)


@pytest.mark.parametrize('flag', FLAGS)
def test_cleanup_forwards_only_requested_option_and_propagates_failure(
    stored_document, monkeypatch, flag
):
    doc_id, path = stored_document
    original = path.read_bytes()

    class FailingDocument:
        def __init__(self, filename):
            assert filename == str(path)

        def cleanup(self, options):
            assert isinstance(options, aw.CleanupOptions)
            assert options.symbolic_fonts == (flag == 'symbolic_fonts')
            assert options.unused_styles == (flag == 'unused_styles')
            assert options.unused_lists == (flag == 'unused_lists')
            assert options.duplicate_style == (flag == 'duplicate_style')
            assert options.unused_builtin_styles == (flag == 'unused_builtin_styles')
            raise RuntimeError('cleanup failed')

    monkeypatch.setattr(io.aw, 'Document', FailingDocument)
    with pytest.raises(RuntimeError, match='cleanup failed'):
        srv.tool_cleanup_document(doc_id, **{flag: True})
    assert path.read_bytes() == original


def test_cleanup_validation(stored_document):
    doc_id, path = stored_document
    original = path.read_bytes()
    for flag in FLAGS:
        with pytest.raises(ValueError, match=f'{flag} must be a boolean'):
            srv.tool_cleanup_document(doc_id, **{flag: 'false'})
    for enabled in (False, True):
        with pytest.raises(FileNotFoundError, match='Document missing not found'):
            srv.tool_cleanup_document('missing', symbolic_fonts=enabled)
    assert path.read_bytes() == original


def test_cleanup_mcp(stored_document, monkeypatch):
    doc_id, path = stored_document
    original = path.read_bytes()
    monkeypatch.setattr(srv, 'mcp', FastMCP('cleanup test'))
    srv.register_tools()

    async def run():
        async with Client(srv.mcp) as client:
            tool = next(t for t in await client.list_tools() if t.name == 'cleanup_document')
            schema = tool.input_schema
            assert 'remove_information' not in schema['required']
            parameter = schema['properties']['remove_information']
            assert 'REMOVE_PERSONAL_INFORMATION' in parameter['description']
            choices = parameter['anyOf']
            assert any(c.get('type') == 'array' and c['items']['type'] == 'string' for c in choices)
            noop_cases: list[dict[str, object]] = [
                {},
                dict.fromkeys(FLAGS, False),
                {'remove_information': []},
                {'remove_information': [' none ']},
                {'remove_information': None},
            ]
            for flags in noop_cases:
                result = await client.call_tool('cleanup_document', {'doc_id': doc_id, **flags})
                assert result.data == {}
                assert path.read_bytes() == original
            for flag in FLAGS:
                for invalid in ('', ' True ', 'false', 1, 0, None):
                    with pytest.raises(ToolError, match=flag):
                        await client.call_tool(
                            'cleanup_document', {'doc_id': doc_id, flag: invalid}
                        )
                    assert path.read_bytes() == original
            for invalid in ('ALL', [1], [' '], ['UNKNOWN'], ['none', 'comments']):
                with pytest.raises(ToolError, match='remove_information'):
                    await client.call_tool(
                        'cleanup_document', {'doc_id': doc_id, 'remove_information': invalid}
                    )
                assert path.read_bytes() == original
            result = await client.call_tool(
                'cleanup_document',
                {
                    'doc_id': doc_id,
                    'symbolic_fonts': True,
                    'remove_information': [' Document-Properties '],
                },
            )
            assert result.data == {}
            assert not aw.Document(str(path)).built_in_document_properties.title
            assert 'Ordinary text αβ' in aw.Document(str(path)).get_text()

    asyncio.run(run())


@pytest.mark.parametrize(
    'categories', [['COMMENTS'], ['REVISIONS'], ['Comments', ' revisions '], ['ALL']]
)
def test_remove_review_information(stored_document, categories):
    doc_id, path = stored_document
    doc = aw.Document(str(path))
    paragraph = doc.first_section.body.first_paragraph
    comment = aw.Comment(doc, 'Reviewer', 'R', datetime(2025, 1, 1))
    comment.set_text('Question')
    paragraph.append_child(comment)
    comment.add_reply('Editor', 'E', datetime(2025, 1, 2), 'Answer')
    doc.track_revisions = True
    doc.start_track_revisions('Editor')
    paragraph.append_child(aw.Run(doc, 'Accepted edit'))
    doc.stop_track_revisions()
    doc.built_in_document_properties.title = 'Original'
    doc.save(str(path), aw.SaveFormat.DOCX)
    before = aw.Document(str(path))
    assert before.get_child_nodes(aw.NodeType.COMMENT, True).count == 2
    assert before.revisions.count and before.track_revisions

    assert srv.tool_cleanup_document(doc_id, unused_lists=True, remove_information=categories) == {}
    saved = aw.Document(str(path))
    comments = saved.get_child_nodes(aw.NodeType.COMMENT, True)
    assert comments.count == (2 if categories == ['REVISIONS'] else 0)
    assert bool(saved.revisions.count) == (categories == ['COMMENTS'])
    assert saved.track_revisions == (categories == ['COMMENTS'])
    assert 'Accepted edit' in saved.get_text()
    assert not saved.lists.count
    if categories != ['ALL']:
        assert saved.built_in_document_properties.title == 'Original'


@pytest.mark.parametrize('category', ['document-properties', 'remove personal information', 'ALL'])
def test_remove_metadata(stored_document, category):
    doc_id, path = stored_document
    doc = aw.Document(str(path))
    props = doc.built_in_document_properties
    props.title = 'Keep this title'
    props.created_time = datetime(2020, 1, 2)
    props.last_saved_time = datetime(2024, 3, 4)
    props.author = props.company = props.manager = 'Private'
    props.last_saved_by = 'Editor'
    doc.custom_document_properties.add('_AuthorEmail', 'private@example.com')
    doc.custom_document_properties.add('Project', 'Public')
    doc.save(str(path), aw.SaveFormat.DOCX)
    before = aw.Document(str(path))
    original = before.built_in_document_properties
    assert original.title and original.created_time != original.last_saved_time
    assert original.author and original.company and original.manager and original.last_saved_by
    assert before.custom_document_properties.count == 2

    srv.tool_cleanup_document(doc_id, remove_information=[category])
    saved = aw.Document(str(path))
    after = saved.built_in_document_properties
    assert not after.author and not after.company and not after.manager
    assert not saved.custom_document_properties.contains('_AuthorEmail')
    if category != 'document-properties':
        assert saved.remove_personal_information
        assert not after.last_saved_by
    if category == 'remove personal information':
        assert saved.custom_document_properties.contains('Project')
        assert (after.title, after.created_time, after.last_saved_time) == (
            original.title,
            original.created_time,
            original.last_saved_time,
        )
        saved.save(str(path), aw.SaveFormat.DOCX)
        assert aw.Document(str(path)).remove_personal_information
    else:
        assert not after.title
        assert not saved.custom_document_properties.count


@pytest.mark.parametrize('category', ['hidden_text', 'ALL'])
def test_remove_hidden_text(stored_document, category):
    doc_id, path = stored_document
    doc = aw.Document()
    builder = aw.DocumentBuilder(doc)
    lines = ['First', 'Second', 'Third']
    for index, text in enumerate(lines):
        if index:
            builder.writeln()
        builder.write(text)
        paragraph = builder.current_paragraph
        hidden = aw.Run(doc, 'secret')
        hidden.font.hidden = True
        paragraph.append_child(hidden)
        paragraph.paragraph_break_font.hidden = True
    doc.save(str(path), aw.SaveFormat.DOCX)
    before = aw.Document(str(path))
    assert before.get_text().count('secret') == len(lines)
    original = before.first_section.body.paragraphs
    assert sum(p.as_paragraph().paragraph_break_font.hidden for p in original) == len(lines)
    expected = [p.get_text().replace('secret', '') for p in original]

    srv.tool_cleanup_document(doc_id, remove_information=[category])
    saved = aw.Document(str(path))
    paragraphs = saved.first_section.body.paragraphs
    assert paragraphs.count == original.count
    for node, text in zip(paragraphs, expected, strict=True):
        p = node.as_paragraph()
        assert not p.paragraph_break_font.hidden
        assert p.get_text() == text


@pytest.mark.parametrize('category', ['custom_xml_data', 'headers_footers_and_watermarks', 'ALL'])
def test_remove_section_information(stored_document, category):
    doc_id, path = stored_document
    doc = aw.Document()
    doc.custom_xml_parts.add('{12345678-1234-1234-1234-123456789ABC}', '<root>private</root>')
    builder = aw.DocumentBuilder(doc)
    builder.write('Body one')
    builder.insert_break(aw.BreakType.SECTION_BREAK_NEW_PAGE)
    builder.write('Body two')
    for section in doc.sections:
        for kind in (aw.HeaderFooterType.HEADER_PRIMARY, aw.HeaderFooterType.FOOTER_PRIMARY):
            header = aw.HeaderFooter(doc, kind)
            section.as_section().headers_footers.add(header)
            paragraph = aw.Paragraph(doc)
            header.append_child(paragraph)
            paragraph.append_child(aw.Run(doc, 'Private'))
    doc.watermark.set_text('Confidential')
    doc.save(str(path), aw.SaveFormat.DOCX)
    before = aw.Document(str(path))
    assert before.custom_xml_parts.count
    assert before.watermark.type == aw.WatermarkType.TEXT
    for section in before.sections:
        headers = section.as_section().headers_footers
        assert sum('Private' in h.get_text() for h in headers) == 2

    srv.tool_cleanup_document(doc_id, remove_information=[category])
    saved = aw.Document(str(path))
    assert saved.sections.count == 2
    assert 'Body one' in saved.get_text() and 'Body two' in saved.get_text()
    assert bool(saved.custom_xml_parts.count) == (category == 'headers_footers_and_watermarks')
    keep_headers = category == 'custom_xml_data'
    assert (saved.watermark.type == aw.WatermarkType.TEXT) == keep_headers
    for section in saved.sections:
        # Evaluation saves add their own headers and footers.
        headers = section.as_section().headers_footers
        assert sum('Private' in h.get_text() for h in headers) == (2 if keep_headers else 0)


@pytest.mark.parametrize('category', ['hidden shapes', 'ALL'])
def test_remove_hidden_shapes(stored_document, category):
    doc_id, path = stored_document
    doc = aw.Document(str(path))
    paragraph = doc.first_section.body.first_paragraph
    group = aw.drawing.GroupShape(doc)
    group.width = group.height = 100
    group.hidden = True
    paragraph.append_child(group)
    for parent, hidden in [(group, False), (paragraph, True), (paragraph, False)]:
        shape = aw.drawing.Shape(doc, aw.drawing.ShapeType.RECTANGLE)
        shape.width = shape.height = 20
        shape.hidden = hidden
        parent.append_child(shape)
    doc.save(str(path), aw.SaveFormat.DOCX)
    before = aw.Document(str(path))
    assert before.get_child_nodes(aw.NodeType.GROUP_SHAPE, True)[0].as_group_shape().hidden
    assert before.first_section.body.get_child_nodes(aw.NodeType.SHAPE, True).count == 3

    srv.tool_cleanup_document(doc_id, remove_information=[category])
    saved = aw.Document(str(path))
    assert not saved.get_child_nodes(aw.NodeType.GROUP_SHAPE, True).count
    shapes = saved.first_section.body.get_child_nodes(aw.NodeType.SHAPE, True)
    assert shapes.count == 1 and not shapes[0].as_shape().hidden
    assert 'Ordinary text' in saved.get_text()


def test_information_validation(stored_document):
    doc_id, path = stored_document
    original = path.read_bytes()
    for value, message in [
        ('ALL', 'must be a list'),
        (('COMMENTS',), 'must be a list'),
        (['COMMENTS', None], 'non-blank strings'),
        (['  '], 'non-blank strings'),
        (['ALL', 'unknown'], 'Unknown remove_information category.*unknown'),
        (['NONE', 'all'], 'cannot combine NONE'),
    ]:
        with pytest.raises(ValueError, match=message):
            srv.tool_cleanup_document(doc_id, unused_lists=True, remove_information=value)
        assert path.read_bytes() == original
    with pytest.raises(FileNotFoundError, match='Document missing not found'):
        srv.tool_cleanup_document('missing', remove_information=['ALL'])


def test_information_failure(stored_document, monkeypatch):
    doc_id, path = stored_document
    original = path.read_bytes()

    class FailingDocument:
        def __init__(self, filename):
            assert filename == str(path)

        def remove_document_information(self, kind):
            assert kind == aw.RemoveDocumentInformationType.HIDDEN_TEXT
            raise RuntimeError('removal failed')

    monkeypatch.setattr(io.aw, 'Document', FailingDocument)
    with pytest.raises(RuntimeError, match='removal failed'):
        srv.tool_cleanup_document(doc_id, remove_information=['hidden-text'])
    assert path.read_bytes() == original
