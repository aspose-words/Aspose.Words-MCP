import asyncio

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
            for flags in ({}, dict.fromkeys(FLAGS, False)):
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
            result = await client.call_tool(
                'cleanup_document', {'doc_id': doc_id, 'symbolic_fonts': True}
            )
            assert result.data == {}
            assert 'Ordinary text αβ' in aw.Document(str(path)).get_text()

    asyncio.run(run())
