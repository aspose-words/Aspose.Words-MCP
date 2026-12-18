import asyncio
import base64
from pathlib import Path

import aspose.words as aw
import pytest
from fastmcp import Client, FastMCP
from fastmcp.exceptions import ToolError

import mcp_server as srv
from core import io
from core.store import DocumentStore
from core.utils import docs_util

# Minimal binary HWP 5.0 file with one Korean paragraph.
HWP = Path(__file__).parents[1] / 'fixtures' / 'hello.hwp'

# WordPerfect 6.x binary header, document area at byte 32, one hard return.
WPD = bytes.fromhex('ff575043 20000000 010a0201 00001000') + bytes(16) + b'Hello WordPerfect!\xcc'


@pytest.fixture
def managed_dir(tmp_path, monkeypatch):
    directory = tmp_path / 'managed'
    directory.mkdir()
    monkeypatch.setattr(docs_util, '_DATA_DIR', directory)
    monkeypatch.setattr(srv, 'document_store', DocumentStore())
    monkeypatch.setattr(srv, 'mcp', FastMCP('import test'))
    srv.register_tools()
    return directory


@pytest.mark.parametrize(
    ('filename', 'content', 'expected_text', 'formats'),
    [
        ('hello.hwp', HWP.read_bytes(), '안녕하세요 한글 문서', (None, 'hwp', ' HwP ')),
        ('hello.wpd', WPD, 'Hello WordPerfect!', (None, 'word_perfect')),
        ('legacy.doc', WPD, 'Hello WordPerfect!', (None, ' Word-Perfect ', 'WORD PERFECT')),
    ],
)
def test_import_document_mcp(managed_dir, filename, content, expected_text, formats):
    source = managed_dir / filename
    source.write_bytes(content)

    async def run():
        async with Client(srv.mcp) as client:
            tools = await client.list_tools()
            schema = next(t.input_schema for t in tools if t.name == 'import_document')
            assert schema['required'] == ['filename']
            assert schema['properties']['filename']['type'] == 'string'
            assert schema['properties']['load_format']['default'] is None
            ids = set()
            for fmt in formats:
                args = {} if fmt is None else {'load_format': fmt}
                path_arg = filename if fmt is None else str(source)
                result = await client.call_tool('import_document', {'filename': path_arg, **args})
                doc_id = result.data['docId']
                assert doc_id and doc_id not in ids
                ids.add(doc_id)
                assert result.data == {'docId': doc_id, 'name': source.name}
                assert srv.document_store.get_document_name(doc_id) == source.name
                path = managed_dir / f'{doc_id}.docx'
                assert aw.Document(str(path)).original_load_format == aw.LoadFormat.DOCX
                ref = {'doc_id': doc_id}
                await client.call_tool('add_paragraph', {**ref, 'text': 'Edited'})
                text = (await client.call_tool('get_text', ref)).data['text']
                assert expected_text in text and 'Edited' in text
                pdf = await client.call_tool('export_base64', {**ref, 'fmt': 'pdf'})
                assert base64.b64decode(pdf.data['base64']).startswith(b'%PDF-')
                assert source.read_bytes() == content

    asyncio.run(run())


def test_import_rejects_external_paths(managed_dir, tmp_path):
    outside = tmp_path / 'outside.hwp'
    outside.write_bytes(HWP.read_bytes())
    link = managed_dir / 'link.hwp'
    link.symlink_to(outside)
    for path in (outside, managed_dir / '..' / outside.name, link):
        with pytest.raises(ValueError, match='data directory'):
            srv.tool_import_document(str(path))
    assert srv.document_store.size() == 0
    assert list(managed_dir.iterdir()) == [link]


def test_import_errors_leave_store_empty(managed_dir):
    tmp_path = managed_dir
    bad = tmp_path / 'bad.hwp'
    bad.write_bytes(b'not a Hangul document')
    truncated = tmp_path / 'truncated.hwp'
    truncated.write_bytes(HWP.read_bytes()[:256])
    other = tmp_path / 'other.docx'
    aw.Document().save(str(other))
    bad_wpd = tmp_path / 'bad.wpd'
    bad_wpd.write_bytes(b'not a WordPerfect document')
    truncated_doc = tmp_path / 'legacy.doc'
    truncated_doc.write_bytes(WPD[:16])
    cases = [
        ({'filename': str(bad_wpd)}, 'Expected a WordPerfect'),
        ({'filename': str(bad_wpd), 'load_format': 'word_perfect'}, 'Expected a WordPerfect'),
        ({'filename': str(other), 'load_format': 'word_perfect'}, 'Expected a WordPerfect'),
        ({'filename': str(truncated_doc), 'load_format': 'word_perfect'}, 'FileCorruptedException'),
        (
            {'filename': str(tmp_path / 'missing.wpd'), 'load_format': 'word_perfect'},
            'Source file not found',
        ),
        ({}, 'filename'),
        ({'filename': '  '}, 'filename must not be blank'),
        ({'filename': str(tmp_path)}, 'not a file'),
        ({'filename': str(tmp_path / 'missing')}, 'Source file not found'),
        ({'filename': str(bad)}, 'Expected an HWP'),
        ({'filename': str(bad), 'load_format': 'hwp'}, 'Expected an HWP'),
        ({'filename': str(truncated), 'load_format': 'hwp'}, 'corrupted'),
        ({'filename': str(other), 'load_format': 'hwp'}, 'Expected an HWP'),
    ]
    sources = set(managed_dir.iterdir())
    cases.extend(
        ({'filename': str(other), 'load_format': invalid}, 'load_format must be')
        for invalid in ('', '  ', 'hwpx')
    )

    async def run():
        async with Client(srv.mcp) as client:
            for args, message in cases:
                with pytest.raises(ToolError, match=message):
                    await client.call_tool('import_document', args)
                assert srv.document_store.size() == 0
                assert set(managed_dir.iterdir()) == sources

    asyncio.run(run())
    doc_id, name = io.import_from_file(str(other))
    assert name == other.name
    assert (managed_dir / f'{doc_id}.docx').is_file()


@pytest.mark.parametrize(
    ('fmt', 'expected'),
    [('hwp', aw.LoadFormat.HWP), ('word_perfect', aw.LoadFormat.WORD_PERFECT)],
)
def test_import_save_failure(managed_dir, monkeypatch, fmt, expected):
    source = managed_dir / 'source.doc'
    source.write_bytes(WPD if fmt == 'word_perfect' else HWP.read_bytes())

    class FailingDocument:
        def __init__(self, filename, options):
            assert filename == str(source.resolve())
            assert options.load_format == expected
            self.original_load_format = expected

        def save(self, filename, fmt):
            assert fmt == aw.SaveFormat.DOCX
            Path(filename).write_bytes(b'partial')
            raise OSError('save failed')

    monkeypatch.setattr(io.aw, 'Document', FailingDocument)
    with pytest.raises(OSError, match='save failed'):
        srv.tool_import_document(str(source), fmt)
    assert srv.document_store.size() == 0
    assert list(managed_dir.iterdir()) == [source]
