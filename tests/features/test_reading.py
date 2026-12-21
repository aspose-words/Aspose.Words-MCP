import math
from unittest.mock import Mock, PropertyMock

import aspose.words as aw
import pytest

import mcp_server as srv
from core import io
from core.utils.docs_util import docx_path


@pytest.mark.parametrize(
    'text',
    [
        'The cat sat on the mat. It saw a bird.',
        'Although the preliminary observations appeared promising, the investigators '
        'recommended additional experiments to establish statistical significance.',
    ],
)
def test_stats_readability(text):
    doc_id, _ = io.create_document()
    path = docx_path(doc_id)
    doc = aw.Document()
    aw.DocumentBuilder(doc).write(text)
    doc.save(str(path))
    before = path.read_bytes()
    expected = aw.Document(str(path)).readability_statistics

    info = srv.tool_get_info(doc_id)
    counts = {key: info[key] for key in ('words', 'paragraphs', 'pages')}
    assert srv.tool_stats(doc_id) == counts
    assert srv.tool_stats(doc_id, include_readability=False) == counts
    assert srv.tool_stats(doc_id, include_readability=True) == {
        **counts,
        'readability': {
            'flesch_reading_easy': expected.flesch_reading_easy,
            'flesch_kincaid_grade_level': expected.flesch_kincaid_grade_level,
        },
    }
    assert path.read_bytes() == before


def test_stats_empty_document():
    doc_id, _ = io.create_document()
    scores = aw.Document(str(docx_path(doc_id))).readability_statistics
    assert math.isnan(scores.flesch_reading_easy)
    assert math.isnan(scores.flesch_kincaid_grade_level)
    assert srv.tool_stats(doc_id)['words'] == 0
    with pytest.raises(ValueError, match='non-finite readability scores'):
        srv.tool_stats(doc_id, include_readability=True)


def test_stats_only_calculates_readability_on_request(monkeypatch):
    doc_id, _ = io.create_document()
    doc = aw.Document()
    wrapped = Mock(wraps=doc, sections=doc.sections)
    calculation = PropertyMock(side_effect=RuntimeError('Calculation failed'))
    type(wrapped).readability_statistics = calculation
    monkeypatch.setattr(aw, 'Document', Mock(return_value=wrapped))

    srv.tool_stats(doc_id)
    srv.tool_stats(doc_id, include_readability=False)
    calculation.assert_not_called()
    with pytest.raises(RuntimeError, match='Calculation failed'):
        srv.tool_stats(doc_id, include_readability=True)


@pytest.mark.parametrize('invalid', [None, '', ' ', 'true', 'false', 0, 1])
def test_stats_invalid_readability_flag(invalid):
    doc_id, _ = io.create_document()
    with pytest.raises(ValueError, match='include_readability must be a boolean'):
        srv.tool_stats(doc_id, include_readability=invalid)
