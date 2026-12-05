import sys
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

from docx import Document
from docx.oxml.ns import qn

from generate_word import create_full_word_resume
from resume_export import _scaled_copy, export_one_page


def test_scaling_preserves_content_and_hebrew_sizes(tmp_path):
    source, scaled = tmp_path / 'source.docx', tmp_path / 'scaled.docx'
    create_full_word_resume('Resume/Hebrew_Resume.json', source)
    _scaled_copy(source, scaled, 0.8)
    before, after = Document(source), Document(scaled)
    assert [p.text for p in before.paragraphs] == [p.text for p in after.paragraphs]
    assert before.element.xpath('.//w:hyperlink/@r:id') == after.element.xpath('.//w:hyperlink/@r:id')
    for tag in ('sz', 'szCs'):
        old = before.element.xpath('.//w:' + tag)
        new = after.element.xpath('.//w:' + tag)
        assert old and len(old) == len(new)
        assert [int(s.get(qn('w:val'))) for s in new] == [
            max(1, round(int(s.get(qn('w:val'))) * 0.8)) for s in old]


def _word_mocks(page_counts):
    com = MagicMock()
    word = MagicMock()
    document = word.Documents.Open.return_value
    document.ComputeStatistics.side_effect = page_counts
    document.ExportAsFixedFormat.side_effect = lambda path, _: Path(path).write_bytes(b'PDF')
    client = SimpleNamespace(DispatchEx=MagicMock(return_value=word))
    modules = {'pythoncom': com, 'win32com': SimpleNamespace(client=client),
               'win32com.client': client}
    return modules, com, word


def test_export_stops_when_one_page_and_uses_matching_file(tmp_path):
    source, pdf = tmp_path / 'resume.docx', tmp_path / 'resume.pdf'
    create_full_word_resume('Resume/English_Resume.json', source)
    original = Document(source)
    modules, com, word = _word_mocks([2, 2, 1])
    with patch.dict(sys.modules, modules):
        assert export_one_page(source, pdf) == 9
    assert word.Documents.Open.call_count == 3
    assert word.Documents.Open.return_value.Close.call_count == 3
    assert [p.text for p in Document(source).paragraphs] == [p.text for p in original.paragraphs]
    assert pdf.read_bytes() == b'PDF'
    word.Quit.assert_called_once()
    com.CoUninitialize.assert_called_once()


def test_single_page_keeps_font_sizes(tmp_path):
    source = tmp_path / 'resume.docx'
    create_full_word_resume('Resume/English_Resume.json', source)
    before = Document(source).element.xml
    modules, _, word = _word_mocks([1])
    with patch.dict(sys.modules, modules):
        assert export_one_page(source, tmp_path / 'resume.pdf') == 10
    assert Document(source).element.xml == before
    assert word.Documents.Open.call_count == 1


def test_unfittable_document_stops_without_publishing_old_pdf(tmp_path):
    import pytest

    source, pdf = tmp_path / 'resume.docx', tmp_path / 'resume.pdf'
    create_full_word_resume('Resume/English_Resume.json', source)
    before = source.read_bytes()
    pdf.write_bytes(b'previous export')
    modules, com, word = _word_mocks([2] * 20)
    with patch.dict(sys.modules, modules), pytest.raises(RuntimeError):
        export_one_page(source, pdf)
    assert source.read_bytes() == before
    assert pdf.read_bytes() == b'previous export'
    assert word.Documents.Open.call_count == 20
    word.Quit.assert_called_once()
    com.CoUninitialize.assert_called_once()
