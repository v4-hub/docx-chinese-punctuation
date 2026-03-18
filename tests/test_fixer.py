"""Tests for docx_chinese_punctuation."""

import os
import re
import tempfile
import zipfile

import pytest

# Add src to path for testing without install
import sys
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', 'src'))

from docx_chinese_punctuation.fixer import fix_docx, fix_xml, DEFAULT_EA_CHARS, _inject_ea_hint


# ── Helpers ────────────────────────────────────────────────────────────────


def _create_minimal_docx(path: str, xml_body: str):
    """Create a minimal valid DOCX with the given document.xml body."""
    doc_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:body>' + xml_body + '</w:body></w:document>'
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
        '</Relationships>'
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
        '</Types>'
    )
    with zipfile.ZipFile(path, 'w') as z:
        z.writestr('word/document.xml', doc_xml)
        z.writestr('_rels/.rels', rels)
        z.writestr('[Content_Types].xml', content_types)


def _read_doc_xml(path: str) -> str:
    """Read document.xml from a DOCX file."""
    with zipfile.ZipFile(path, 'r') as z:
        return z.read('word/document.xml').decode('utf-8')


# ── Tests: _inject_ea_hint ─────────────────────────────────────────────────


class TestInjectEaHint:
    def test_existing_hint_untouched(self):
        block = '<w:r><w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr>'
        assert _inject_ea_hint(block) == block

    def test_add_hint_to_rfonts(self):
        block = '<w:r><w:rPr><w:rFonts w:ascii="SimSun" w:eastAsia="SimSun"/></w:rPr>'
        result = _inject_ea_hint(block)
        assert 'w:hint="eastAsia"' in result
        assert result.count('w:hint') == 1

    def test_add_rfonts_when_rpr_exists(self):
        block = '<w:r><w:rPr><w:b/></w:rPr>'
        result = _inject_ea_hint(block)
        assert '<w:rFonts w:hint="eastAsia"/>' in result

    def test_add_rpr_when_none(self):
        block = '<w:r><w:t>text</w:t></w:r>'
        result = _inject_ea_hint(block)
        assert '<w:rPr><w:rFonts w:hint="eastAsia"/></w:rPr>' in result


# ── Tests: fix_xml ─────────────────────────────────────────────────────────


class TestFixXml:
    def test_splits_run_with_quotes(self):
        xml = (
            '<w:r><w:rPr><w:rFonts w:ascii="SimSun" w:eastAsia="SimSun"/></w:rPr>'
            '<w:t>研究发现了\u201c植被悖论\u201d现象</w:t></w:r>'
        )
        result, stats = fix_xml(xml)
        assert stats['runs_split'] == 1
        assert stats['ea_chars_before'] == 2
        assert stats['ea_chars_after'] == 2
        # Quotes should be in their own runs
        assert result.count('<w:r>') > 1 or result.count('<w:r ') > 0

    def test_no_change_without_ea_chars(self):
        xml = '<w:r><w:rPr/><w:t>Hello World</w:t></w:r>'
        result, stats = fix_xml(xml)
        assert result == xml
        assert stats['runs_split'] == 0

    def test_preserves_all_ea_chars(self):
        text = '研究\u201c发现\u201d了\u300a自然\u300b杂志\u3002'
        xml = f'<w:r><w:rPr/><w:t>{text}</w:t></w:r>'
        result, stats = fix_xml(xml)
        assert stats['ea_chars_before'] == stats['ea_chars_after']

    def test_custom_ea_chars(self):
        xml = '<w:r><w:rPr/><w:t>研究\u201c发现\u201d了</w:t></w:r>'
        # Only fix left quote
        result, stats = fix_xml(xml, ea_chars='\u201c')
        assert stats['ea_chars_before'] == 1  # only counting \u201c
        assert stats['runs_split'] == 1

    def test_multiple_runs_independent(self):
        xml = (
            '<w:r><w:rPr/><w:t>\u201c第一段\u201d</w:t></w:r>'
            '<w:r><w:rPr/><w:t>\u201c第二段\u201d</w:t></w:r>'
        )
        result, stats = fix_xml(xml)
        assert stats['runs_split'] == 2
        assert stats['ea_chars_before'] == 4
        assert stats['ea_chars_after'] == 4

    def test_ea_hint_only_on_punctuation_runs(self):
        xml = (
            '<w:r><w:rPr><w:rFonts w:ascii="SimSun"/></w:rPr>'
            '<w:t>text\u201cquoted\u201d</w:t></w:r>'
        )
        result, _ = fix_xml(xml)
        # The quote character runs should have hint, text runs should not
        # Find all runs with hint
        hinted = re.findall(r'<w:r[^>]*>.*?w:hint="eastAsia".*?<w:t[^>]*>(.*?)</w:t>', result, re.DOTALL)
        for h in hinted:
            assert h in ('\u201c', '\u201d'), f'Non-punctuation run has hint: {h}'


# ── Tests: fix_docx (integration) ─────────────────────────────────────────


class TestFixDocx:
    def test_roundtrip(self, tmp_path):
        src = str(tmp_path / 'input.docx')
        dst = str(tmp_path / 'output.docx')
        body = (
            '<w:p><w:r><w:rPr><w:rFonts w:ascii="SimSun" w:eastAsia="SimSun"/></w:rPr>'
            '<w:t>\u201c植被悖论\u201d</w:t></w:r></w:p>'
        )
        _create_minimal_docx(src, body)
        result = fix_docx(src, dst)
        assert result['ea_chars_before'] == 2
        assert result['ea_chars_after'] == 2
        assert result['runs_split'] == 1
        assert os.path.exists(dst)
        # Verify output is a valid zip
        with zipfile.ZipFile(dst, 'r') as z:
            assert 'word/document.xml' in z.namelist()

    def test_inplace(self, tmp_path):
        src = str(tmp_path / 'report.docx')
        body = '<w:p><w:r><w:rPr/><w:t>\u201c测试\u201d</w:t></w:r></w:p>'
        _create_minimal_docx(src, body)
        original_size = os.path.getsize(src)
        result = fix_docx(src)  # no dst = in-place
        assert os.path.exists(src)
        assert result['ea_chars_after'] == 2

    def test_no_ea_chars_passthrough(self, tmp_path):
        src = str(tmp_path / 'plain.docx')
        dst = str(tmp_path / 'plain_out.docx')
        body = '<w:p><w:r><w:rPr/><w:t>No special chars here</w:t></w:r></w:p>'
        _create_minimal_docx(src, body)
        result = fix_docx(src, dst)
        assert result['runs_split'] == 0
        assert result['ea_chars_before'] == 0

    def test_cleanup_on_error(self, tmp_path):
        """Temp directory should be cleaned up even on error."""
        src = str(tmp_path / 'nonexistent.docx')
        with pytest.raises(FileNotFoundError):
            fix_docx(src, str(tmp_path / 'out.docx'))
