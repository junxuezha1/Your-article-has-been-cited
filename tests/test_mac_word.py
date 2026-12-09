import subprocess
import sys
from zipfile import ZipFile

import pytest
from docx import Document

import extract_references as extraction


TITLE = "数字时代乡村治理的实践路径研究"
BODY_REF = "[1] 张三, 李四. 数字治理研究[J]. 社会科学研究, 2024, 12(3): 10-18."
FOOTNOTE_REF = "王五. 创业教育实践研究[J]. 高等教育研究, 2023, 11(2): 20-28."
ENDNOTE_REF = "赵六. 科技创新管理研究[J]. 科学学研究, 2022, 10(1): 30-38."
WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def make_document(path, with_references=True):
    document = Document()
    document.add_paragraph(TITLE)
    document.add_paragraph("张三，李四")
    document.add_paragraph("摘要：本文研究数字时代的乡村治理。")
    if with_references:
        document.add_paragraph("参考文献")
        document.add_paragraph(BODY_REF)
    document.save(path)


@pytest.mark.parametrize("platform", ["darwin", "linux"])
def test_docx_body_references_without_word_or_wps(tmp_path, monkeypatch, platform):
    monkeypatch.setattr(extraction.sys, "platform", platform)
    source = tmp_path / "测试稿件.docx"
    make_document(source)

    result = extraction.extract_from_word(str(source))

    assert result["error"] is None
    assert result["source_file"] == source.name
    assert result["article_title"] == TITLE
    assert result["article_authors"] == "张三，李四"
    assert result["ref_source"] == "正文参考文献章节"
    assert len(result["references"]) == 1
    assert result["references"][0]["title"] == "数字治理研究"


def test_docx_reads_both_note_types_and_ignores_separators(tmp_path, monkeypatch):
    monkeypatch.setattr(extraction.sys, "platform", "darwin")
    source = tmp_path / "notes.docx"
    make_document(source)
    with ZipFile(source, "a") as archive:
        for name, reference in (("footnote", FOOTNOTE_REF), ("endnote", ENDNOTE_REF)):
            # Split text over runs, as happens with different Word formatting.
            xml = f'''<w:{name}s xmlns:w="{WORD_NS}">
              <w:{name} w:type="separator" w:id="-1">
                <w:p><w:r><w:t>必须忽略的分隔符[J]</w:t></w:r></w:p>
              </w:{name}>
              <w:{name} w:id="1"><w:p>
                <w:r><w:t>{reference[:3]}</w:t></w:r>
                <w:r><w:t>{reference[3:]}</w:t></w:r>
              </w:p></w:{name}>
            </w:{name}s>'''
            archive.writestr(f"word/{name}s.xml", xml)

    result = extraction.extract_from_word(str(source))

    assert result["error"] is None
    assert result["ref_source"] == "脚注/尾注"
    assert [reference["title"] for reference in result["references"]] == [
        "创业教育实践研究", "科技创新管理研究",
    ]


def test_corrupt_docx_returns_existing_error_contract(tmp_path, monkeypatch):
    monkeypatch.setattr(extraction.sys, "platform", "darwin")
    source = tmp_path / "broken.docx"
    source.write_bytes(b"not a Word file")

    result = extraction.extract_from_word(str(source))

    assert result["source_file"] == source.name
    assert result["article_title"] == "解析失败"
    assert result["article_authors"] == ""
    assert result["references"] == []
    assert result["ref_source"] == ""
    assert result["error"]


@pytest.mark.skipif(sys.platform != "darwin", reason="requires macOS system textutil")
def test_legacy_doc_converts_with_system_textutil(tmp_path):
    source = tmp_path / "稿件 含空格.docx"
    make_document(source)
    legacy = tmp_path / "稿件 含空格.doc"
    subprocess.run(
        ["/usr/bin/textutil", "-convert", "doc", "-output", str(legacy), str(source)],
        check=True, capture_output=True, timeout=60,
    )

    result = extraction.extract_from_word(str(legacy))

    assert result["error"] is None
    assert result["article_title"] == TITLE
    assert result["references"][0]["title"] == "数字治理研究"
    assert legacy.is_file()


@pytest.mark.skipif(sys.platform != "darwin", reason="requires macOS system textutil")
def test_invalid_legacy_doc_returns_conversion_guidance(tmp_path):
    source = tmp_path / "broken.doc"
    source.write_bytes(b"not a Word file")

    result = extraction.extract_from_word(str(source))

    assert result["article_title"] == "解析失败"
    assert result["references"] == []
    assert "另存为 .docx 或 PDF" in result["error"]


def test_linux_legacy_doc_returns_conversion_guidance(tmp_path, monkeypatch):
    monkeypatch.setattr(extraction.sys, "platform", "linux")

    result = extraction.extract_from_word(str(tmp_path / "old.doc"))

    assert result["references"] == []
    assert "另存为 .docx 或 PDF" in result["error"]
