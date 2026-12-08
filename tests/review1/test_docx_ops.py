import json
from docx import Document
from docx.shared import Pt
import pytest
from scripts.review1.docx_ops import Editor

def _doc(tmp_path):
    d = Document()
    for t in ["제 1 장  총칙", "제 1 조 (목적)", "월별 보고한다.", "제 2 조 (계수)", "당일 입금한다.",
              "제 1 장  감사", "제 1 조 (감사)", "감사한다."]:
        p = d.add_paragraph()
        r = p.add_run(t); r.font.size = Pt(12); r.font.bold = t.startswith("제")
    path = tmp_path / "m.docx"; d.save(path); return path

def test_replace_keeps_format(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    e = Editor(_doc(tmp_path), "TST")
    p = e.replace("월별 보고한다.", "분기별 보고한다.")
    assert p.text == "분기별 보고한다." and p.runs[0].font.size == Pt(12)

def test_find_missing_raises(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    e = Editor(_doc(tmp_path), "TST")
    with pytest.raises(LookupError):
        e.find("제 1 조 (목적)x")

def test_delete_and_insert_and_log(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    src = _doc(tmp_path)
    e = Editor(src, "TST")
    assert e.delete("당일 입금한다.") == "당일 입금한다."
    e.insert_after("제 2 조 (계수)", "다음 영업일까지 입금한다.")
    e.save()
    texts = [p.text for p in Document(src).paragraphs]
    assert "당일 입금한다." not in texts
    assert texts[texts.index("제 2 조 (계수)") + 1] == "다음 영업일까지 입금한다."
    log = json.loads((tmp_path / "docs/review-1st/TST_changes.json").read_text())
    assert "다음 영업일까지 입금한다." in log["changed"] and "당일 입금한다." in log["deleted"]

def test_article_by_section(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    e = Editor(_doc(tmp_path), "TST")
    assert e.article(1, section=2).text == "제 1 조 (감사)"

# ---- Fix round 1 ----
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

def _cell_doc(tmp_path):
    d = Document()
    d.add_paragraph("앞 문단")
    t = d.add_table(rows=1, cols=1)
    p = t.rows[0].cells[0].paragraphs[0]
    r = p.add_run("셀 문장"); r.font.size = Pt(9)
    path = tmp_path / "c.docx"; d.save(path); return path

def test_delete_only_cell_paragraph_keeps_it(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    e = Editor(_cell_doc(tmp_path), "TST")
    assert e.delete("셀 문장") == "셀 문장"
    cell = e.doc.tables[0].rows[0].cells[0]
    assert len(cell.paragraphs) == 1 and cell.paragraphs[0].text == ""
    assert e.deleted == ["셀 문장"]

def test_delete_section_break_raises(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    d = Document()
    p = d.add_paragraph("구역 끝")
    p._p.get_or_add_pPr().append(parse_xml(f'<w:sectPr {nsdecls("w")}/>'))
    path = tmp_path / "s.docx"; d.save(path)
    e = Editor(path, "TST")
    with pytest.raises(ValueError):
        e.delete("구역 끝")

def test_replace_refuses_hyperlink_and_fields(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    d = Document()
    p = d.add_paragraph("링크 문단")
    p._p.append(parse_xml(f'<w:hyperlink {nsdecls("w")}><w:r><w:t>x</w:t></w:r></w:hyperlink>'))
    q = d.add_paragraph("필드 문단")
    q._p.append(parse_xml(f'<w:r {nsdecls("w")}><w:fldChar w:fldCharType="begin"/></w:r>'))
    path = tmp_path / "h.docx"; d.save(path)
    e = Editor(path, "TST")
    with pytest.raises(ValueError, match="hyperlink"):
        e.replace(e.doc.paragraphs[0].text, "새")
    with pytest.raises(ValueError, match="fldChar"):
        e.replace(e.doc.paragraphs[1].text, "새")

def test_insert_after_drops_bookmarks_and_uses_hyperlink_run_format(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    d = Document()
    p = d.add_paragraph()
    p._p.append(parse_xml(f'<w:bookmarkStart {nsdecls("w")} w:id="7" w:name="bm"/>'))
    p._p.append(parse_xml(
        f'<w:hyperlink {nsdecls("w")}><w:r><w:rPr><w:sz w:val="18"/></w:rPr><w:t>링크 모델</w:t></w:r></w:hyperlink>'))
    p._p.append(parse_xml(f'<w:bookmarkEnd {nsdecls("w")} w:id="7"/>'))
    path = tmp_path / "b.docx"; d.save(path)
    e = Editor(path, "TST")
    new = e.insert_after("링크 모델", "새 문장")
    xml = new._p.xml
    assert "bookmark" not in xml and "hyperlink" not in xml
    assert new.text == "새 문장" and new.runs[0].font.size == Pt(9)

def test_insert_after_in_table_cell_and_strips_sectPr(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    e = Editor(_cell_doc(tmp_path), "TST")
    new = e.insert_after("셀 문장", "셀 새 문장")
    cell = e.doc.tables[0].rows[0].cells[0]
    assert [p.text for p in cell.paragraphs] == ["셀 문장", "셀 새 문장"]
    assert new.runs[0].font.size == Pt(9)

def test_insert_after_strips_sectPr_from_model(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    d = Document()
    p = d.add_paragraph("구역 모델")
    p._p.get_or_add_pPr().append(parse_xml(f'<w:sectPr {nsdecls("w")}/>'))
    path = tmp_path / "s2.docx"; d.save(path)
    new = Editor(path, "TST").insert_after("구역 모델", "새")
    assert "sectPr" not in new._p.xml

def test_article_ignores_cross_references(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    d = Document()
    for t in ["제 1 장  총칙", "제 2 조에 따라 처리한다.", "제 2 조 (계수)"]:
        d.add_paragraph(t)
    path = tmp_path / "a.docx"; d.save(path)
    assert Editor(path, "TST").article(2, section=1).text == "제 2 조 (계수)"
