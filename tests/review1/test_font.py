from docx import Document
from docx.shared import RGBColor
from scripts.review1.font_normalize import normalize_docx, audit_docx

def test_normalize_makes_black_malgun(tmp_path):
    d = Document()
    r = d.add_paragraph().add_run("제 1 장  총칙")
    r.font.color.rgb = RGBColor(0x1A, 0x3A, 0x5C); r.font.name = "Arial"
    t = d.add_table(rows=1, cols=1); t.style = "Table Grid"
    tr = t.cell(0, 0).paragraphs[0].add_run("표 글자"); tr.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
    p = tmp_path / "a.docx"; d.save(p)
    assert audit_docx(p)["non_black"] >= 2
    n = normalize_docx(p)
    assert n > 0
    a = audit_docx(p)
    assert a == {"non_black": 0, "non_malgun": 0}
    assert Document(p).paragraphs[0].runs[0].font.size == r.font.size  # 크기 그대로

def test_table_border_color_untouched(tmp_path):
    d = Document(); t = d.add_table(rows=1, cols=1)
    p = tmp_path / "b.docx"; d.save(p)
    import zipfile
    before = zipfile.ZipFile(p).read("word/document.xml").count(b"w:tblBorders")
    normalize_docx(p)
    after = zipfile.ZipFile(p).read("word/document.xml").count(b"w:tblBorders")
    assert before == after


# ---- Fix round 1 ----
import zipfile
from lxml import etree

WNS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

def _q(n):
    return f"{{{WNS}}}{n}"

def _wrap(body):
    return (f'<w:document xmlns:w="{WNS}"><w:body>{body}</w:body></w:document>').encode()

def test_rfonts_after_rstyle_and_color_schema_order():
    from scripts.review1.font_normalize import normalize_xml
    xml = _wrap('<w:p><w:r><w:rPr><w:rStyle w:val="X"/><w:b/><w:sz w:val="20"/></w:rPr><w:t>a</w:t></w:r></w:p>')
    out, _ = normalize_xml(xml)
    rpr = etree.fromstring(out).find(f".//{_q('rPr')}")
    tags = [etree.QName(c).localname for c in rpr]
    assert tags[:2] == ["rStyle", "rFonts"]

def test_docdefaults_color_schema_position():
    from scripts.review1.font_normalize import normalize_xml
    xml = (f'<w:styles xmlns:w="{WNS}"><w:docDefaults><w:rPrDefault><w:rPr>'
           '<w:sz w:val="22"/><w:lang w:val="ko-KR"/></w:rPr></w:rPrDefault></w:docDefaults></w:styles>').encode()
    out, _ = normalize_xml(xml)
    rpr = etree.fromstring(out).find(f".//{_q('rPr')}")
    tags = [etree.QName(c).localname for c in rpr]
    assert tags == ["rFonts", "color", "sz", "lang"]

def test_atomic_write_on_malformed_xml(tmp_path):
    from scripts.review1.font_normalize import normalize_docx
    p = tmp_path / "bad.docx"
    with zipfile.ZipFile(p, "w") as z:
        z.writestr("word/document.xml", "<w:document><broken")
    before = p.read_bytes()
    try:
        normalize_docx(p)
        assert False, "should raise"
    except Exception:
        pass
    assert p.read_bytes() == before
    assert list(tmp_path.glob("*.tmp")) == []

def test_sdtpr_color_untouched():
    from scripts.review1.font_normalize import normalize_xml
    xml = _wrap('<w:sdt><w:sdtPr><w:color w:val="FF0000"/></w:sdtPr><w:sdtContent/></w:sdt>')
    out, _ = normalize_xml(xml)
    c = etree.fromstring(out).find(f".//{_q('sdtPr')}/{_q('color')}")
    assert c.get(_q("val")) == "FF0000"

def test_audit_matches_normalize_and_idempotent(tmp_path):
    from scripts.review1.font_normalize import normalize_docx, audit_docx
    d = Document()
    r = d.add_paragraph().add_run("x"); r.font.color.rgb = RGBColor(1, 2, 3)
    d.add_paragraph().add_run("y").bold = True
    p = tmp_path / "c.docx"; d.save(p)
    assert audit_docx(p)["non_malgun"] > 0  # rPr without rFonts counted
    assert normalize_docx(p) > 0
    assert audit_docx(p) == {"non_black": 0, "non_malgun": 0}
    assert normalize_docx(p) == 0
    assert audit_docx(p) == {"non_black": 0, "non_malgun": 0}


# ---- Fix round 2 ----
def test_mode_preserved_in_place(tmp_path):
    import os, stat
    from scripts.review1.font_normalize import normalize_docx
    d = Document(); d.add_paragraph("a"); p = tmp_path / "m.docx"; d.save(p)
    os.chmod(p, 0o644)
    normalize_docx(p)
    assert stat.S_IMODE(os.stat(p).st_mode) == 0o644

def test_dst_differs_from_src(tmp_path):
    from scripts.review1.font_normalize import normalize_docx, audit_docx
    d = Document(); d.add_paragraph("a").runs[0].font.color.rgb = RGBColor(1, 2, 3)
    src = tmp_path / "s.docx"; d.save(src)
    before = src.read_bytes(); dst = tmp_path / "d.docx"
    normalize_docx(src, dst)
    assert src.read_bytes() == before
    assert audit_docx(dst) == {"non_black": 0, "non_malgun": 0}
