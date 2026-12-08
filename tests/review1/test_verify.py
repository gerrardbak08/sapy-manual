# tests/review1/test_verify.py
from docx import Document
from scripts.review1.verify_manual import check

def _doc(tmp_path, lines, name="v.docx"):
    d = Document()
    for t in lines: d.add_paragraph(t)
    p = tmp_path / name; d.save(p); return p

def test_clean_doc_passes(tmp_path):
    r = check(_doc(tmp_path, ["제 1 장  총칙", "제 1 조 (목적)", "제 2 조 (정의)",
                              "제 2 장  운영", "제 3 조 (계수)", "제 1 장  감사", "제 1 조 (목적)"]))
    assert r["articles"] == 4 and r["sections"] == 2 and r["numbering_errors"] == []

def test_numbering_gap_found(tmp_path):
    r = check(_doc(tmp_path, ["제 1 장  총칙", "제 1 조 (목적)", "제 3 조 (계수)"]))
    assert r["numbering_errors"] == ["1번째 하위 매뉴얼: 제1조 다음 제3조"]

def test_emoji_english_stub(tmp_path):
    r = check(_doc(tmp_path, ["제 1 장  총칙 Overview", "제 1 조 (목적)", "📖 말씀", "☐ 확인 ✓ ※", "작성 예정"]))
    assert r["emoji"] == ["📖 말씀"]
    assert r["english_heading"] == ["제 1 장  총칙 Overview"]
    assert r["stub"] == ["작성 예정"]

def test_allowed_english_ok(tmp_path):
    r = check(_doc(tmp_path, ["제 1 장  JESUSON 회계 프로그램", "제 1 조 (CCLI 저작권)"]))
    assert r["english_heading"] == []

def test_cross_reference_not_heading(tmp_path):
    r = check(_doc(tmp_path, ["제 1 장  총칙", "제 1 조 (목적)", "제 2 조에 따라 집행한다.",
                              "제 3 조의 2", "제 1 장에 따라 운영한다.", "제 2 조 (정의)"]))
    assert r["articles"] == 2 and r["sections"] == 1 and r["numbering_errors"] == []

def test_table_cell_not_heading(tmp_path):
    d = Document()
    d.add_paragraph("제 1 장  총칙"); d.add_paragraph("제 1 조 (목적)")
    t = d.add_table(rows=1, cols=1); t.cell(0, 0).text = "제 9 조 (표 안)"
    p = tmp_path / "t.docx"; d.save(p)
    r = check(p)
    assert r["articles"] == 1 and r["numbering_errors"] == []

def test_stub_narrow(tmp_path):
    r = check(_doc(tmp_path, ["결산서 제출 예정일은 3월 말이다.", "(작성 예정)", "- 제출 예정 -"]))
    assert r["stub"] == ["(작성 예정)", "- 제출 예정 -"]

def test_buchik_restarts_and_not_counted(tmp_path):
    r = check(_doc(tmp_path, ["제 1 장  총칙", "제 1 조 (목적)", "제 2 조 (정의)", "부  칙",
                              "제 1 조 (시행일)  이 규정은 의결한 날부터 시행한다.", "제 2 조 (경과 규정)  기존 관행은 계속한다."]))
    assert r["articles"] == 2 and r["numbering_errors"] == []

def test_buchik_gap_still_found(tmp_path):
    r = check(_doc(tmp_path, ["제 1 장  총칙", "제 1 조 (목적)", "부 칙", "제 2 조 (시행일)  시행한다."]))
    assert r["numbering_errors"] == ["1번째 하위 매뉴얼: 제0조 다음 제2조"]
