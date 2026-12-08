from docx import Document
from scripts.review1.extract_submission import comments, doc_lines, render_report

def _make(tmp_path, name, lines, comment_on=None, note=None):
    d = Document()
    for t in lines:
        p = d.add_paragraph(t)
        if comment_on and t == comment_on:
            d.add_comment(p.runs, text=note, author="검토자")
    path = tmp_path / name
    d.save(path)
    return path

def test_comments_returns_anchor_and_body(tmp_path):
    p = _make(tmp_path, "s.docx", ["제 1 조 (목적)", "당일 입금한다."],
              comment_on="당일 입금한다.", note="삭제 요망")
    cs = comments(p)
    assert len(cs) == 1
    assert cs[0]["anchor"] == "당일 입금한다."
    assert cs[0]["comment"] == "삭제 요망"
    assert cs[0]["no"] == 1

def test_doc_lines_skips_blank(tmp_path):
    p = _make(tmp_path, "b.docx", ["가", "", "나"])
    assert doc_lines(p) == ["가", "나"]

def test_report_has_comment_table_and_diff(tmp_path):
    s = _make(tmp_path, "s.docx", ["제 1 조 (목적)", "분기 보고한다."],
              comment_on="분기 보고한다.", note="분기로 수정")
    b = _make(tmp_path, "b.docx", ["제 1 조 (목적)", "월별 보고한다."])
    md = render_report(s, b)
    assert "| 1 |" in md and "분기로 수정" in md
    assert "-월별 보고한다." in md and "+분기 보고한다." in md
