"""새 양식(시안 C) 변환기 시험 — 결과는 임시 폴더에 쓴다.

DB/ 는 이미 새 양식으로 바뀌었으므로(2026-12-16) 옛 양식 입력은 커밋 593085e(변환 전 마지막 커밋)의
DB/*.docx 를 `git show` 로 임시 폴더(DB/<부서>/<파일> 구조 그대로)에 꺼내 쓴다. git·커밋이 없으면 건너뛴다.
"""
import subprocess, zipfile
from pathlib import Path
import pytest
from docx import Document
from lxml import etree
from scripts.review1.apply_sian_c import (Template, convert, check_text, strip_leading_text, TEMPLATE,
                                          TOC_STYLE_NAME, HIST_HEAD, AlreadyNewFormat, split_text, expected_texts,
                                          parent_items, parent_lines, line_text)
from scripts.review1.verify_manual import check, problems

ROOT = Path(__file__).resolve().parents[2]
OLD_COMMIT = "593085e"   # 옛 양식 24개가 마지막으로 커밋된 곳
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def _git(*args):
    return subprocess.run(["git", "-C", str(ROOT), *args], capture_output=True, check=True).stdout


def _old_names():
    try:
        out = _git("ls-tree", "-r", "-z", "--name-only", OLD_COMMIT, "DB/")
    except (subprocess.CalledProcessError, FileNotFoundError):
        return []
    names = [n.decode() for n in out.split(b"\0") if n]
    return sorted(n for n in names if n.endswith(".docx") and n.count("/") == 2
                  and "backup" not in n and ".bak" not in n)


OLD_NAMES = _old_names()
OPS_NAME = "DB/운영부/OPS_운영부매뉴얼_201-203_사랑과평안의교회.docx"


@pytest.fixture(scope="module")
def old_db(tmp_path_factory):
    """옛 양식 DB 사본(임시 폴더)."""
    if not OLD_NAMES:
        pytest.skip(f"git 커밋 {OLD_COMMIT} 의 옛 양식 문서를 꺼낼 수 없음")
    base = tmp_path_factory.mktemp("old")
    for n in OLD_NAMES:
        f = base / n
        f.parent.mkdir(parents=True, exist_ok=True)
        f.write_bytes(_git("show", f"{OLD_COMMIT}:{n}"))
    return base


def q(n):
    return f"{{{W}}}{n}"


def txt(el):
    return "".join(t.text or "" for t in el.iter(q("t")))


@pytest.fixture(scope="module")
def tpl():
    return Template()


@pytest.mark.parametrize("s, want", [
    ("■ 운영부 제출 업무 총괄", "운영부 제출 업무 총괄"),
    ("✓  성령 침례를 체험한 자", "성령 침례를 체험한 자"),
    ("※ 결혼 축의금은 20만 원으로 한다.", "결혼 축의금은 20만 원으로 한다."),
    ("• CPO-002 교회 정관", "CPO-002 교회 정관"),
    ("· 악보 구매비 연간 1,000,000원· 세미나", "악보 구매비 연간 1,000,000원· 세미나"),
    ("→ 제직회 승인", "제직회 승인"),                  # 본문 문단 맨 앞 → 는 뗀다(표 칸 안은 아래 시험)
    ("연간 예산 총괄(※ 예산 책정은 예산위원이 한다)", "연간 예산 총괄(예산 책정은 예산위원이 한다)"),
    ("· 의상 관리비 연간 100,000원\n· 성가대 세미나", "의상 관리비 연간 100,000원\n성가대 세미나"),  # 줄바꿈 뒤도
    ("【 관련 규정 참조 】", "관련 규정 참조"),
    ("【 Tier 1 】  최상위 문서", "Tier 1  최상위 문서"),
    ("부서장 → 담임목사", "부서장 → 담임목사"),       # 문장 중간 → 는 그대로
    ("☐  오후 3시 마감", "☐  오후 3시 마감"),          # 체크박스 그대로
    ("① 운영부는", "① 운영부는"),
    ("1. 부서", "1. 부서"),
    ("—", "—"),
])
def test_strip_leading(s, want):
    assert strip_leading_text(s) == want


def test_arrow_kept_in_cells():
    assert strip_leading_text("→ 교인 서약 및 등록", arrow=False) == "→ 교인 서약 및 등록"


def test_lists_become_numbered():
    """✓ • · 가 두 줄 이상이면 '1. 2.' 번호, 한 문단 안 '• … • …'와 줄바꿈 뒤 '· …'는 문단으로 나눈다."""
    assert split_text("• 가를 확인하세요. • 나를 조정하세요. • 다") == ["• 가를 확인하세요.", "• 나를 조정하세요.", "• 다"]
    assert split_text("· 의상 100,000원\n· 세미나 1,000,000원 ") == ["· 의상 100,000원", "· 세미나 1,000,000원 "]
    got = expected_texts([("c", "항존직 공통 자격 요건", False), ("c", "✓  성령 침례를 체험한 자", False),
                          ("c", "✓  주일 공예배에 참석하는 자", False), ("d", "• 하나뿐인 항목", False)])
    assert got == ["항존직 공통 자격 요건", "1. 성령 침례를 체험한 자", "2. 주일 공예배에 참석하는 자", "하나뿐인 항목"]


def test_parent_items_dedupe_and_two_lines():
    items = parent_items("CPO-001 교회 헌법 제10조  /  WOR-201  /  WOR-201 주일예배 운영 매뉴얼  /  WOR-202 특별예배 매뉴얼", "CHO")
    assert sum(1 for x in items if x.startswith("WOR-201")) == 1 and len(parent_lines(items)) <= 2
    assert parent_items("CPO-002 교회정관 · ADM-101 재정관리규정 제26~28조", "ADM-103") == \
        ["CPO-002 교회정관", "ADM-101 재정관리규정 제26~28조"]
    assert parent_items("WOR-201/202/203  /  ADM-102  /  CPO-001 제10조", "BRD") == ["WOR-201/202/203", "ADM-102", "CPO-001 제10조"]
    assert parent_items("", "CPO-001") == ["—"]


@pytest.mark.parametrize("name", OLD_NAMES, ids=lambda n: Path(n).name.split("_")[0] + ("_초안" if "개정안" in n else ""))
def test_convert_keeps_body_text_and_articles(name, old_db, tmp_path, tpl):
    src = old_db / name
    dst = tmp_path / src.name
    convert(src, dst, tpl)
    ok, msg = check_text(src, dst)
    assert ok, msg
    r, base = check(dst), check(src)
    assert r["new_format"] and not r["lead"]
    assert problems(r, base["articles"]) == []


def test_ops_matches_sian(old_db, tmp_path, tpl):
    """OPS 변환 결과의 쪽 머리 표·이력표·목차가 승인된 시안 C와 같다(쪽 번호 필드만 SECTIONPAGES로 다름)."""
    OPS = old_db / OPS_NAME
    dst = tmp_path / OPS.name
    convert(OPS, dst, tpl)
    a, b = zipfile.ZipFile(TEMPLATE), zipfile.ZipFile(dst)
    def items(cell_text):   # 상위문서는 구분자·줄바꿈을 ' / ' 하나로 맞춘 항목으로 견준다
        return [x.strip() for x in cell_text.replace("\n", " ").split("/") if x.strip()]
    for h in ("header1.xml", "header2.xml", "header3.xml"):
        cells = []
        for z in (a, b):
            root = etree.fromstring(z.read("word/" + h))
            cells.append([[line_text(p) for p in [tc.find(q("p"))]][0] for tr in root.iter(q("tr")) for tc in tr.findall(q("tc"))])
        sian, ours = cells
        assert items(sian[7]) == items(ours[7])               # 상위문서 칸(2행 4열)
        assert [c for i, c in enumerate(sian) if i not in (7, 15)] == [c for i, c in enumerate(ours) if i not in (7, 15)]
        assert b"SECTIONPAGES" in b.read("word/" + h)

    def parts(z):
        body = etree.fromstring(z.read("word/document.xml")).find(q("body"))
        st = etree.fromstring(z.read("word/styles.xml"))
        toc_ids = {s.get(q("styleId")) for s in st.iter(q("style")) if s.find(q("name")).get(q("val")) == TOC_STYLE_NAME}
        toc = [txt(p) for p in body.iter(q("p")) if p.find(q("pPr") + "/" + q("pStyle")) is not None
               and p.find(q("pPr") + "/" + q("pStyle")).get(q("val")) in toc_ids]
        hist = [[txt(tc) for tc in tr.findall(q("tc"))] for t in body.findall(q("tbl"))
                if [txt(tc) for tc in t.find(q("tr")).findall(q("tc"))] == HIST_HEAD for tr in t.findall(q("tr"))]
        sects = len(body.findall(".//" + q("sectPr")))
        return toc, hist, sects
    assert parts(a) == parts(b)


def test_verify_flags_leftover_symbol_in_new_format(tmp_path):
    d = Document()
    st = d.styles.add_style("목차 줄", 1)
    p = d.add_paragraph("제 1 장  총칙"); p.style = st
    d.add_paragraph("제 1 장  총칙"); d.add_paragraph("제 1 조 (목적)"); d.add_paragraph("■ 남은 말머리")
    f = tmp_path / "n.docx"; d.save(f)
    r = check(f)
    assert r["new_format"] and r["lead"] == ["■ 남은 말머리"] and r["articles"] == 1
    assert "말머리 기호 1" in problems(r)


def test_refuses_new_format_input(old_db, tmp_path, tpl):
    """이미 새 양식인 문서(변환 결과·지금의 DB)는 다시 바꾸지 않고 멈춘다. 입력=출력도 멈춘다."""
    src = old_db / OPS_NAME
    once = tmp_path / "once" / src.name
    convert(src, once, tpl)
    with pytest.raises(AlreadyNewFormat):
        convert(once, tmp_path / "twice.docx", tpl)
    assert not (tmp_path / "twice.docx").exists()
    with pytest.raises(ValueError):
        convert(src, src, tpl)
    cur = ROOT / OPS_NAME
    if cur.exists():
        with pytest.raises(AlreadyNewFormat):
            convert(cur, tmp_path / "db.docx", tpl)


@pytest.mark.parametrize("name, writer", [
    ("DB/재정부/ADM-101_재정관리규정_사랑과평안의교회.docx", "재정부장"),
    ("DB/공통규정/CPO-103_교인등록이명규정_사랑과평안의교회.docx", "새가족부장"),
    ("DB/공통규정/CPO-102_직분자임면규정_사랑과평안의교회.docx", "당회"),
    ("DB/예배부/WOR_예배부매뉴얼_201-203_사랑과평안의교회.docx", "예배부장"),
    ("DB/성가대/CHO_성가대매뉴얼_201-203_사랑과평안의교회.docx", "성가대 대장"),
])
def test_history_writer_is_department_head(name, writer, old_db, tmp_path, tpl):
    """이력표 작성 칸: 옛 '문서사역'·빈 칸 → 해당 부서장 직함(2026-12-16 결정)."""
    dst = tmp_path / Path(name).name
    convert(old_db / name, dst, tpl)
    body = etree.fromstring(zipfile.ZipFile(dst).read("word/document.xml")).find(q("body"))
    t = next(t for t in body.findall(q("tbl")) if [txt(tc) for tc in t.find(q("tr")).findall(q("tc"))] == HIST_HEAD)
    writers = [txt(tr.findall(q("tc"))[4]) for tr in t.findall(q("tr"))[1:] if txt(tr).strip()]
    assert writers and all(w == writer for w in writers), writers
