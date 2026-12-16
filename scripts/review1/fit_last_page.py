#!/usr/bin/env python3
"""빈 쪽·거의 빈 쪽을 바로잡는다 (글자는 바꾸지 않는다).

Word로 PDF를 만들어 쪽마다 머리글·바닥글을 뺀 본문 줄을 센다.
  1. 마지막 쪽에 본문 글자가 없으면 개정 이력 표 끝의 빈 행을 하나씩 지우고 다시 확인한다(빈 행은 최소 1개).
     - 옛 양식: 문서 끝 '차수 | 개정일자 | …' 5칸 표
     - 새 양식(시안 C): 마지막 구역 첫 쪽의 '제·개정 이력' 표(no | 날짜 | 구분 | 주요 제·개정 내용 | 작성 | 검토 | 승인, 7칸)
  2. 본문이 3줄 이하인 쪽 바로 다음 쪽이 '앞에서 쪽 나눔' 문단으로 시작하면 그 쪽 나눔을 지운다
     (쪽마다 나눠 짠 문서에서 앞 쪽 끝이 표 한 줄만 넘어가 생기는 거의 빈 쪽 — INDEX 등).
  3. 하위 매뉴얼(구역) 마지막 쪽에 제정란 말고 본문이 1~2줄뿐이면 간격만 줄여 앞쪽으로 당겨 본다 —
     ① 제정란 바로 앞 빈 문단 높이를 6pt로 ② 그 구역 제·개정 이력 표 빈 행을 하나씩(최소 1행).
     그래도 안 당겨지면 원래대로 되돌리고 '못 당김'으로 알린다. 글자·조 내용은 건드리지 않는다.
  쪽 머리 표(새 양식 머리말)는 '담당부서' 칸 아래부터, 바닥글은 'www.meslap.com' 줄 위까지를 본문으로 본다.

사용: .venv/bin/python -m scripts.review1.fit_last_page <docx> [<docx> ...]
"""
import re, subprocess, sys, tempfile
from pathlib import Path
from docx import Document
from docx.oxml.ns import qn
from lxml import etree
from scripts.review1.word_pdf import convert

HEADER_FOOTER_MARKS = ("사랑과평안의교회", "기독교대한하나님의성회", "www.meslap.com", "도신로")
OLD_HEAD = ["차수", "개정일자"]
NEW_HEAD = ["no", "날짜", "구분", "주요 제·개정 내용", "작성", "검토", "승인"]
SHORT = 3
XH = "{http://www.w3.org/1999/xhtml}"


def page_count(pdf):
    out = subprocess.run(["pdfinfo", str(pdf)], capture_output=True, text=True).stdout
    return int(re.search(r"Pages:\s+(\d+)", out).group(1))


def body_lines(pdf, n):
    """n쪽의 본문 줄(머리글·바닥글 뺌)."""
    x = subprocess.run(["pdftotext", "-bbox-layout", "-f", str(n), "-l", str(n), str(pdf), "-"],
                       capture_output=True, text=True).stdout
    root = etree.fromstring(x.encode())
    words = [(float(w.get("yMin")), float(w.get("yMax")), w.text or "") for w in root.iter(XH + "word")]
    head = [ymax for ymin, ymax, t in words if t == "담당부서"]
    top = max(head) + 1 if head else None          # 새 양식: 쪽 머리 표 아래부터
    foot = [ymin for ymin, ymax, t in words if "www.meslap.com" in t]
    bottom = min(foot) - 1 if foot else None
    out = []   # (위쪽 y, 글자) — 표 칸마다 따로 잡힌 줄은 아래에서 같은 높이끼리 한 줄로 합친다
    for line in root.iter(XH + "line"):
        ws = [w for w in line.iter(XH + "word")]
        if not ws:
            continue
        y0, y1 = float(line.get("yMin")), float(line.get("yMax"))
        t = " ".join(w.text or "" for w in ws).strip()
        if top is not None and y0 < top:
            continue
        if bottom is not None and y1 > bottom:
            continue
        if top is None and any(m in t for m in HEADER_FOOTER_MARKS) and ("|" in t or len(t) < 40):
            continue  # 옛 양식 한 줄 머리글
        out.append((y0, t))
    rows = []
    for y0, t in sorted(out):
        if rows and abs(y0 - rows[-1][0]) < 3:
            rows[-1][1].append(t)
        else:
            rows.append([y0, [t]])
    texts = [" ".join(ts) for _, ts in rows]
    # 쪽마다 되풀이되는 이력표 머리행만 있는 쪽은 빈 쪽으로 본다
    return [t for t in texts if not (t.startswith("차수") or t.replace(" ", "").startswith("no날짜구분"))]


def last_page_empty(pdf):
    n = page_count(pdf)
    return n, not body_lines(pdf, n)


def _cells(row):
    return [c.text.strip() for c in row.cells]


def history_table(doc):
    """옛 양식: 문서 끝 5칸 이력표. 새 양식: 마지막 구역의 7칸 이력표(문서에서 마지막 것)."""
    found = None
    for t in doc.tables:
        head = _cells(t.rows[0])
        if head[:2] == OLD_HEAD or head == NEW_HEAD:
            found = t
    return found


def _norm(s):
    return re.sub(r"\s+", "", s)


def forced_breaks_after_short_pages(pdf, doc):
    """본문 3줄 이하인 쪽 다음 쪽 첫 줄이 '앞에서 쪽 나눔' 문단이면 그 문단들."""
    n = page_count(pdf)
    lines = {i: body_lines(pdf, i) for i in range(1, n + 1)}
    paras = [p for p in doc.paragraphs if p.paragraph_format.page_break_before and p.text.strip()]
    hits = []
    for i in range(1, n):
        if len(lines[i]) > SHORT or not lines[i + 1]:
            continue
        first = _norm(lines[i + 1][0])
        for p in paras:
            if first and _norm(p.text).startswith(first[:12]):
                hits.append((i, p))
                break
    return hits


SIGN_WORDS = ("제정함", "의결함", "선언함", "(인)", "년 __월", "시행일 20", "공동의회", "제직회", "_____")
TAIL = 2   # 구역 마지막 쪽에 제정란 말고 본문이 이 줄 수 이하이면 앞쪽으로 당겨 본다


def section_pages(pdf):
    """쪽마다 쪽 머리 표의 문서번호 → {문서번호: [쪽 번호…]} (문서 순서대로)."""
    out = {}
    for i in range(1, page_count(pdf) + 1):
        t = subprocess.run(["pdftotext", "-f", str(i), "-l", str(i), "-layout", str(pdf), "-"],
                           capture_output=True, text=True).stdout
        m = re.search(r"\b([A-Z]{3}-\d{3}|INDEX)\b", t)
        out.setdefault(m.group(1) if m else "?", []).append(i)
    return out


def short_tails(pdf):
    """제정란 말고 본문이 TAIL줄 이하인 구역 마지막 쪽: [(구역 순번, 문서번호, 본문 줄)]."""
    hits = []
    for k, (code, pages) in enumerate(section_pages(pdf).items()):
        lines = [l for l in body_lines(pdf, pages[-1]) if not any(w in l for w in SIGN_WORDS)]
        if len(pages) > 1 and len(lines) <= TAIL:
            hits.append((k, code, lines))
    return hits


def _sections(doc):
    """본문을 구역(하위 매뉴얼)별 요소 목록으로."""
    body = doc.element.body
    secs, cur = [], []
    for el in body:
        if el.tag == qn("w:sectPr"):
            continue
        cur.append(el)
        if el.tag == qn("w:p") and el.find(qn("w:pPr") + "/" + qn("w:sectPr")) is not None:
            secs.append(cur); cur = []
    if cur:
        secs.append(cur)
    return secs


def _tighten(doc, k, step):
    """k번째 구역을 간격만 줄인다. step 0: 제정란 바로 앞 빈 문단 높이 6pt. step 1~: 그 구역 이력표 빈 행 하나 지움(최소 1행)."""
    sec = _sections(doc)[k]
    if step == 0:
        changed = False
        for i, el in enumerate(sec):
            if el.tag == qn("w:tbl") and "(인)" in "".join(t.text or "" for t in el.iter(qn("w:t"))):
                j = i - 1
                while j >= 0 and sec[j].tag == qn("w:p") and not "".join(t.text or "" for t in sec[j].iter(qn("w:t"))).strip():
                    pf = docx_par(sec[j], doc).paragraph_format
                    from docx.shared import Pt
                    from docx.enum.text import WD_LINE_SPACING
                    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY; pf.line_spacing = Pt(6)
                    pf.space_before = Pt(0); pf.space_after = Pt(0)
                    changed = True; j -= 1
        return changed
    for el in sec:
        if el.tag == qn("w:tbl"):
            rows = el.findall(qn("w:tr"))
            head = ["".join(t.text or "" for t in tc.iter(qn("w:t"))).strip() for tc in rows[0].findall(qn("w:tc"))] if rows else []
            if head == NEW_HEAD:
                blanks = [r for r in rows[1:] if not "".join(t.text or "" for t in r.iter(qn("w:t"))).strip()]
                if len(blanks) <= 1:
                    return False
                el.remove(blanks[-1])
                return True
    return False


def docx_par(el, doc):
    from docx.text.paragraph import Paragraph
    return Paragraph(el, doc._body)


def pull_tails(docx, td):
    """구역 끝 쪽에 본문 1~2줄과 제정란만 남으면 간격만 줄여 앞쪽으로 당긴다. 안 되면 원래대로 되돌린다."""
    import shutil
    pulled, failed = [], []
    pdf = convert(docx, Path(td) / "t.pdf")
    for k, code, _ in short_tails(pdf):
        backup = Path(td) / "backup.docx"
        shutil.copy(docx, backup)
        before = len(section_pages(pdf).get(code, []))
        ok = False
        for step in range(0, 6):
            d = Document(docx)
            if not _tighten(d, k, step):
                if step:
                    break
                continue
            d.save(docx)
            pdf = convert(docx, Path(td) / "t.pdf")
            if len(section_pages(pdf).get(code, [])) < before:
                ok = True
                break
        if ok:
            pulled.append(code)
        else:
            shutil.copy(backup, docx)
            pdf = convert(docx, Path(td) / "t.pdf")
            failed.append(code)
    return pulled, failed


def fit(docx, tails=True):
    docx = Path(docx)
    removed = merged = 0
    pulled, failed = [], []
    with tempfile.TemporaryDirectory() as td:
        for _ in range(12):
            pdf = convert(docx, Path(td) / "x.pdf")
            pages, empty = last_page_empty(pdf)
            d = Document(docx)
            if empty:
                t = history_table(d)
                blanks = [r for r in t.rows[1:] if all(not c.text.strip() for c in r.cells)] if t else []
                if len(blanks) <= 1:
                    break  # 더 줄일 수 없음 — 보고만
                tr = blanks[-1]._tr
                tr.getparent().remove(tr)
                d.save(docx)
                removed += 1
                continue
            hits = forced_breaks_after_short_pages(pdf, d)
            if not hits:
                break
            _, p = hits[0]
            p.paragraph_format.page_break_before = None
            d.save(docx)
            merged += 1
        if tails:
            pulled, failed = pull_tails(docx, td)
        pages = page_count(convert(docx, Path(td) / "x.pdf"))
    return pages, removed, merged, pulled, failed


if __name__ == "__main__":
    for f in sys.argv[1:]:
        pages, removed, merged, pulled, failed = fit(f)
        extra = (f", 끝쪽 당김 {','.join(pulled)}" if pulled else "") + (f", 못 당김 {','.join(failed)}" if failed else "")
        print(f"{Path(f).name}: {pages}쪽, 빈 행 {removed}개 줄임, 거의 빈 쪽 앞 쪽 나눔 {merged}개 지움{extra}")
