#!/usr/bin/env python3
# scripts/review1/verify_manual.py
"""매뉴얼 한 개를 검사해 한 줄 결과를 낸다.

사용: .venv/bin/python -m scripts.review1.verify_manual <docx> [--base <원본docx>] [--moved N]  (저장소 맨 위 폴더에서)

새 양식(시안 C — '목차 줄' 스타일이 있는 문서)은 목차 줄을 세지 않고, 문단·셀 맨 앞 말머리 기호
(■ ✓ ※ • · 【, 본문 문단의 →)가 남아 있으면 문제로 본다(표 칸 안 → 는 흐름 표시라 괜찮다).
옛 양식은 말머리 기호를 문제로 보지 않는다.
"""
import re, sys, zipfile
from lxml import etree
from scripts.review1.font_normalize import audit_docx

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
ALLOWED_EN = {"CCTV", "JESUSON", "CCLI", "PPT", "Tier", "www", "meslap", "com", "PDF", "USB", "CCM", "OHP"}
CODE = re.compile(r"\b[A-Z]{2,4}-F?\d{2,3}\b")
EMOJI = re.compile("[\U0001F000-\U0001FAFF\u2600-\u27BF\u2B50\u2B55\uFE0F]")
KEEP_SYMBOLS = set("☐✓※→■①②③④⑤⑥⑦⑧⑨⑩")

LEAD = re.compile(r"^\s*[■✓※•·→【]")   # 새 양식에서 떼어 낸 말머리 기호(본문 문단 맨 앞)
LEAD_CELL = re.compile(r"^\s*[■✓※•·【]")  # 표 칸 안 → 는 흐름 표시라 남긴다
TOC_STYLE_NAME, TOC_STYLE_IDS = "목차 줄", {"TocLine", "ad"}


def _toc_ids(z):
    """목차 줄 스타일 id: 이름 '목차 줄'인 스타일 + TocLine·ad(시안 C를 Word로 저장한 id)."""
    ids = set(TOC_STYLE_IDS)
    try:
        st = etree.fromstring(z.read("word/styles.xml"))
    except KeyError:
        return ids
    for s in st.iter(f"{{{W}}}style"):
        n = s.find(f"{{{W}}}name")
        if n is not None and n.get(f"{{{W}}}val") == TOC_STYLE_NAME:
            ids.add(s.get(f"{{{W}}}styleId"))
    return ids


def _style(p):
    ps = p.find(f"{{{W}}}pPr/{{{W}}}pStyle")
    return ps.get(f"{{{W}}}val") if ps is not None else None


def _lines(path, with_toc_flag=False):
    with zipfile.ZipFile(path) as z:
        root = etree.fromstring(z.read("word/document.xml"))
        toc_ids = _toc_ids(z)
    out = []
    in_toc = False  # 옛 양식: '목차' 제목 뒤 ~ 쪽 나눔(pageBreakBefore)이 있는 본문 첫 문단 전까지는 목차 줄이라 세지 않는다
    new_toc = False
    for p in root.iter(f"{{{W}}}p"):   # 줄바꿈 금지 하이픈(w:noBreakHyphen)은 '-'로 읽는다
        t = "".join((x.text or "") if x.tag == f"{{{W}}}t" else "-"
                    for x in p.iter(f"{{{W}}}t", f"{{{W}}}noBreakHyphen")).strip()
        in_tc0 = any(a.tag == f"{{{W}}}tc" for a in p.iterancestors())
        if _style(p) in toc_ids:
            new_toc = True
            continue  # 새 양식의 목차 줄(스타일 '목차 줄')
        if not in_tc0:
            if re.sub(r"\s+", "", t) == "목차":
                nxt = p.getnext()
                in_toc = not (nxt is not None and _style(nxt) in toc_ids)
                continue
            if in_toc:
                if p.find(f"{{{W}}}pPr/{{{W}}}pageBreakBefore") is not None or p.find(f"{{{W}}}pPr/{{{W}}}sectPr") is not None:
                    in_toc = False
                else:
                    continue
        if t:
            in_tc = any(a.tag == f"{{{W}}}tc" for a in p.iterancestors())
            out.append((t, in_tc))
    return (out, root, new_toc) if with_toc_flag else (out, root)

def _cell_gaps(root):
    gaps = 0
    for tbl in root.iter(f"{{{W}}}tbl"):
        cols = len(tbl.findall(f"{{{W}}}tblGrid/{{{W}}}gridCol"))
        for tr in tbl.findall(f"{{{W}}}tr"):
            span = 0
            for tc in tr.findall(f"{{{W}}}tc"):
                g = tc.find(f"{{{W}}}tcPr/{{{W}}}gridSpan")
                span += int(g.get(f"{{{W}}}val")) if g is not None else 1
            if cols and span != cols:
                gaps += 1
    return gaps

def check(path):
    lines, root, new_format = _lines(path, with_toc_flag=True)
    sec, last_ch, last_ar, articles, errors = 0, 0, 0, 0, []
    emoji, eng, stub, lead = [], [], [], []
    buchik = False  # 부칙은 제1조부터 따로 센다(DESIGN.md §6) — 본문 조 수에는 넣지 않는다
    for t, in_tc in lines:
        if not in_tc and re.match(r"^부\s*칙$", t):
            buchik = True; last_ar = 0
            continue
        ch = None if in_tc else re.match(r"^제\s*(\d+)\s*장(\s|$)", t)
        ar = None if in_tc else re.match(r"^제\s*(\d+)\s*조\s*[(（]", t)
        if ch:
            n = int(ch.group(1))
            if n == 1:
                sec += 1; last_ch = 0; last_ar = 0; buchik = False
            if n != last_ch + 1:
                errors.append(f"{sec}번째 하위 매뉴얼: 제{last_ch}장 다음 제{n}장")
            last_ch = n
        if ar:
            n = int(ar.group(1)); articles += 0 if buchik else 1
            if n != last_ar + 1:
                errors.append(f"{sec}번째 하위 매뉴얼: 제{last_ar}조 다음 제{n}조")
            last_ar = n
        if any(ch_ not in KEEP_SYMBOLS for ch_ in EMOJI.findall(t)):
            emoji.append(t)
        if ch or ar:
            words = re.findall(r"[A-Za-z]{3,}", CODE.sub("", t))
            if any(w not in ALLOWED_EN for w in words):
                eng.append(t)
        core = re.sub(r"[\s()\[\]「」（）\-·.,]", "", t)
        if len(core) < 30 and re.search(r"(작성|제출)예정(입니다)?$", core):
            stub.append(t)
        if (LEAD_CELL if in_tc else LEAD).match(t):
            lead.append(t)
    a = audit_docx(path)
    return {"articles": articles, "sections": sec, "numbering_errors": errors,
            "non_black": a["non_black"], "non_malgun": a["non_malgun"],
            "emoji": emoji, "english_heading": eng, "stub": stub, "cell_gaps": _cell_gaps(root),
            "new_format": new_format, "lead": lead}

def problems(r, base_articles=None, moved=0):
    p = []
    if r["numbering_errors"]: p.append(f"번호 {len(r['numbering_errors'])}")
    if r["non_black"]: p.append(f"검정 아님 {r['non_black']}")
    if r["non_malgun"]: p.append(f"맑은고딕 아님 {r['non_malgun']}")
    for k, name in (("emoji", "이모티콘"), ("english_heading", "영문병기"), ("stub", "스텁")):
        if r[k]: p.append(f"{name} {len(r[k])}")
    if r["cell_gaps"]: p.append(f"셀 결손 {r['cell_gaps']}")
    if r.get("new_format") and r.get("lead"): p.append(f"말머리 기호 {len(r['lead'])}")  # 새 양식(시안 C)에서만 문제
    if base_articles is not None and r["articles"] + moved < base_articles:
        p.append(f"조 소실 {base_articles - r['articles'] - moved}")
    return p

def line(code, r, base_articles=None, moved=0):
    p = problems(r, base_articles, moved)
    base = f" (원본 {base_articles} · 이동 {moved})" if base_articles is not None else ""
    return f"{code}: 조 {r['articles']}{base} · " + ("통과" if not p else "문제 — " + ", ".join(p))

if __name__ == "__main__":
    import argparse, pathlib
    ap = argparse.ArgumentParser(); ap.add_argument("docx"); ap.add_argument("--base"); ap.add_argument("--moved", type=int, default=0)
    a = ap.parse_args()
    r = check(a.docx)
    b = check(a.base)["articles"] if a.base else None
    print(line(pathlib.Path(a.docx).name.split("_")[0], r, b, a.moved))
    for k in ("numbering_errors", "emoji", "english_heading", "stub") + (("lead",) if r["new_format"] else ()):
        for x in r[k]:
            print(f"  [{k}] {x}")
    sys.exit(1 if problems(r, b, a.moved) else 0)
