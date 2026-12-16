#!/usr/bin/env python3
"""쪽 배치 정리 (글자·내용은 바꾸지 않는다).

1. 장·조 제목(■ 없는 새 양식 포함), 표 바로 앞 짧은 제목 → '다음 문단과 함께'(사이 빈 문단 포함)
   — 새 양식(시안 C)의 목차 줄(스타일 '목차 줄')은 제목으로 보지 않는다
2. 데이터 표 첫 행 → '제목 행 반복' + 다음 행과 함께
3. 제정란(… 제정함 ~ (인)) → 한 덩어리로 묶음(표로 된 제정란은 행 나눔 금지)
4. 빈 문단 + 쪽 나눔만 있는 문단 → 지우고 다음 문단에 '앞에서 쪽 나눔'(쪽이 꽉 찼을 때 빈 쪽이 생기는 것 방지)
5. 표 격자색 C0D4EC → B0C8E0 (DESIGN.md §3)
6. '업무명 | 주기 | 예산' 업무 총괄표 열 너비 → 업무명을 넓게
7. 외톨이 줄 방지(기본 문단 설정) · 8. 쪽 나눔을 표지 위 빈 문단에 · 9. 250자 이하 문단은 한 쪽에

사용: .venv/bin/python -m scripts.review1.layout_fix <docx> [<docx> ...]
"""
import re, sys
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

# 장·조 제목(새 양식은 ■ 없이). '제 N 조의M (…)', 부칙·별표·전문·머리말, '○○ 제출 업무 총괄', 제·개정 이력·목차 제목도.
HEAD = re.compile(r"^(제\s*\d+\s*장(\s|$)|제\s*\d+\s*조(의\s*\d+)?\s*[(（]|■|부\s*칙$|별\s*표(\s|$)|전\s*문$|머\s*리\s*말$"
                  r"|.{1,20}\s제출 업무 총괄$|제·개정 이력$|목\s*차$)")
SIGN = r"(제정|개정)(·의결)?함|선언함"   # 제정란('위 매뉴얼을 제정함', '위 … 강령을 선언함')
TOC_STYLES = {"TocLine", "ad"}            # 새 양식 목차 줄(스타일 이름 '목차 줄') — 제목으로 보지 않는다
TR_AFTER = {qn(t) for t in ("w:tblCellSpacing", "w:jc", "w:hidden", "w:ins", "w:del", "w:trPrChange")}
SUMMARY_W = (5069, 2000, 2000)


def _txt(el):
    return "".join(t.text or "" for t in el.iter(qn("w:t"))).strip()


def _has(el, tag):
    return el.find(".//" + qn(tag)) is not None


def _tr_flag(tr, tag, before=TR_AFTER):
    trPr = tr.find(qn("w:trPr"))
    if trPr is None:
        trPr = OxmlElement("w:trPr")
        tr.insert(1 if tr.find(qn("w:tblPrEx")) is not None else 0, trPr)
    if trPr.find(qn(tag)) is not None:
        return
    el = OxmlElement(tag)
    for i, ch in enumerate(trPr):
        if ch.tag in before:
            trPr.insert(i, el)
            return
    trPr.append(el)


def _keep(p_el, parent):
    Paragraph(p_el, parent).paragraph_format.keep_with_next = True


def _is_plain_empty(el):
    return el.tag == qn("w:p") and not _txt(el) and not _has(el, "w:sectPr") and not _has(el, "w:drawing") \
        and not _has(el, "w:pict") and not _has(el, "w:br")


def _toc_ids(d):
    ids = set(TOC_STYLES)
    for st in d.styles.element.iter(qn("w:style")):
        nm = st.find(qn("w:name"))
        if nm is not None and nm.get(qn("w:val")) == "목차 줄":
            ids.add(st.get(qn("w:styleId")))
    return ids


def _is_toc(el, ids):
    ps = el.find(qn("w:pPr") + "/" + qn("w:pStyle")) if el.tag == qn("w:p") else None
    return ps is not None and ps.get(qn("w:val")) in ids


def fix(path):
    d = Document(path)
    body = d.element.body
    toc = _toc_ids(d)
    n = dict(head=0, tblhead=0, sign=0, pagebr=0, color=0, width=0)

    # 4. 쪽 나눔 문단 → 다음 문단의 '앞에서 쪽 나눔'
    for p in list(body.iter(qn("w:p"))):
        if p.getparent() is not body or _txt(p) or _has(p, "w:sectPr") or _has(p, "w:drawing"):
            continue
        brs = [b for b in p.iter(qn("w:br")) if b.get(qn("w:type")) == "page"]
        if not brs:
            continue
        nxt = p.getnext()  # 바로 다음 문단(빈 문단이어도) — 표지 위 여백 문단을 지키기 위해
        if nxt is None or nxt.tag != qn("w:p"):
            continue
        prev = p.getprevious()
        while prev is not None and _is_plain_empty(prev):
            pp = prev.getprevious(); body.remove(prev); prev = pp
        body.remove(p)
        Paragraph(nxt, d._body).paragraph_format.page_break_before = True
        n["pagebr"] += 1

    # 7. 외톨이 줄 방지(기본 문단 스타일)
    st = d.styles.element
    dd = st.find(qn("w:docDefaults"))
    if dd is None:
        dd = OxmlElement("w:docDefaults"); st.insert(0, dd)
    ppd = dd.find(qn("w:pPrDefault"))
    if ppd is None:
        ppd = OxmlElement("w:pPrDefault"); dd.append(ppd)
    ppr = ppd.find(qn("w:pPr"))
    if ppr is None:
        ppr = OxmlElement("w:pPr"); ppd.append(ppr)
    ppr.get_or_add_widowControl().val = True
    for wc in body.iter(qn("w:widowControl")):  # 문단에서 꺼 둔 것도 켬
        if wc.get(qn("w:val")) in ("0", "false", "off"):
            wc.set(qn("w:val"), "1")
    # 8. 이전 실행에서 '앞에서 쪽 나눔'이 빈 문단 뒤 문단에 걸린 경우 → 그 빈 문단들의 첫 문단으로 옮김
    for p in list(body.iterchildren(qn("w:p"))):
        if not _txt(p) or not Paragraph(p, d._body).paragraph_format.page_break_before:
            continue
        first, prev = None, p.getprevious()
        while prev is not None and _is_plain_empty(prev):
            first, prev = prev, prev.getprevious()
        if first is not None:
            Paragraph(p, d._body).paragraph_format.page_break_before = None
            Paragraph(first, d._body).paragraph_format.page_break_before = True
            n["pagebr"] += 1

    # 9. 짧은 본문 문단(250자 이하)은 한 쪽에 — 한두 음절만 다음 쪽으로 넘어가는 것 방지
    for p in body.iterchildren(qn("w:p")):
        t = _txt(p)
        if t and len(t) <= 250:
            Paragraph(p, d._body).paragraph_format.keep_together = True

    els = list(body)
    # 1. 제목 · 표 앞 짧은 제목
    for i, el in enumerate(els):
        if el.tag != qn("w:p") or _is_toc(el, toc):
            continue
        t = _txt(el)
        j = i + 1
        while j < len(els) and _is_plain_empty(els[j]):
            j += 1
        nxt_tbl = j < len(els) and els[j].tag == qn("w:tbl")
        if (t and HEAD.match(t)) or (t and nxt_tbl and (len(t) <= 40 or t.startswith("※")) and not (t.endswith("다.") and not t.startswith("※"))):
            _keep(el, d._body)
            for k in range(i + 1, j):
                _keep(els[k], d._body)
            n["head"] += 1

    # 3. 제정란 (문단형)
    def _carry(i):  # 제정란 앞 마지막 본문 문단을 함께 끌고 간다
        k = i - 1
        while k >= 0 and _is_plain_empty(els[k]):
            _keep(els[k], d._body); k -= 1
        if k >= 0 and els[k].tag == qn("w:p"):
            _keep(els[k], d._body)
        elif k >= 0 and els[k].tag == qn("w:tbl"):  # 체크리스트 표 등: 마지막 행을 제정란과 함께
            last = els[k].findall(qn("w:tr"))[-1]
            _tr_flag(last, "w:cantSplit", TR_AFTER | {qn("w:trHeight"), qn("w:tblHeader")})
            for p in last.iter(qn("w:p")):
                _keep(p, d._body)

    for i, el in enumerate(els):
        if el.tag == qn("w:tbl") and re.search(SIGN, _txt(el)) and "(인)" in _txt(el):
            _carry(i)
        if el.tag == qn("w:p") and re.search(SIGN, _txt(el)):
            _carry(i)
            k = i
            while k < len(els) and els[k].tag == qn("w:p") and "(인)" not in _txt(els[k]):
                _keep(els[k], d._body)
                k += 1
            n["sign"] += 1

    for tbl in body.iter(qn("w:tbl")):
        rows = tbl.findall(qn("w:tr"))
        text = _txt(tbl)
        # 3. 제정란 (표형)
        if re.search(SIGN, text) and "(인)" in text:
            for r_i, tr in enumerate(rows):
                _tr_flag(tr, "w:cantSplit", TR_AFTER | {qn("w:trHeight"), qn("w:tblHeader")})
                if r_i < len(rows) - 1:
                    for p in tr.iter(qn("w:p")):
                        _keep(p, d._body)
            n["sign"] += 1
            continue
        # 2. 데이터 표 첫 행
        if len(rows) >= 3:
            _tr_flag(rows[0], "w:tblHeader")
            for p in rows[0].iter(qn("w:p")):
                _keep(p, d._body)
            n["tblhead"] += 1
        # 6. 업무 총괄표 너비
        head = [_txt(tc) for tc in rows[0].findall(qn("w:tc"))] if rows else []
        if head == ["업무명", "주기", "예산"]:
            for gc, w in zip(tbl.find(qn("w:tblGrid")).findall(qn("w:gridCol")), SUMMARY_W):
                gc.set(qn("w:w"), str(w))
            for tr in rows:
                for tc, w in zip(tr.findall(qn("w:tc")), SUMMARY_W):
                    tcW = tc.find(qn("w:tcPr") + "/" + qn("w:tcW"))
                    if tcW is not None:
                        tcW.set(qn("w:w"), str(w)); tcW.set(qn("w:type"), "dxa")
            n["width"] += 1

    # 5. 격자색
    for el in body.iter():
        if el.get(qn("w:color"), "").upper() == "C0D4EC" and el.getparent() is not None \
                and el.getparent().tag in (qn("w:tblBorders"), qn("w:tcBorders"), qn("w:pBdr")):
            el.set(qn("w:color"), "B0C8E0"); n["color"] += 1

    d.save(path)
    return n


if __name__ == "__main__":
    for f in sys.argv[1:]:
        print(f.split("/")[-1], fix(f))
