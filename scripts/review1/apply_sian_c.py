#!/usr/bin/env python3
"""매뉴얼·규정 docx를 새 양식(시안 C)으로 바꾼다. 본문 글자는 바꾸지 않는다.

바뀌는 것
  1. 표지쪽을 없애고, 하위 매뉴얼(구역)마다 쪽 머리 표(머리말)를 단다
     — 사랑과평안의교회 | 매뉴얼 이름 | 문서번호·상위문서·제정일·쪽 n/N·담당부서. 쪽 번호는 구역마다 1부터.
  2. 첫 쪽: 큰 제목 → 제·개정 이력(문서 끝 '■ 개정 이력' 표를 옮겨 7칸으로) → 목차(장 + 조 범위, 조 목록) → 본문
  3. 문단·셀 맨 앞(문단 안 줄바꿈 뒤 포함)의 말머리 기호(■ ✓ ※ • · 【 】, 본문 문단 맨 앞 →)를 뗀다.
     ✓ • · 가 두 줄 이상 이어지는 목록은 '1. 2. 3.' 번호 + 내어쓰기로 바꾼다(한 문단 안 '• … • …'는 문단으로 나눔).
     표 칸 안 → 와 문장 중간 기호, ☐ ①② 1. 2. 는 그대로. '(※ …)' 의 ※ 도 뗀다.
  4. '다음 문단과 함께'(keepNext)는 장·조 제목, 굵은 소제목·콜아웃 제목, 표 바로 앞 안내 문단에만. 제정란은 앞 내용과 함께.
  5. 규정은 제정란 날짜 아래에 옛 표지의 '시행일'을, ADM-103은 '관련 규정 참조' 아래에 옛 표지의 '관련 서식'을 되살린다.
     개정안 초안 문서는 큰 제목 아래에 '개정안 초안 (YYYY. MM. DD.)' 한 줄을 단다(파일 이름에서).
  표지에서 가져가는 값: 문서번호·상위문서·제정일자(메타표), 제목(표지 큰 글자), 매뉴얼 이름(옛 머리말과 대조).
  틀(머리말·이력표·목차 줄·스타일)은 templates/sian_c_template.docx(승인된 시안 C)에서 따온다.

사용: .venv/bin/python -m scripts.review1.apply_sian_c <입력.docx> <출력.docx>
      .venv/bin/python -m scripts.review1.apply_sian_c --outdir <폴더> <입력.docx> [<입력.docx> ...]
      .venv/bin/python -m scripts.review1.apply_sian_c --check <입력.docx> <출력.docx>   (본문 글자 대조만)
이미 새 양식인 문서를 넣으면 '이미 새 양식'이라고 알리고 그 파일은 건너뛴다(이중 변환 방지). 입력과 출력이 같은 파일이면 멈춘다.
"""
import copy, re, sys, zipfile
from pathlib import Path
from lxml import etree
from scripts.review1.font_normalize import normalize_xml, PART as FONT_PART

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "w14": "http://schemas.microsoft.com/office/word/2010/wordml",
    "pr": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
}
TEMPLATE = Path(__file__).resolve().parent / "templates" / "sian_c_template.docx"
HDR_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"
FTR_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer"
HDR_CT = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"
TOC_STYLE_NAME, TOC_STYLE_ID = "목차 줄", "TocLine"
GRID_STYLE_NAME, GRID_STYLE_ID = "Table Grid", "TableGrid"
BLANK_DATE = "20__. __. __"
HIST_HEAD = ["no", "날짜", "구분", "주요 제·개정 내용", "작성", "검토", "승인"]
HIST_W = [560, 1200, 794, 3502, 1200, 822, 992]     # 칸 너비(twip): 번호 0.99·날짜 2.12·구분 1.4·내용 6.18·작성 2.12·검토 1.45·승인 1.75cm
HIST_SMALL = (2, 4, 5, 6)                            # 구분·작성·검토·승인 칸 글자 8pt
HIST_TIGHT = (2, 5)                                  # 좁은 칸(구분·검토)은 칸 안 여백을 0.1cm로
HDR_TOP = 1134            # 본문 위 여백(twip). 쪽 머리 표가 늘 이보다 커서 본문은 '표 아래 + 아래 문단'부터 시작
HDR_GAP_LINE = 120        # 쪽 머리 표 아래 빈 문단 높이(twip, 6pt) — 표 아래 간격을 쪽마다 같게
PARENT_W = 184.0          # 상위문서 칸 한 줄 너비(pt, 8pt 글자) — 칸 안쪽 185.5pt(3831-120 twip)
XML_SPACE = "{http://www.w3.org/XML/1998/namespace}space"

# ── 문서별 값 (승인된 기본값 · 결정 대기 값은 보고서에 표시) ─────────────────────────
# 규정·인덱스의 담당부서(쪽 머리 표). 부서 매뉴얼은 폴더 이름(= 부서·팀 이름)을 쓴다.
REG_DEPT = {
    "CPO-001": "당회", "CPO-002": "당회", "CPO-003": "당회",
    "CPO-101": "운영부", "CPO-102": "당회", "CPO-103": "새가족부",
    "ADM-101": "재정부", "ADM-102": "시설관리부", "ADM-103": "감사부",
    "INDEX": "문서사역팀",
}
REVIEW_DEFAULT = {"dept": "운영부", "reg": "당회"}       # 이력표 '검토' 칸
# 이력표 '작성' 칸(2026-12-16 결정): 옛 개정자 '문서사역'과 빈 칸은 해당 부서장 직함으로.
# 부서·팀 매뉴얼은 제정란의 부서장 직함(예배부장·성가대 대장·방송팀 리더 등), 규정은 아래 표, OPS는 시안 그대로(OVERRIDE).
WRITER_TITLE = {
    "ADM-101": "재정부장", "ADM-102": "시설관리부장", "ADM-103": "감사부장",
    "CPO-101": "운영부장", "CPO-103": "새가족부장",
    "CPO-001": "당회", "CPO-002": "당회", "CPO-003": "당회", "CPO-102": "당회",   # 담당부서 칸 값 그대로
}
WRITER_REPLACE = {"", "—", "-", "문서사역"}
LABEL = {"dept": "매뉴얼", "reg": "규정", "index": "인덱스"}  # 쪽 머리 표 이름 위 칸
# 부서별 예외 — 승인된 시안 C(박찬욱님이 Word로 고친 값)를 그대로 재현하기 위한 값.
OVERRIDE = {
    "OPS": {
        "검토": "제직회", "작성": "운영부장",
        "rows": {1: {"날짜": "2026.12.00", "내용": "최초 제정(안) 운영부 신설 조직개편안 기반"}},
        "상위문서": {"OPS-201": "CPO-002 교회 정관 / CPO-101 제직회 운영 규정"},
    },
}

CHAPTER = re.compile(r"^제\s*(\d+)\s*장(\s|$)")
ARTICLE = re.compile(r"^(제\s*(\d+)\s*조(?:의\s*\d+)?\s*[(（][^)）]*[)）])")
BUCHIK = re.compile(r"^부\s*칙$")
SIGN = re.compile(r"^위\s.+함")
LEAD_SYMBOLS = "■✓※•·→"
LIST_BULLETS = "✓•·"      # 두 줄 이상이면 번호 목록으로
RESTORE_FORMS = {"ADM-103"}   # '관련 규정 참조' 아래 '관련 서식' 되살릴 문서


def q(tag):
    p, _, n = tag.partition(":")
    return f"{{{NS[p]}}}{n}"


def text(el):
    return "".join(t.text or "" for t in el.iter(q("w:t")))


def squash(s):
    return re.sub(r"\s+", "", s)


def line_text(p):
    """문단 글자(탭 \t, 줄바꿈 \n, 줄바꿈 금지 하이픈 '-' 포함)."""
    out = []
    for r in p.iter(q("w:r")):
        for ch in r:
            if ch.tag == q("w:t"):
                out.append(ch.text or "")
            elif ch.tag == q("w:tab"):
                out.append("\t")
            elif ch.tag in (q("w:br"), q("w:cr")):
                out.append("\n")
            elif ch.tag == q("w:noBreakHyphen"):
                out.append("-")
    return "".join(out)


def is_p(el):
    return el is not None and el.tag == q("w:p")


def is_tbl(el):
    return el is not None and el.tag == q("w:tbl")


def is_empty_p(el):
    return is_p(el) and not text(el).strip() and el.find(".//" + q("w:drawing")) is None \
        and el.find(".//" + q("w:sectPr")) is None


def has_ppr(p, tag):
    return p.find(q("w:pPr") + "/" + q(tag)) is not None


def max_sz(p):
    v = [int(s.get(q("w:val"))) for r in p.iter(q("w:r")) for s in r.findall(q("w:rPr") + "/" + q("w:sz"))
         if s.get(q("w:val"), "").isdigit()]
    return max(v) if v else 0


def all_bold(p):
    runs = [r for r in p.iter(q("w:r")) if (text(r) or "").strip()]
    if not runs:
        return False
    for r in runs:
        b = r.find(q("w:rPr") + "/" + q("w:b"))
        if b is None or b.get(q("w:val")) in ("0", "false"):
            return False
    return True


# ── 문단 속성 순서대로 넣기 ─────────────────────────────────────────────────
PPR_ORDER = ("pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd "
             "tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi "
             "adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection "
             "textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange").split()


def ppr(p):
    pp = p.find(q("w:pPr"))
    if pp is None:
        pp = etree.SubElement(p, q("w:pPr"))
        p.remove(pp); p.insert(0, pp)
    return pp


def ppr_get_or_add(p, name):
    pp = ppr(p)
    el = pp.find(q("w:" + name))
    if el is not None:
        return el
    el = etree.Element(q("w:" + name))
    later = set(PPR_ORDER[PPR_ORDER.index(name) + 1:])
    for i, ch in enumerate(pp):
        if etree.QName(ch).localname in later:
            pp.insert(i, el)
            return el
    pp.append(el)
    return el


def ppr_remove(p, name):
    pp = p.find(q("w:pPr"))
    if pp is not None:
        for el in pp.findall(q("w:" + name)):
            pp.remove(el)


def set_keep_next(p, on):
    if on:
        el = ppr_get_or_add(p, "keepNext")
        el.attrib.pop(q("w:val"), None)
    else:
        ppr_remove(p, "keepNext")


def keep_next_on(p):
    el = p.find(q("w:pPr") + "/" + q("w:keepNext"))
    return el is not None and el.get(q("w:val")) not in ("0", "false")


# ── 템플릿 정리(rsid·paraId·맞춤법 표시 지우기) ─────────────────────────────
def clean(el):
    for e in el.iter():
        for k in list(e.attrib):
            if k.startswith(q("w14:")) or (k.startswith(f"{{{NS['w']}}}rsid")):
                del e.attrib[k]
    for tag in ("w:proofErr", "w:lastRenderedPageBreak", "w:bookmarkStart", "w:bookmarkEnd"):
        for e in list(el.iter(q(tag))):
            e.getparent().remove(e)
    return el


def set_par_text(p, value):
    """문단의 글자를 value 하나로 바꾼다(첫 글자 줄의 서식 유지, 탭은 \\t)."""
    runs = [r for r in p.findall(q("w:r")) if r.find(q("w:t")) is not None]
    rpr = copy.deepcopy(runs[0].find(q("w:rPr"))) if runs and runs[0].find(q("w:rPr")) is not None else None
    for ch in list(p):
        if ch.tag != q("w:pPr"):
            p.remove(ch)
    r = etree.SubElement(p, q("w:r"))
    if rpr is not None:
        r.append(rpr)
    for part in re.split(r"([\t\n])", value):
        if part == "\t":
            etree.SubElement(r, q("w:tab"))
        elif part == "\n":
            etree.SubElement(r, q("w:br"))
        elif part:
            t = etree.SubElement(r, q("w:t"))
            t.text = part
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    return p


# ── 말머리 기호 떼기 ────────────────────────────────────────────────────────
def _line_spans(s, base, arrow):
    """한 줄(s) 맨 앞에서 떼어 낼 글자 위치. '【 X 】…' 는 괄호 두 개와 안쪽 바깥 공백만."""
    m = re.match(r"^(\s*)【\s*", s)
    if m:
        close = s.find("】", m.end())
        if close < 0:
            return [(base + len(m.group(1)), base + m.end())]
        k = close
        while k > m.end() and s[k - 1].isspace():
            k -= 1
        return [(base + len(m.group(1)), base + m.end()), (base + k, base + close + 1)]
    syms = LEAD_SYMBOLS if arrow else LEAD_SYMBOLS.replace("→", "")
    m = re.match(r"^(\s*)([" + syms + r"])[ \t　]*", s)
    if m:
        return [(base + len(m.group(1)), base + m.end())]
    return []


def lead_spans(s, arrow=True):
    """떼어 낼 글자 위치 목록 — 문단 맨 앞과 문단 안 줄바꿈(\n) 뒤 줄마다. '(※ ' 의 ※ 와 뒤 공백도.
    arrow=False(표 칸 안)이면 → 는 남긴다(흐름표의 '→ 다음 단계'는 뜻이 있는 기호)."""
    spans, base = [], 0
    for line in s.split("\n"):
        spans += _line_spans(line, base, arrow)
        base += len(line) + 1
    for m in re.finditer(r"\((\s*※[ \t　]*)", s):
        spans.append((m.start(1), m.end(1)))
    return sorted(spans)


def strip_leading_text(s, arrow=True):
    out, last = [], 0
    for a, b in lead_spans(s, arrow):
        out.append(s[last:a]); last = b
    out.append(s[last:])
    return "".join(out)


def _text_nodes(p):
    """line_text 와 같은 순서의 (노드, 글자) — 탭·줄바꿈·하이픈도 한 글자로 센다."""
    out = []
    for r in p.iter(q("w:r")):
        for ch in r:
            if ch.tag == q("w:t"):
                out.append((ch, ch.text or ""))
            elif ch.tag == q("w:tab"):
                out.append((ch, "\t"))
            elif ch.tag in (q("w:br"), q("w:cr")):
                out.append((ch, "\n"))
            elif ch.tag == q("w:noBreakHyphen"):
                out.append((ch, "-"))
    return out


def delete_chars(p, spans):
    """문단 글자에서 spans 위치 글자를 지운다(글자 줄 서식 그대로)."""
    dead = set()
    for a, b in spans:
        dead.update(range(a, b))
    pos = 0
    for node, s in _text_nodes(p):
        if node.tag != q("w:t"):
            pos += 1
            continue
        new = "".join(c for i, c in enumerate(s, pos) if i not in dead)
        pos += len(s)
        if new != s:
            node.text = new
            if new[:1].isspace() or new[-1:].isspace():
                node.set(XML_SPACE, "preserve")


def strip_leading(p, arrow=True):
    """문단 맨 앞(줄바꿈 뒤 포함) 말머리 기호를 지운다. 지운 기호들을 돌려준다."""
    s = line_text(p)
    spans = lead_spans(s, arrow)
    if not spans:
        return []
    delete_chars(p, spans)
    return [s[a:b].strip()[:1] for a, b in spans if s[a:b].strip()]


def prepend_text(p, prefix):
    t = p.find(".//" + q("w:t"))
    if t is None:
        set_par_text(p, prefix)
        return
    t.text = prefix + (t.text or "")
    t.set(XML_SPACE, "preserve")


# ── 목록(✓ • ·) → 번호 + 내어쓰기 ─────────────────────────────────────────
BULLET_RE = re.compile(r"^\s*([" + LIST_BULLETS + r"])")


def split_points(s):
    """문단을 나눌 자리: 줄바꿈 뒤 줄이 목록 기호로 시작하면 그 줄바꿈('br'), '• … • …' 이면 각 ' • ' 앞('pos')."""
    cuts = []
    if BULLET_RE.match(s):
        base = 0
        for line in s.split("\n")[:-1]:
            base += len(line)
            nxt = s[base + 1:]
            if BULLET_RE.match(nxt):
                cuts.append((base, "br"))
            base += 1
        if s.lstrip().startswith("•"):
            for m in re.finditer(r"\s+•\s", s):
                if m.start() > 0 and "\n" not in s[m.start():m.end()]:
                    cuts.append((m.start(), "pos", m.end() - 2))
    return sorted(cuts)


def split_text(s):
    """split_points 대로 글자를 나눈 결과(글자 대조용)."""
    parts, last = [], 0
    for c in split_points(s):
        if c[1] == "br":
            parts.append(s[last:c[0]]); last = c[0] + 1
        else:
            parts.append(s[last:c[0]]); last = c[2]
    parts.append(s[last:])
    return parts


def split_paragraph(p):
    """split_points 자리에서 문단을 여러 문단으로 나눈다(문단 속성·글자 서식 복사). 나눈 문단 목록."""
    s = line_text(p)
    cuts = split_points(s)
    if not cuts:
        return [p]
    if any(ch.tag not in (q("w:pPr"), q("w:r"), q("w:proofErr"), q("w:bookmarkStart"), q("w:bookmarkEnd")) for ch in p):
        return [p]   # 하이퍼링크·필드가 있는 문단은 나누지 않는다
    atoms = []       # (rPr, kind, value)
    for r in p.findall(q("w:r")):
        rpr = r.find(q("w:rPr"))
        for ch in r:
            if ch.tag == q("w:rPr"):
                continue
            if ch.tag == q("w:t"):
                atoms.append((rpr, "t", ch.text or ""))
            elif ch.tag == q("w:tab"):
                atoms.append((rpr, "x", ch, "\t"))
            elif ch.tag in (q("w:br"), q("w:cr")):
                atoms.append((rpr, "x", ch, "\n"))
            elif ch.tag == q("w:noBreakHyphen"):
                atoms.append((rpr, "x", ch, "-"))
            else:
                atoms.append((rpr, "x", ch, ""))
    segs, cur, pos, ci = [], [], 0, 0
    for a in atoms:
        if a[1] == "t":
            text_ = a[2]
            start = pos
            while ci < len(cuts) and cuts[ci][1] == "pos" and start <= cuts[ci][0] < start + len(text_):
                c = cuts[ci]
                k = c[0] - start
                if text_[:k]:
                    cur.append((a[0], "t", text_[:k]))
                segs.append(cur); cur = []
                skip = c[2] - c[0]
                text_ = text_[k + skip:]
                start = c[0] + skip
                ci += 1
            if text_:
                cur.append((a[0], "t", text_))
            pos = start + len(text_)
        else:
            if ci < len(cuts) and cuts[ci][1] == "br" and pos == cuts[ci][0] and a[3] == "\n":
                segs.append(cur); cur = []; ci += 1
            else:
                cur.append(a)
            pos += len(a[3])
    segs.append(cur)
    ppr0 = p.find(q("w:pPr"))
    out = []
    for i, seg in enumerate(segs):
        np_ = p if i == 0 else etree.Element(q("w:p"))
        if i == 0:
            for ch in list(p):
                if ch.tag != q("w:pPr"):
                    p.remove(ch)
        elif ppr0 is not None:
            np_.append(copy.deepcopy(ppr0))
        for a in seg:
            r = etree.SubElement(np_, q("w:r"))
            if a[0] is not None:
                r.append(copy.deepcopy(a[0]))
            if a[1] == "t":
                t = etree.SubElement(r, q("w:t")); t.text = a[2]; t.set(XML_SPACE, "preserve")
            else:
                r.append(copy.deepcopy(a[2]))
        if i:
            out[-1].addnext(np_)
        out.append(np_)
    return out


def number_list_par(p, n):
    """맨 앞 목록 기호를 'n. '으로 바꾸고 내어쓰기(둘째 줄부터 글자 첫머리에 맞춤)."""
    s = line_text(p)
    m = BULLET_RE.match(s)
    m2 = re.match(r"^(\s*)[" + LIST_BULLETS + r"][ \t　]*", s)
    delete_chars(p, [(len(m2.group(1)), m2.end())])
    prepend_text(p, f"{n}. ")
    ind = ppr_get_or_add(p, "ind")
    if int(ind.get(q("w:hanging"), "0") or 0) > 0:
        return
    left = int(ind.get(q("w:left"), "0") or 0)
    for a in ("firstLine", "firstLineChars", "leftChars", "hangingChars"):
        ind.attrib.pop(q("w:" + a), None)
    ind.set(q("w:left"), str(left + 360)); ind.set(q("w:hanging"), "360")


def list_containers(body):
    """번호 목록을 찾을 자리: 본문(문단 줄)과 표 칸마다."""
    yield None, body
    for el in body:
        if is_tbl(el):
            for tc in el.iter(q("w:tc")):
                yield tc, [c for c in tc if c.tag in (q("w:p"), q("w:tbl"))]


def convert_lists(body, stats):
    """✓ • · 목록: 나누기 → 두 줄 이상이면 번호, 한 줄이면 기호만 뗀다. 바뀐 본문 목록을 돌려준다."""
    body = list(body)
    # 1) 나누기
    new_body = []
    for el in body:
        if is_p(el):
            new_body += split_paragraph(el)
        else:
            for tc in el.iter(q("w:tc")):
                for p in [c for c in tc if c.tag == q("w:p")]:
                    split_paragraph(p)
            new_body.append(el)
    body = new_body
    # 2) 묶어서 번호
    for tc, seq in list_containers(body):
        group, sym = [], None

        def flush():
            if len(group) >= 2:
                for i, gp in enumerate(group, 1):
                    number_list_par(gp, i)
                stats["번호 목록"] = stats.get("번호 목록", 0) + len(group)
            group.clear()
        for el in seq:
            m = BULLET_RE.match(line_text(el)) if is_p(el) else None
            if m and (sym is None or m.group(1) == sym) and group:
                group.append(el)
            elif m:
                flush(); group.append(el); sym = m.group(1)
            else:
                flush(); sym = None
        flush()
    return body


# ── 템플릿 읽기 ─────────────────────────────────────────────────────────────
class Template:
    def __init__(self, path=TEMPLATE):
        z = zipfile.ZipFile(path)
        doc = etree.fromstring(z.read("word/document.xml"))
        els = list(doc.find(q("w:body")))
        styles = etree.fromstring(z.read("word/styles.xml"))
        sid = {s.find(q("w:name")).get(q("w:val")): s for s in styles.findall(q("w:style"))}
        toc_id = sid[TOC_STYLE_NAME].get(q("w:styleId"))
        grid_id = sid[GRID_STYLE_NAME].get(q("w:styleId"))
        self.toc_style = clean(copy.deepcopy(sid[TOC_STYLE_NAME]))
        self.grid_style = clean(copy.deepcopy(sid[GRID_STYLE_NAME]))
        # 두 번째 구역의 '제·개정 이력'(줄바꿈 없는 것)을 기준으로 앞뒤를 집는다
        hist = [i for i, e in enumerate(els) if is_p(e) and text(e) == "제·개정 이력" and e.find(".//" + q("w:br")) is None]
        h = hist[0]
        self.title_block = [clean(copy.deepcopy(els[h - k])) for k in (3, 2, 1)]
        # 제목 아래 간격은 시안 첫 구역(OPS-201)처럼 '제·개정 이력' 앞에 줄바꿈 한 줄
        h_br = next(e for e in els if is_p(e) and text(e) == "제·개정 이력" and e.find(".//" + q("w:br")) is not None)
        self.hist_head = clean(copy.deepcopy(h_br))
        self.hist_note = clean(copy.deepcopy(els[h + 1]))
        tbl = clean(copy.deepcopy(els[h + 2]))
        rows = tbl.findall(q("w:tr"))
        self.row_head, self.row_fill, self.row_blank, self.row_last = rows[0], rows[1], rows[2], rows[-1]
        for r in rows:
            tbl.remove(r)
        self.hist_tbl = tbl
        # 칸 너비: 작성·검토·승인 2.1cm(직함 6글자도 한 줄), 구분은 '제정(안)'이 들어가게
        for gc, w in zip(tbl.find(q("w:tblGrid")).findall(q("w:gridCol")), HIST_W):
            gc.set(q("w:w"), str(w))
        for ri, tr in enumerate((self.row_head, self.row_fill, self.row_blank, self.row_last)):
            for ci, (tc, w) in enumerate(zip(tr.findall(q("w:tc")), HIST_W)):
                tc.find(q("w:tcPr") + "/" + q("w:tcW")).set(q("w:w"), str(w))
                if ri and ci in HIST_SMALL:   # 기록 행의 구분·작성·검토·승인 8pt
                    for sz in tc.iter(q("w:sz"), q("w:szCs")):
                        sz.set(q("w:val"), "16")
                for pp in tc.iter(q("w:p")):  # 모든 칸 낱말 단위 줄바꿈('전체 교/정' 같은 글자 중간 꺾임 없게)
                    ppr_get_or_add(pp, "wordWrap")
                if ci in HIST_TIGHT:
                    tcpr = tc.find(q("w:tcPr"))
                    mar = etree.Element(q("w:tcMar"))
                    for side in ("left", "right"):
                        e = etree.SubElement(mar, q("w:" + side)); e.set(q("w:w"), "57"); e.set(q("w:type"), "dxa")
                    va = tcpr.find(q("w:vAlign"))
                    (va.addprevious(mar) if va is not None else tcpr.append(mar))
            trpr = tr.find(q("w:trPr"))
            if trpr is not None and trpr.find(q("w:cantSplit")) is None:
                trpr.insert(0, etree.Element(q("w:cantSplit")))
        self.toc_head = clean(copy.deepcopy(els[h + 3]))
        tocs = [e for e in els if is_p(e) and e.find(q("w:pPr") + "/" + q("w:pStyle")) is not None
                and e.find(q("w:pPr") + "/" + q("w:pStyle")).get(q("w:val")) == toc_id]
        self.toc_plain = clean(copy.deepcopy(next(e for e in tocs if e.find(q("w:r") + "/" + q("w:tab")) is None
                                                  and CHAPTER.match(text(e)) is None and ARTICLE.match(text(e)) is None)))
        self.toc_chapter = clean(copy.deepcopy(next(e for e in tocs if CHAPTER.match(text(e)) and e.find(q("w:r") + "/" + q("w:tab")) is not None)))
        self.toc_article = clean(copy.deepcopy(next(e for e in tocs if ARTICLE.match(text(e)))))
        for e in (self.toc_plain, self.toc_chapter, self.toc_article):
            e.find(q("w:pPr") + "/" + q("w:pStyle")).set(q("w:val"), TOC_STYLE_ID)
        self.hist_tbl.find(q("w:tblPr") + "/" + q("w:tblStyle")).set(q("w:val"), GRID_STYLE_ID)
        # 칸 안쪽 여백(시안은 'Normal Table' 스타일에서 물려받음) — 기본 표 스타일이 없는 문서도 같게 표에 직접 적는다
        tp = self.hist_tbl.find(q("w:tblPr"))
        if tp.find(q("w:tblCellMar")) is None:
            mar = etree.Element(q("w:tblCellMar"))
            for side in ("left", "right"):
                e = etree.SubElement(mar, q("w:" + side)); e.set(q("w:w"), "108"); e.set(q("w:type"), "dxa")
            look = tp.find(q("w:tblLook"))
            (look.addprevious(mar) if look is not None else tp.append(mar))
        sect = [e for e in els if is_p(e) and e.find(q("w:pPr") + "/" + q("w:sectPr")) is not None]
        self.sect_par = clean(copy.deepcopy(sect[0]))
        self.end_par = clean(copy.deepcopy(els[-2]))  # 마지막 구역 끝의 아주 작은 빈 문단
        self.sectpr = copy.deepcopy(doc.find(q("w:body") + "/" + q("w:sectPr")))
        self.sectpr.find(q("w:pgMar")).set(q("w:top"), str(HDR_TOP))
        hdr = etree.fromstring(z.read("word/header1.xml"))
        tail = hdr.findall(q("w:p"))[-1]       # 쪽 머리 표 아래 빈 문단 = 표와 본문 사이 간격
        sp = ppr_get_or_add(tail, "spacing")
        sp.set(q("w:line"), str(HDR_GAP_LINE)); sp.set(q("w:lineRule"), "exact")
        self.header = etree.tostring(hdr, xml_declaration=True, encoding="UTF-8", standalone=True)


# ── 옛 문서 구조 읽기 ───────────────────────────────────────────────────────
def doc_kind(name):
    if name.startswith(("CPO-", "ADM-")):
        return "reg"
    if name.startswith("INDEX"):
        return "index"
    return "dept"


def doc_code(name):
    m = re.match(r"([A-Z]{3}-\d{3}|INDEX|[A-Z]{3})_", name)
    return m.group(1) if m else name.split("_")[0]


def is_cover_start(el):
    return is_p(el) and squash(text(el)) in ("기독교대한하나님의성회사랑과평안의교회", "기독교대한하나님의성회")


def is_address(t):
    s = squash(t)
    return "도신로" in s or "www.meslap.com" in s or s == "담임목사박상혁"


def is_sign_table(el):
    if not is_tbl(el) or len(el.findall(q("w:tr"))) != 1:
        return False
    t = text(el)
    return "(인)" in t and bool(SIGN.match(t.strip()))


def meta_of(tbl):
    d = {}
    for tr in tbl.findall(q("w:tr")):
        cells = [text(tc).strip() for tc in tr.findall(q("w:tc"))]
        if len(cells) >= 2:
            d[squash(cells[0])] = cells[1]
    return d


def starts_page(els, j):
    """새 쪽에서 시작하는 글자 있는 문단인가(앞에서 쪽 나눔, 또는 바로 앞 빈 문단의 쪽 나눔 글자)."""
    e = els[j]
    if not (is_p(e) and text(e).strip()):
        return False
    if has_ppr(e, "w:pageBreakBefore"):
        return True
    prev = els[j - 1] if j > 0 else None
    return is_empty_p(prev) and any(b.get(q("w:type")) == "page" for b in prev.iter(q("w:br")))


def parse(body_els, kind, dept):
    """표지·옛 목차·이력 묶음·하위 매뉴얼(구역) 경계를 찾는다."""
    els = [e for e in body_els if e.tag != q("w:sectPr")]
    starts = [i for i, e in enumerate(els) if is_cover_start(e)]
    if not starts:
        raise ValueError("표지(기독교대한하나님의성회 줄)를 찾지 못함")
    cstarts = []
    for s in starts:
        while s > 0 and is_empty_p(els[s - 1]) and (not cstarts or s - 1 >= cstarts[-1]):
            s -= 1
        cstarts.append(s)
    # 이력 묶음(문서 끝)
    hi = next((i for i, e in enumerate(els) if is_p(e) and squash(text(e)).startswith("■개정이력")), None)
    hist = None
    end_all = len(els)
    if hi is not None:
        h0 = hi
        while is_empty_p(els[h0 - 1]):
            h0 -= 1
        block = els[hi:]
        tables = [e for e in block if is_tbl(e)]
        notes = [text(e).strip() for e in block if is_p(e) and text(e).strip().startswith("※")]
        others = [text(e).strip() for e in block[1:] if is_p(e) and text(e).strip() and not text(e).strip().startswith("※")]
        if len(tables) != 1 or others:
            raise ValueError(f"개정 이력 묶음 모양이 예상과 다름: 표 {len(tables)}개, 기타 {others[:2]}")
        rows = [[text(tc).strip() for tc in tr.findall(q("w:tc"))] for tr in tables[0].findall(q("w:tr"))]
        hist = {"rows": rows, "note": notes[0] if notes else "", "els": els[h0:]}
        end_all = h0
    units = []
    for k, cs in enumerate(cstarts):
        ue = cstarts[k + 1] if k + 1 < len(cstarts) else end_all
        b = next((j for j in range(cs + 1, ue) if starts_page(els, j)), None)
        if b is None:
            raise ValueError(f"{k + 1}번째 표지 뒤 본문 시작(쪽 나눔 문단)을 찾지 못함")
        cover = els[cs:b]
        old_toc = []
        if squash(text(els[b])) == "목차":
            b2 = next((j for j in range(b + 1, ue) if starts_page(els, j)), None)
            if b2 is None:
                raise ValueError("옛 목차 뒤 본문 시작을 찾지 못함")
            old_toc = els[b:b2]
            b = b2
        body = els[b:ue]
        while body and is_empty_p(body[-1]):
            body.pop()
        # 표지 분류
        meta, titles, extras, dropped = {}, [], [], []
        first_tbl = next((i for i, e in enumerate(cover) if is_tbl(e)), len(cover))
        for i, e in enumerate(cover):
            t = text(e).strip()
            if is_tbl(e):
                m = meta_of(e)
                if "문서번호" in m and not meta:
                    meta = m; dropped.append(("메타표", " / ".join(f"{a}={v}" for a, v in m.items())))
                else:
                    extras.append(e)
                continue
            if not t:
                continue
            s = squash(t)
            if s in ("기독교대한하나님의성회사랑과평안의교회", "기독교대한하나님의성회", "사랑과평안의교회") or is_address(t):
                dropped.append(("표지", t)); continue
            if kind == "dept" and s == squash(dept):
                dropped.append(("부서명", t)); continue
            if i < first_tbl and all_bold(e) and max_sz(e) >= 28:
                titles.append(t); dropped.append(("제목", t)); continue
            extras.append(e)
        units.append({"cover": cover, "meta": meta, "titles": titles, "extras": extras, "dropped": dropped,
                      "old_toc": old_toc, "body": body})
    return units, hist


# ── 값 만들기 ───────────────────────────────────────────────────────────────
def letterspaced(t):
    toks = t.split()
    return len(toks) >= 2 and all(len(x) == 1 for x in toks)


def old_header_name(z, rels):
    """옛 머리말 '사랑과평안의교회 | [이름]  [문서번호]' 에서 이름만."""
    for rel in rels:
        if rel.get("Type") == HDR_TYPE:
            t = text(etree.fromstring(z.read("word/" + rel.get("Target"))))
            m = re.match(r"^\s*사랑과평안의교회\s*\|\s*(.+?)\s{2,}[A-Z]{3}-\d{3}", t)
            if m:
                return m.group(1).strip()
    return None


def unit_title(u, header_name):
    if len(u["titles"]) > 1:  # 표지 제목이 두 줄(INDEX): 큰 제목은 줄을 나눠, 머리말 이름은 마지막 줄
        return "\n".join(re.sub(r"\s{2,}", " ", x) for x in u["titles"])
    t = " ".join(u["titles"]).strip()
    if letterspaced(t):
        t = t.replace(" ", "")
    if header_name and squash(header_name) == squash(t):
        return header_name
    return re.sub(r"\s{2,}", " ", t)


def norm_meta_date(v):
    if not v or re.fullmatch(r"\s*20_*\s*년\s*_*\s*월\s*_*\s*일\s*", v):
        return BLANK_DATE
    return norm_hist_date(v)   # '2026. 12. 08.(안)' → '2026.12.08(안)' (이력표와 같은 표기)


def norm_hist_date(v):
    v = v.strip()
    m = re.match(r"^(\d{4})\.\s*(\d{1,2})\.\s*(\d{1,2})\.?\s*(.*)$", v)
    if m:
        return f"{m.group(1)}.{int(m.group(2)):02d}.{int(m.group(3)):02d}{m.group(4)}"
    if not re.search(r"\d{4}", v):
        return BLANK_DATE
    return v


def norm_approver(v):
    v = v.strip()
    if v in ("—", "-", "–"):
        return ""
    v = re.sub(r"\s*박상혁$", "", v)
    return re.sub(r"\s+(의결|인준)$", "", v)


def signer_title(body):
    """제정란에서 부서장 직함('운영부장', '방송팀 리더' 등)."""
    for e in reversed(body):
        if is_sign_table(e):
            m = re.search(r"\(인\)\s+([^_()]+?)\s+_{3,}", text(e))
            if m:
                return m.group(1).strip()
    return None


def hist_rows(hist, kind, code_prefix, writer_default):
    ov = OVERRIDE.get(code_prefix, {})
    review = ov.get("검토", REVIEW_DEFAULT["reg" if kind != "dept" else "dept"])
    out = []
    for r in hist["rows"][1:]:
        r = (r + [""] * 5)[:5]
        if not any(c.strip() and c.strip() not in ("—",) for c in r):
            continue
        no = len(out) + 1
        appr = norm_approver(r[4])
        current = appr in ("", "담임목사", "제직회", "공동의회")  # 지금 체계의 승인 기관(옛 '임시운영위원회' 등은 기록 그대로)
        writer = r[3].strip()
        if writer in WRITER_REPLACE:
            writer = writer_default if current else ""
        if "작성" in ov:
            writer = ov["작성"]
        date = norm_hist_date(r[1])
        kind_ = "제정" if "제정" in r[0] else "개정"
        if date.endswith("(안)"):          # 날짜 칸이 꺾이지 않게 '(안)'은 구분 칸으로: '제정(안)'
            date, kind_ = date[:-3].rstrip(), kind_ + "(안)"
        row = {"no": str(no), "날짜": date, "구분": kind_,
               "내용": r[2].strip(), "작성": writer, "검토": review if current else "", "승인": appr}
        row.update(ov.get("rows", {}).get(no, {}))
        out.append(row)
    return out


# ── 새 요소 만들기 ──────────────────────────────────────────────────────────
def build_hist_table(tpl, rows, blank_rows):
    tbl = copy.deepcopy(tpl.hist_tbl)
    tbl.append(copy.deepcopy(tpl.row_head))
    for row in rows:
        tr = copy.deepcopy(tpl.row_fill)
        for tc, key in zip(tr.findall(q("w:tc")), ("no", "날짜", "구분", "내용", "작성", "검토", "승인")):
            p = tc.find(q("w:p"))
            if key == "내용" and "-" in row[key]:   # 'ADM-103'·'2024-01-28'이 하이픈에서 꺾이지 않게
                runs = [r for r in p.findall(q("w:r")) if r.find(q("w:t")) is not None]
                rpr = runs[0].find(q("w:rPr")) if runs else None
                rpr = copy.deepcopy(rpr) if rpr is not None else None
                for ch in list(p):
                    if ch.tag != q("w:pPr"):
                        p.remove(ch)
                _add_run(p, rpr, row[key])
            else:
                set_par_text(p, row[key])
        tbl.append(tr)
    for i in range(blank_rows):
        tbl.append(copy.deepcopy(tpl.row_last if i == blank_rows - 1 else tpl.row_blank))
    return tbl


def chapter_range(nums):
    if not nums:
        return ""
    a, b = nums[0], nums[-1]
    return f"제 {a} 조" if a == b else f"제 {a} 조 ~ 제 {b} 조"


def build_toc(tpl, body, plain_flags):
    entries, cur = [], None
    for el, plain in zip(body, plain_flags):
        if not is_p(el):
            continue
        t = text(el).strip()
        if not t:
            continue
        if CHAPTER.match(t) or BUCHIK.match(t):
            cur = {"kind": "chapter", "text": t, "arts": []}; entries.append(cur)
        elif ARTICLE.match(t):
            m = ARTICLE.match(t)
            art = {"kind": "article", "text": m.group(1), "no": int(m.group(2))}
            if cur is not None:
                cur["arts"].append(art)
            else:
                entries.append(art)
        elif plain:
            entries.append({"kind": "plain", "text": t}); cur = None
    out = []
    for e in entries:
        if e["kind"] == "plain":
            p = copy.deepcopy(tpl.toc_plain)
            set_par_text(p, e["text"])
            if out:
                ppr_get_or_add(p, "spacing").set(q("w:before"), "80")
            out.append(p)
        elif e["kind"] == "chapter":
            p = copy.deepcopy(tpl.toc_chapter)
            rng = chapter_range([a["no"] for a in e["arts"]])
            set_par_text(p, e["text"] + ("\t" + rng if rng else ""))
            out.append(p)
            for a in e["arts"]:
                ap = copy.deepcopy(tpl.toc_article)
                set_par_text(ap, a["text"]); out.append(ap)
        else:
            ap = copy.deepcopy(tpl.toc_article)
            set_par_text(ap, e["text"]); out.append(ap)
    return out


# ── 상위문서(쪽 머리 표) ───────────────────────────────────────────────────
DOC_RE = re.compile(r"\b[A-Z]{3}-\d{3}\b")


def text_width(s, size=8.0):
    """맑은 고딕 글자 폭 어림(pt). 한글·원문자 1em, 숫자 0.55em, 영문 대문자 0.64em(실측 바탕)."""
    w = 0.0
    for c in s:
        o = ord(c)
        if 0xAC00 <= o <= 0xD7A3 or 0x3130 <= o <= 0x318F or 0x2460 <= o <= 0x24FF or 0x4E00 <= o <= 0x9FFF:
            w += 1.0
        elif c.isdigit():
            w += 0.55
        elif c.isupper():
            w += 0.67
        elif c.islower():
            w += 0.5
        elif c in " \u00a0":
            w += 0.37
        elif c == "-":
            w += 0.36
        elif c in "/.,·()~":
            w += 0.4
        else:
            w += 0.6
    return w * size


def parent_lines(items, width=PARENT_W):
    """항목을 ' / ' 자리에서만 줄을 바꿔 채운다(항목 안에서는 줄바꿈하지 않음). 실제 칸 폭을 넘을 때만 바꾼다."""
    lines, cur = [], []
    for k, it in enumerate(items):
        more = k < len(items) - 1   # 뒤에 항목이 더 있으면 이 줄 끝에 ' /'가 붙을 수 있다
        trial = " / ".join(cur + [it])
        if cur and text_width(trial) > width:
            lines.append(cur); cur = [it]
        else:
            cur.append(it)
    if cur:
        lines.append(cur)
    # 줄 끝 ' /' 까지 넣어 넘치면 마지막 항목을 다음 줄로
    i = 0
    while i < len(lines) - 1:
        if len(lines[i]) > 1 and text_width(" / ".join(lines[i]) + " /") > width + 1.5:
            lines[i + 1].insert(0, lines[i].pop())
        else:
            i += 1
    return lines


def short_ref(it):
    """이름을 빼고 문서번호(+조항)만: 'CPO-003 목회 철학 제13조 ④ 전도 강령' → 'CPO-003 제13조 ④'."""
    m = DOC_RE.match(it)
    if not m:
        return it
    art = re.search(r"제\s*\d+(?:\s*~\s*\d+)?\s*조(?:의\s*\d+)?(?:\s*[①-⑳])?", it)
    return m.group(0) + (" " + art.group(0) if art else "")


def parent_items(raw, own_prefix, width=PARENT_W):
    """상위문서 값 → 항목 목록. 구분자는 ' / ' 하나로, 같은 문서번호는 한 번만, 두 줄을 넘으면 이름을 줄인다."""
    raw = (raw or "").strip()
    if not raw or raw == "—":
        return ["—"]
    items = [re.sub(r"\s+", " ", x).strip() for x in re.split(r"\s+/\s*|\s*/\s+|\s+·\s+", raw)]
    items = [x for x in items if x]
    # 같은 문서번호: 처음 자리에 하나만(긴 것 먼저, 두 줄 넘으면 짧은 것)
    def dedupe(prefer_long):
        seen, out = {}, []
        for it in items:
            m = DOC_RE.match(it)
            key = m.group(0) if m else it
            if key in seen:
                j = seen[key]
                if (len(it) > len(out[j])) == prefer_long:
                    out[j] = it
            else:
                seen[key] = len(out); out.append(it)
        return out
    cand = dedupe(True)
    if len(parent_lines(cand, width)) <= 2:
        return cand
    # 두 줄을 넘으면 한 가지 방식으로: 모든 항목을 '문서번호(+조항)'만으로(이름 있는 것·없는 것 섞지 않음)
    cand = [short_ref(it) for it in cand]
    seen, out = set(), []
    for it in cand:
        if it not in seen:
            seen.add(it); out.append(it)
    return out


def _add_run(p, rpr, text_):
    """글자 줄 하나 — '-'는 줄바꿈 금지 하이픈(w:noBreakHyphen)으로."""
    r = etree.SubElement(p, q("w:r"))
    if rpr is not None:
        r.append(copy.deepcopy(rpr))
    for i, part in enumerate(text_.split("-")):
        if i:
            etree.SubElement(r, q("w:noBreakHyphen"))
        if part:
            t = etree.SubElement(r, q("w:t")); t.text = part; t.set(XML_SPACE, "preserve")


def set_parent_cell(p, items):
    runs = [r for r in p.findall(q("w:r")) if r.find(q("w:t")) is not None]
    rpr = copy.deepcopy(runs[0].find(q("w:rPr"))) if runs and runs[0].find(q("w:rPr")) is not None else None
    for ch in list(p):
        if ch.tag != q("w:pPr"):
            p.remove(ch)
    ppr_get_or_add(p, "wordWrap")     # 혹시 넘쳐도 낱말 단위로
    if items == ["—"]:
        ppr_get_or_add(p, "jc").set(q("w:val"), "center")
        _add_run(p, rpr, "—")
        return
    lines = parent_lines(items)
    for li, line in enumerate(lines):
        if li:
            r = etree.SubElement(p, q("w:r"))
            if rpr is not None:
                r.append(copy.deepcopy(rpr))
            etree.SubElement(r, q("w:br"))
        _add_run(p, rpr, " / ".join(line) + (" /" if li < len(lines) - 1 else ""))


def build_header(tpl, vals):
    root = clean(etree.fromstring(tpl.header))
    rows = root.find(q("w:tbl")).findall(q("w:tr"))

    def cell(r, c):
        return rows[r].findall(q("w:tc"))[c].find(q("w:p"))
    set_par_text(cell(0, 1), vals["label"])
    set_par_text(cell(0, 3), vals["code"])
    set_par_text(cell(1, 1), vals["name"])
    ppr_get_or_add(cell(1, 1), "wordWrap")   # 이름이 길면 낱말 단위로 줄바꿈
    set_parent_cell(cell(1, 3), vals["parent_items"])
    set_par_text(cell(2, 3), vals["date"])
    set_par_text(cell(4, 3), vals["dept"])
    for it in root.iter(q("w:instrText")):
        if "NUMPAGES" in (it.text or ""):
            it.text = " SECTIONPAGES "
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True)


def build_sectpr(tpl, hdr_rid, ftr_rid):
    sp = copy.deepcopy(tpl.sectpr)
    for e in list(sp):
        if e.tag in (q("w:headerReference"), q("w:footerReference"), q("w:pgNumType"), q("w:titlePg")):
            sp.remove(e)
    h = etree.Element(q("w:headerReference")); h.set(q("w:type"), "default"); h.set(q("r:id"), hdr_rid)
    f = etree.Element(q("w:footerReference")); f.set(q("w:type"), "default"); f.set(q("r:id"), ftr_rid)
    sp.insert(0, f); sp.insert(0, h)
    pg = etree.Element(q("w:pgNumType")); pg.set(q("w:start"), "1")
    cols = sp.find(q("w:cols"))
    (cols.addprevious(pg) if cols is not None else sp.append(pg))
    return sp


# ── 본문 손질 ───────────────────────────────────────────────────────────────
def is_heading(p, raw):
    """장·조(제목만 있는 줄)·부칙·■ 제목. 부칙의 '제 1 조 (시행일)  이 규정은 …'처럼 본문이 붙은 조는 제목으로 보지 않는다
    — 부칙 안에서도 쪽이 갈릴 수 있게(부칙 제목은 제1조와, 제정란은 마지막 조와만 묶인다)."""
    t = raw.strip()
    return bool(CHAPTER.match(t) or ARTICLE.fullmatch(t) or BUCHIK.match(t) or t.startswith("■"))


def is_soft_heading(p, raw):
    t = raw.strip()
    return bool(t) and all_bold(p) and len(t) <= 60 and not t.endswith(".")


def _set_size(p, sz):
    for r in p.iter(q("w:r")):
        if r.find(q("w:t")) is None:
            continue
        rpr = r.find(q("w:rPr"))
        if rpr is None:
            rpr = etree.Element(q("w:rPr")); r.insert(0, rpr)
        for tag in ("w:sz", "w:szCs"):
            e = rpr.find(q(tag))
            if e is None:
                e = etree.SubElement(rpr, q(tag))
                later = {"highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang",
                         "eastAsianLayout", "specVanish", "oMath"}
                for i, ch in enumerate(rpr):
                    if etree.QName(ch).localname in later:
                        rpr.remove(e); rpr.insert(i, e); break
            e.set(q("w:val"), str(sz))


def normalize_headings(body):
    """장 제목 13.5pt·앞 22pt, 조 제목(제목만 있는 줄) 10.5pt·앞 13pt — 시안 값(CPO-001·002 등 다른 값 맞춤)."""
    for el in body:
        if not is_p(el):
            continue
        t = text(el).strip()
        if CHAPTER.match(t):
            _set_size(el, 27)
            ppr_get_or_add(el, "spacing").set(q("w:before"), "440")
        elif ARTICLE.fullmatch(t) and all_bold(el):
            _set_size(el, 21)
            sp = ppr_get_or_add(el, "spacing"); sp.set(q("w:before"), "260"); sp.set(q("w:after"), "60")


def restore_enforce_date(body, value):
    """제정란 날짜 줄 아래 '시행일 …'(옛 표지 메타표의 시행일자)."""
    for el in body:
        if not is_sign_table(el):
            continue
        for p in el.iter(q("w:p")):
            if re.match(r"^\s*20\S*\s*년", text(p)):
                np_ = copy.deepcopy(p)
                set_par_text(np_, f"시행일 {value}")
                p.addnext(np_)
                return True
    return False


def restore_forms(body, value):
    """'관련 규정 참조' 콜아웃 맨 아래 '관련 서식: …'(옛 표지 메타표 값 그대로)."""
    for el in body:
        if not is_tbl(el):
            continue
        for tc in el.iter(q("w:tc")):
            ps = tc.findall(q("w:p"))
            if ps and text(ps[0]).strip() == "관련 규정 참조":
                np_ = copy.deepcopy(ps[-1])
                set_par_text(np_, f"관련 서식: {value}")
                ppr_remove(np_, "ind")
                ps[-1].addnext(np_)
                return True
    return False


PAGE_BODY_PT = 640.0      # 본문 한 쪽 높이 어림(pt) — 이보다 큰 행·병합 묶음은 '행 나눔 금지'에서 뺀다


def _par_size(p):
    sz = max_sz(p)
    return (sz / 2.0) if sz else 10.0


def row_height(tr):
    """표 행 높이 어림(pt): 칸마다 문단 줄 수 × 줄 높이 + 문단 간격 — 가장 높은 칸."""
    best = 0.0
    for tc in tr.findall(q("w:tc")):
        w = tc.find(q("w:tcPr") + "/" + q("w:tcW"))
        width = (int(w.get(q("w:w"), "2000")) if w is not None and w.get(q("w:type"), "dxa") == "dxa" else 2000) / 20.0 - 11
        h = 0.0
        for p in tc.findall(q("w:p")):
            size = _par_size(p)
            lines = 1
            for seg in line_text(p).split("\n"):
                lines += max(1, -(-int(text_width(seg, size)) // max(int(width), 20))) - 1
            lines += line_text(p).count("\n")
            sp = p.find(q("w:pPr") + "/" + q("w:spacing"))
            extra = (int(sp.get(q("w:before"), "0") or 0) + int(sp.get(q("w:after"), "0") or 0)) / 20.0 if sp is not None else 0
            h += lines * size * 1.45 + extra
        best = max(best, h + 6)
    return best


def _tr_set(tr, tag):
    """행 속성(trPr)에 표시 넣기 — 순서: cantSplit 은 trHeight·tblHeader 앞."""
    trpr = tr.find(q("w:trPr"))
    if trpr is None:
        trpr = etree.Element(q("w:trPr")); tr.insert(1 if tr.find(q("w:tblPrEx")) is not None else 0, trpr)
    if trpr.find(q(tag)) is not None:
        return
    el = etree.Element(q(tag))
    after = {"trHeight", "tblHeader", "tblCellSpacing", "jc", "hidden", "ins", "del", "trPrChange"}
    for i, ch in enumerate(trpr):
        if etree.QName(ch).localname in after:
            trpr.insert(i, el); return
    trpr.append(el)


def keep_table_rows(tbl, long_rows, label):
    """본문 표: 모든 행 '행 나눔 금지'(한 쪽보다 큰 행은 빼고 목록에), 세로 병합 묶음은 다음 행과 함께."""
    rows = tbl.findall(q("w:tr"))
    for i, tr in enumerate(rows):
        h = row_height(tr)
        if h > PAGE_BODY_PT:
            long_rows.append(f"{label} 표 {i + 1}행(약 {h:.0f}pt)")
            continue
        _tr_set(tr, "w:cantSplit")
    # 세로 병합(vMerge restart → continue) 묶음
    i = 0
    while i < len(rows):
        starts = any(tc.find(q("w:tcPr") + "/" + q("w:vMerge")) is not None and
                     tc.find(q("w:tcPr") + "/" + q("w:vMerge")).get(q("w:val")) == "restart" for tc in rows[i].findall(q("w:tc")))
        if not starts:
            i += 1; continue
        j = i + 1
        while j < len(rows) and any(tc.find(q("w:tcPr") + "/" + q("w:vMerge")) is not None and
                                    tc.find(q("w:tcPr") + "/" + q("w:vMerge")).get(q("w:val")) in (None, "continue")
                                    for tc in rows[j].findall(q("w:tc"))):
            j += 1
        if j - i >= 2 and sum(row_height(r) for r in rows[i:j]) <= PAGE_BODY_PT:
            for tr in rows[i:j - 1]:
                for p in tr.iter(q("w:p")):
                    set_keep_next(p, True)
        i = j


CIRCLED = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳"
CLOSE_QUOTES = "”\"’」』"


def _set_bold(p):
    for r in p.iter(q("w:r")):
        if r.find(q("w:t")) is None:
            continue
        rpr = r.find(q("w:rPr"))
        if rpr is None:
            rpr = etree.Element(q("w:rPr")); r.insert(0, rpr)
        if rpr.find(q("w:b")) is None:
            b = etree.Element(q("w:b"))
            rf = rpr.find(q("w:rFonts")); rs = rpr.find(q("w:rStyle"))
            anchor = rf if rf is not None else rs
            (anchor.addnext(b) if anchor is not None else rpr.insert(0, b))


def summary_table(el):
    rows = el.findall(q("w:tr"))
    return bool(rows) and [squash(text(tc)) for tc in rows[0].findall(q("w:tc"))] == ["업무명", "주기", "예산"]


SUMMARY_W_BUDGET = (4270, 1600, 3199)   # 예산 칸에 글이 있으면 넓게(합 9069)


def tidy_summary(el):
    """제출 업무 총괄표: 통째로 한 쪽(마지막 행 빼고 다음 행과 함께), 낱말 단위 줄바꿈, 예산이 있으면 예산 칸을 넓게."""
    rows = el.findall(q("w:tr"))
    for tr in rows[:-1]:
        for p in tr.iter(q("w:p")):
            set_keep_next(p, True)
    for p in el.iter(q("w:p")):
        ppr_get_or_add(p, "wordWrap")
    budget = [text(tr.findall(q("w:tc"))[2]).strip() for tr in rows[1:] if len(tr.findall(q("w:tc"))) >= 3]
    if any(len(b) > 2 for b in budget):
        grid = el.find(q("w:tblGrid"))
        if grid is not None and len(grid.findall(q("w:gridCol"))) == 3:
            for gc, w in zip(grid.findall(q("w:gridCol")), SUMMARY_W_BUDGET):
                gc.set(q("w:w"), str(w))
            for tr in rows:
                for tc, w in zip(tr.findall(q("w:tc")), SUMMARY_W_BUDGET):
                    tcw = tc.find(q("w:tcPr") + "/" + q("w:tcW"))
                    if tcw is not None:
                        tcw.set(q("w:w"), str(w)); tcw.set(q("w:type"), "dxa")


def tidy_body(body, kind, stats):
    body[:] = convert_lists(body, stats)
    raws = [text(e) if is_p(e) else "" for e in body]
    plain = [is_p(e) and bool(r.strip()) and not CHAPTER.match(r.strip()) and not ARTICLE.match(r.strip())
             and not BUCHIK.match(r.strip()) and (r.strip()[:1] in ("■", "【") or (all_bold(e) and max_sz(e) >= 26))
             for e, r in zip(body, raws)]
    # 1. 첫 요소: 쪽 나눔 대신 앞 간격 600
    first = body[0]
    paged = any(is_p(e) and has_ppr(e, "w:pageBreakBefore") for e in body[1:])
    if is_p(first) and not paged:  # 쪽마다 나눠 짠 문서(INDEX)는 첫 쪽 나눔을 그대로 둔다
        ppr_remove(first, "pageBreakBefore")
        ppr_get_or_add(first, "spacing").set(q("w:before"), "600")
    # 2. 말머리 기호(목록이 아닌 것) — 표 칸 안 → 는 남긴다
    for el in body:
        for p in ([el] if is_p(el) else list(el.iter(q("w:p")))):
            for sym in strip_leading(p, arrow=is_p(el)):
                stats[sym] = stats.get(sym, 0) + 1
    normalize_headings(body)
    if is_p(first) and not paged:
        ppr_get_or_add(first, "spacing").set(q("w:before"), "600")
    # 3. keepNext — 장·조 제목, 표 바로 앞 안내 문단(사이 빈 문단 포함)에만
    n = len(body)
    for i, el in enumerate(body):
        if not is_p(el):
            continue
        if is_heading(el, raws[i]) or is_soft_heading(el, raws[i]):
            set_keep_next(el, True); continue   # 장·조 제목, 굵은 소제목('7. 성례' 등)
        j = i + 1
        while j < n and is_empty_p(body[j]):
            j += 1
        before_tbl = j < n and is_tbl(body[j])
        if is_empty_p(el):
            k = i - 1
            while k >= 0 and is_empty_p(body[k]):
                k -= 1
            prev_glued = k >= 0 and is_p(body[k]) and keep_next_on(body[k])
            set_keep_next(el, prev_glued and (before_tbl or is_heading(body[k], raws[k]) or is_soft_heading(body[k], raws[k])))
        else:
            set_keep_next(el, before_tbl)
    # 3-1. 콜아웃(1칸 표) 제목: 칸 첫 문단이 굵은 짧은 제목이면 다음 문단과 함께
    for el in body:
        if not is_tbl(el):
            continue
        for tc in el.iter(q("w:tc")):
            ps = [x for x in tc.findall(q("w:p")) if text(x).strip()]
            if len(ps) >= 2 and is_soft_heading(ps[0], text(ps[0])) and len(text(ps[0]).strip()) <= 40:
                set_keep_next(ps[0], True)
    # 3-2. 체크리스트 제목(본문 짧은 줄 바로 뒤가 ☐ 목록) → 굵게 + 다음 문단과 함께
    for i, el in enumerate(body):
        if not is_p(el):
            continue
        t = text(el).strip()
        if not t or len(t) > 30 or t.endswith(".") or t[:1] in CIRCLED + "☐" or re.match(r"^\d+\.", t):
            continue
        j = i + 1
        while j < n and is_empty_p(body[j]):
            j += 1
        if j < n and is_p(body[j]) and text(body[j]).strip().startswith("☐"):
            if not all_bold(el):
                _set_bold(el); stats["체크리스트 제목 굵게"] = stats.get("체크리스트 제목 굵게", 0) + 1
            set_keep_next(el, True)
    # 3-3. 하위 호를 거느린 항(①… 다음 줄이 '1.'·'가.')은 다음 문단과 함께
    for i, el in enumerate(body):
        if is_p(el) and text(el).strip()[:1] in CIRCLED:
            j = i + 1
            while j < n and is_empty_p(body[j]):
                j += 1
            if j < n and is_p(body[j]) and re.match(r"^\s*(\d+\.|[가-하]\.)\s", text(body[j])):
                set_keep_next(el, True)
    # 3-4. 닫는 따옴표로 끝나는 문단은 낱말 단위 줄바꿈(따옴표만 홀로 다음 줄로 가지 않게)
    for el in body:
        for p in ([el] if is_p(el) else list(el.iter(q("w:p")))):
            t = line_text(p).strip()
            if len(t) > 10 and t[-1:] in CLOSE_QUOTES:
                ppr_get_or_add(p, "wordWrap")
    # 4. 제출 업무 총괄표
    for el in body:
        if is_tbl(el) and summary_table(el):
            tidy_summary(el)
    # 4-1. 본문 표 행은 쪽 경계에서 쪼개지지 않게(제정란 표는 아래에서 따로)
    for k, el in enumerate(body):
        if is_tbl(el) and not is_sign_table(el):
            keep_table_rows(el, stats.setdefault("_long_rows", []), stats.get("_label", ""))
    # 5. 제정란은 앞 내용과 함께(제정란만 마지막 쪽에 남지 않게)
    for i, el in enumerate(body):
        if not is_sign_table(el):
            continue
        k = i - 1
        while k >= 0 and is_empty_p(body[k]):
            set_keep_next(body[k], True); k -= 1
        if k < 0:
            continue
        if is_p(body[k]):
            set_keep_next(body[k], True)
            ppr_get_or_add(body[k], "keepLines")   # 끝 문단은 통째로 — 마지막 한 줄만 제정란과 남지 않게
        elif is_tbl(body[k]):
            last = body[k].findall(q("w:tr"))[-1]
            trpr = last.find(q("w:trPr"))
            if trpr is None:
                trpr = etree.Element(q("w:trPr")); last.insert(1 if last.find(q("w:tblPrEx")) is not None else 0, trpr)
            if trpr.find(q("w:cantSplit")) is None:
                trpr.insert(0, etree.Element(q("w:cantSplit")))
            for p in last.iter(q("w:p")):
                set_keep_next(p, True)
    return plain


# ── 스타일 ──────────────────────────────────────────────────────────────────
def ensure_styles(styles, tpl):
    by_name = {s.find(q("w:name")).get(q("w:val")): s for s in styles.findall(q("w:style")) if s.find(q("w:name")) is not None}
    ids = {s.get(q("w:styleId")) for s in styles.findall(q("w:style"))}
    out = {}
    for name, want, src in ((TOC_STYLE_NAME, TOC_STYLE_ID, tpl.toc_style), (GRID_STYLE_NAME, GRID_STYLE_ID, tpl.grid_style)):
        if name in by_name:
            out[name] = by_name[name].get(q("w:styleId")); continue
        sid = want
        while sid in ids:
            sid += "X"
        st = copy.deepcopy(src); st.set(q("w:styleId"), sid)
        if name == GRID_STYLE_NAME:
            deft = next((s.get(q("w:styleId")) for s in styles.findall(q("w:style"))
                         if s.get(q("w:type")) == "table" and s.get(q("w:default")) in ("1", "true")), None)
            b = st.find(q("w:basedOn"))
            if deft and b is not None:
                b.set(q("w:val"), deft)
            elif b is not None:
                st.remove(b)
        for e in st.findall(q("w:rsid")):
            st.remove(e)
        styles.append(st); ids.add(sid); out[name] = sid
    return out


class AlreadyNewFormat(ValueError):
    """입력이 이미 새 양식(시안 C)이다 — 다시 바꾸지 않는다."""


def is_new_format(parts):
    """쪽 머리 표(머리말에 '문서번호'·'담당부서' 칸)나 '목차 줄' 스타일·'제·개정 이력' 제목이 있으면 새 양식."""
    styles = parts.get("word/styles.xml", b"")
    if TOC_STYLE_NAME.encode() in styles:
        return True
    for n, data in parts.items():
        if re.match(r"word/s*header\d+\.xml$", n) and "문서번호".encode() in data and "담당부서".encode() in data:
            return True
    doc = etree.fromstring(parts["word/document.xml"])
    return any(text(p).strip() == "제·개정 이력" for p in doc.find(q("w:body")).findall(q("w:p")))


# ── 변환 ────────────────────────────────────────────────────────────────────
def convert(src, dst, tpl=None, log=print):
    src, dst = Path(src), Path(dst)
    tpl = tpl or Template()
    name = src.name
    kind, code = doc_kind(name), doc_code(name)
    prefix = code.split("-")[0] if kind == "dept" else code
    dept = src.parent.name if kind == "dept" else REG_DEPT.get(code, "")
    if src.resolve() == dst.resolve():
        raise ValueError(f"입력과 출력이 같은 파일입니다 — 덮어쓰지 않습니다: {src}")
    z = zipfile.ZipFile(src)
    parts = {n: z.read(n) for n in z.namelist()}
    if is_new_format(parts):
        raise AlreadyNewFormat(f"이미 새 양식(시안 C)입니다 — 변환하지 않습니다: {src.name}")
    doc = etree.fromstring(parts["word/document.xml"])
    body_el = doc.find(q("w:body"))
    rels = etree.fromstring(parts["word/_rels/document.xml.rels"])
    styles = etree.fromstring(parts["word/styles.xml"])
    ct = etree.fromstring(parts["[Content_Types].xml"])
    old_sect = body_el.find(q("w:sectPr"))

    units, hist = parse(list(body_el), kind, dept)
    hname = old_header_name(z, rels)
    style_ids = ensure_styles(styles, tpl)

    # 바닥글: 옛 기본 바닥글 하나만 남긴다
    rid_target = {r.get("Id"): r for r in rels}
    ftr_rid = next(f.get(q("r:id")) for f in old_sect.findall(q("w:footerReference")) if f.get(q("w:type")) in (None, "default"))
    keep_footer = rid_target[ftr_rid].get("Target")
    drop_parts = set()
    for r in list(rels):
        if r.get("Type") in (HDR_TYPE, FTR_TYPE) and not (r.get("Type") == FTR_TYPE and r.get("Id") == ftr_rid):
            drop_parts.add("word/" + r.get("Target")); rels.remove(r)
    for o in list(ct):
        if o.get("PartName") and o.get("PartName").lstrip("/") in drop_parts:
            ct.remove(o)
    for p in list(parts):
        if p in drop_parts or any(p == f"word/_rels/{Path(d).name}.rels" for d in drop_parts):
            del parts[p]

    stats, report = {}, []
    new_children = []
    writer_default_reg = WRITER_TITLE.get(code, dept)
    for k, u in enumerate(units):
        last = k == len(units) - 1
        m = u["meta"]
        ucode = m.get("문서번호", code)
        title = unit_title(u, hname) or ucode
        hdr_name = title.split("\n")[-1]
        parent = OVERRIDE.get(prefix, {}).get("상위문서", {}).get(ucode) or m.get("상위문서") or "—"
        vals = {"label": LABEL[kind], "code": ucode, "name": hdr_name, "parent": parent,
                "parent_items": parent_items(parent, prefix),
                "date": norm_meta_date(m.get("제정일자", "")), "dept": dept or "—"}
        hpart = f"header{k + 1}.xml"
        while f"word/{hpart}" in parts:
            hpart = "s" + hpart
        parts[f"word/{hpart}"] = build_header(tpl, vals)
        hrid = f"rIdSianHdr{k + 1}"
        rel = etree.SubElement(rels, q("pr:Relationship")); rel.set("Id", hrid); rel.set("Type", HDR_TYPE); rel.set("Target", hpart)
        ov = etree.SubElement(ct, q("ct:Override")); ov.set("PartName", f"/word/{hpart}"); ov.set("ContentType", HDR_CT)

        # 제목 묶음
        tb = [copy.deepcopy(e) for e in tpl.title_block]
        set_par_text(tb[1], title)
        dm = re.search(r"개정안초안_(\d{4})(\d{2})(\d{2})", name)
        if dm:   # 구분용 표시 한 줄(옛 문서에 없던 글자 — 글자 대조에서 허용 항목)
            sub = copy.deepcopy(tb[1])
            set_par_text(sub, f"개정안 초안 ({dm.group(1)}. {dm.group(2)}. {dm.group(3)}.)")
            for r in sub.iter(q("w:rPr")):
                for b in r.findall(q("w:b")) + r.findall(q("w:bCs")):
                    r.remove(b)
                for sz in r.findall(q("w:sz")) + r.findall(q("w:szCs")):
                    sz.set(q("w:val"), "24")
            ppr_get_or_add(tb[1], "spacing").set(q("w:after"), "120")
            tb.insert(2, sub)
        new_children += tb
        new_children += u["extras"]
        # 제·개정 이력
        if hist:
            writer_default = (signer_title(u["body"]) or f"{dept}장") if kind == "dept" else writer_default_reg
            rows = hist_rows(hist, kind, prefix, writer_default)
            hh = copy.deepcopy(tpl.hist_head)
            hn = copy.deepcopy(tpl.hist_note); set_par_text(hn, strip_leading_text(hist["note"]))
            new_children += [hh, hn, build_hist_table(tpl, rows, max(2, 5 - len(rows)))]
            report.append((ucode, vals, rows))
        else:
            report.append((ucode, vals, None))
        # 목차 + 본문
        body = u["body"]
        stats["_label"] = ucode
        plain = tidy_body(body, kind, stats)
        if kind == "reg" and m.get("시행일자"):
            if restore_enforce_date(body, m["시행일자"]):
                stats["시행일 줄"] = stats.get("시행일 줄", 0) + 1
        if code in RESTORE_FORMS and m.get("관련서식"):
            if restore_forms(body, m["관련서식"]):
                stats["관련 서식 줄"] = stats.get("관련 서식 줄", 0) + 1
        toc = build_toc(tpl, body, plain)
        for p in toc:
            p.find(q("w:pPr") + "/" + q("w:pStyle")).set(q("w:val"), style_ids[TOC_STYLE_NAME])
        new_children += [copy.deepcopy(tpl.toc_head)] + toc + body
        sp = build_sectpr(tpl, hrid, ftr_rid)
        if last:
            new_children.append(copy.deepcopy(tpl.end_par))
            final_sect = sp
        else:
            sp_par = copy.deepcopy(tpl.sect_par)
            old = sp_par.find(q("w:pPr") + "/" + q("w:sectPr"))
            old.addprevious(sp); old.getparent().remove(old)
            new_children.append(sp_par)
    for t in new_children:
        if is_tbl(t):
            st = t.find(q("w:tblPr") + "/" + q("w:tblStyle"))
            if st is not None and st.get(q("w:val")) == GRID_STYLE_ID:
                st.set(q("w:val"), style_ids[GRID_STYLE_NAME])
    for ch in list(body_el):
        body_el.remove(ch)
    for ch in new_children:
        body_el.append(ch)
    body_el.append(final_sect)

    parts["word/document.xml"] = etree.tostring(doc, xml_declaration=True, encoding="UTF-8", standalone=True)
    parts["word/styles.xml"] = etree.tostring(styles, xml_declaration=True, encoding="UTF-8", standalone=True)
    parts["word/_rels/document.xml.rels"] = etree.tostring(rels, xml_declaration=True, encoding="UTF-8", standalone=True)
    parts["[Content_Types].xml"] = etree.tostring(ct, xml_declaration=True, encoding="UTF-8", standalone=True)
    for p in list(parts):
        if FONT_PART.match(p):
            parts[p], _ = normalize_xml(parts[p])
    dst.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as out:
        order = ["[Content_Types].xml"] + [p for p in parts if p != "[Content_Types].xml"]
        for p in order:
            out.writestr(p, parts[p])
    return {"units": len(units), "symbols": stats, "report": report, "dropped": [d for u in units for d in u["dropped"]],
            "extras": sum(len(u["extras"]) for u in units), "footer": keep_footer}


# ── 본문 글자 대조 ──────────────────────────────────────────────────────────
# 변환 규칙을 글자 수준에서 따로 다시 적용해 '옛 글자 → 기대 글자'를 만들고, 새 문서 글자와 문단 단위로 견준다.
def _entries(els, body_level_key="body"):
    """(묶음 자리, 문단 글자, 본문 문단인가) — 묶음 자리는 본문 또는 표 칸 하나."""
    out = []
    for e in els:
        if is_p(e):
            out.append((body_level_key, line_text(e), True))
        else:
            for tc in e.iter(q("w:tc")):
                for p in tc.findall(q("w:p")):
                    out.append((id(tc), line_text(p), False))
    return out


def expected_texts(entries):
    """목록 나누기·번호, 말머리 기호 떼기, '(※' 정리를 글자에 적용."""
    split = []
    for key, s, body_level in entries:
        for part in split_text(s):
            split.append((key, part, body_level))
    out, i = [], 0
    while i < len(split):
        key, s, bl = split[i]
        m = BULLET_RE.match(s)
        if m:
            j = i
            while j + 1 < len(split) and split[j + 1][0] == key and BULLET_RE.match(split[j + 1][1]) \
                    and BULLET_RE.match(split[j + 1][1]).group(1) == m.group(1):
                j += 1
            group = split[i:j + 1]
            for n, (k_, g, bl_) in enumerate(group, 1):
                rest = re.sub(r"^\s*[" + LIST_BULLETS + r"][ \t　]*", "", g)
                out.append(strip_leading_text(f"{n}. {rest}" if len(group) >= 2 else rest, arrow=bl_))
            i = j + 1
            continue
        out.append(strip_leading_text(s, arrow=bl))
        i += 1
    return [t for t in out if t.strip()]


def old_body_texts(path):
    """옛 문서 글자 − 표지 기본 요소(교회명·부서명·제목·메타표·주소) − 옛 목차 − ■ 개정 이력 묶음 → 기대 글자."""
    path = Path(path)
    kind = doc_kind(path.name)
    dept = path.parent.name if kind == "dept" else REG_DEPT.get(doc_code(path.name), "")
    body = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml")).find(q("w:body"))
    units, _ = parse(list(body), kind, dept)
    out = []
    for u in units:
        out += [t for _, t, _ in _entries(u["extras"]) if t.strip()]
        out += expected_texts(_entries(u["body"]))
    return out


ALLOWED_NEW = (re.compile(r"^개정안 초안 \(\d{4}\. \d{2}\. \d{2}\.\)$"),   # 개정안 초안 구분 표시
               re.compile(r"^시행일 20"),                                        # 제정란 시행일(옛 표지)
               re.compile(r"^관련 서식: "))                                      # ADM-103 관련 서식(옛 표지)


def new_body_texts(path):
    """새 문서 글자 − 제목 묶음 − 제·개정 이력(제목·안내·표) − 목차(제목·목차 줄) − 구역 나눔 문단 − 허용된 되살림 줄."""
    z = zipfile.ZipFile(path)
    styles = etree.fromstring(z.read("word/styles.xml"))
    toc_ids = {s.get(q("w:styleId")) for s in styles.findall(q("w:style"))
               if s.find(q("w:name")) is not None and s.find(q("w:name")).get(q("w:val")) == TOC_STYLE_NAME} | {"TocLine", "ad"}
    els = [e for e in etree.fromstring(z.read("word/document.xml")).find(q("w:body")) if e.tag != q("w:sectPr")]
    out, i, n = [], 0, len(els)
    while i < n:
        i += 3   # 구역 하나: 제목 묶음 3문단으로 시작
        while i < n:
            e = els[i]
            t = text(e).strip() if is_p(e) else ""
            if is_p(e) and t == "제·개정 이력":
                i += 2  # 제목 + 안내
                continue
            if is_tbl(e) and [text(tc).strip() for tc in e.find(q("w:tr")).findall(q("w:tc"))] == HIST_HEAD:
                i += 1; continue
            if is_p(e) and t == "목차":
                i += 1
                while i < n and is_p(els[i]) and els[i].find(q("w:pPr") + "/" + q("w:pStyle")) is not None \
                        and els[i].find(q("w:pPr") + "/" + q("w:pStyle")).get(q("w:val")) in toc_ids:
                    i += 1
                continue
            if is_p(e) and e.find(q("w:pPr") + "/" + q("w:sectPr")) is not None:
                i += 1
                break
            out += [t_ for _, t_, _ in _entries([e]) if t_.strip() and not any(r.match(t_) for r in ALLOWED_NEW)]
            i += 1
    return out


def check_text(src, dst):
    a, b = old_body_texts(src), new_body_texts(dst)
    if a == b:
        return True, f"본문 글자 대조: 일치 (문단 {len(a)}개, 글자 {sum(map(len, a))}자)"
    import difflib
    diff = [l for l in difflib.unified_diff(a, b, "옛", "새", lineterm="", n=0) if not l.startswith(("---", "+++"))]
    return False, "본문 글자 대조: 불일치\n" + "\n".join("   " + l[:120] for l in diff[:30])


def main(argv):
    if argv and argv[0] == "--check":
        ok, msg = check_text(argv[1], argv[2]); print(msg); return 0 if ok else 1
    if argv and argv[0] == "--outdir":
        outdir = Path(argv[1]); pairs = [(Path(s), outdir / Path(s).name) for s in argv[2:]]
    elif len(argv) == 2:
        pairs = [(Path(argv[0]), Path(argv[1]))]
    else:
        print(__doc__); return 2
    tpl, bad = Template(), 0
    for s, d in pairs:
        try:
            r = convert(s, d, tpl)
        except AlreadyNewFormat as e:
            print(f"멈춤: {e}")
            bad += 1
            continue
        ok, msg = check_text(s, d)
        bad += not ok
        sym = " ".join(f"{k}{v}" for k, v in r["symbols"].items() if not k.startswith("_")) or "없음"
        long_rows = r["symbols"].get("_long_rows", [])
        print(f"{s.name}: 구역 {r['units']} · 바꾼 것 {sym} · 표지에서 남긴 요소 {r['extras']} · {msg}"
              + (f" · 한 쪽보다 큰 표 행(행 나눔 허용): {', '.join(long_rows)}" if long_rows else ""))
    return 1 if bad else 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
