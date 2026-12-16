#!/usr/bin/env python3
# scripts/review1/consistency_check.py
"""문서끼리 앞뒤가 맞는지 세는 검사(읽기만 한다).

사용: .venv/bin/python -m scripts.review1.consistency_check [--json 결과.json] [--with-cho] [--dir <폴더>]   (저장소 맨 위 폴더에서)
      --dir 를 주면 DB/ 대신 그 폴더의 *.docx 를 검사한다(새 양식 변환 결과 등).

본문(document.xml) 글자와 함께 머리말도 읽는다. 새 양식(시안 C)은 표지가 없고 문서 번호·상위 문서가
쪽 머리 표(머리말 표)에만 있으므로, 머리말 표의 칸 글자를 한 줄씩 본문 줄 앞에 붙여 검사한다.

검사 4가지
  1. 없는 문서 번호를 가리키는 참조  예) FIN-203 (감사규정 ADM-103 으로 옮겨 감)
  2. 정의되지 않은 서식 번호         예) 어느 문서도 '서식 목록'에 두지 않은 FIN-F09
  3. 옛 이름·옛 사실 표현            예) 노회, 집사회, 감사팀, 교육팀, 4주 과정 새가족 교육
  4. 파일 이름의 문서 번호 범위 ↔ 본문에 실제로 있는 문서 번호
결과 마지막 줄: '일치 검사: 문제 N' (0 이면 통과). 종료 코드 0 통과 · 1 문제 있음.
"""
import json, re, sys, zipfile
from pathlib import Path
from lxml import etree
from scripts.review1.verify_manual import _lines, W

ROOT = Path(__file__).resolve().parents[2]
DOC_CODE = re.compile(r"\b([A-Z]{3})-(\d{3})\b")        # FIN-201, ADM-101, CPO-103
FORM_CODE = re.compile(r"\b([A-Z]{3})-F(\d{2})\b")      # FIN-F07, NEW-F01

# 옛 이름·옛 사실 (찾을 말, 바른 말, 이유). 근거는 docs/review-1st 의 확정 결정.
STALE = [
    (r"노회", "지방회", "하나님의성회 체계(CEL-Q6 확정)"),
    (r"집사회", "제직회", "CEL-Q1 확정"),
    (r"감사팀", "감사위원(회)", "감사부·ADM-103 체계"),
    (r"교육팀", "교육부", "공식 부서 이름"),
    (r"4주\s*(과정|집체)?\s*(새가족\s*)?교육", "1:1 성경공부 3과정", "NEW-202·CPO-103 개정안"),
    (r"FIN-203", "ADM-103", "감사 매뉴얼이 감사규정으로 이동"),
]


def base_dir():
    return Path(sys.argv[sys.argv.index("--dir") + 1]).resolve() if "--dir" in sys.argv else None


def all_docx():
    d = base_dir()
    files = sorted(d.glob("*.docx")) if d else sorted(ROOT.glob("DB/*/*.docx"))
    return [p for p in files if not re.search(r"backup|\.bak", p.name)]


def docs():
    out = []
    for p in all_docx():
        if (p.name.startswith("CHO_") or "/성가대/" in p.as_posix()) and "--with-cho" not in sys.argv:   # 성가대는 사람이 수정 중(2026-12-08) — 끝나면 --with-cho 로 함께 검사
            continue
        out.append(p)
    return out


def header_lines(p):
    """머리말 글자. 쪽 머리 표(새 양식)는 칸마다 한 줄, 옛 한 줄 머리말은 문단마다 한 줄."""
    out = []
    with zipfile.ZipFile(p) as z:
        rels = etree.fromstring(z.read("word/_rels/document.xml.rels"))
        for r in rels:
            if not r.get("Type", "").endswith("/header"):
                continue
            root = etree.fromstring(z.read("word/" + r.get("Target")))
            cells = list(root.iter(f"{{{W}}}tc"))
            units = cells if cells else list(root.iter(f"{{{W}}}p"))
            for u in units:   # 줄바꿈 금지 하이픈(w:noBreakHyphen)은 '-'로, 칸 안 줄바꿈은 띄어쓰기로
                t = "".join((x.text or "") if x.tag == f"{{{W}}}t" else ("-" if x.tag == f"{{{W}}}noBreakHyphen" else " ")
                            for x in u.iter(f"{{{W}}}t", f"{{{W}}}noBreakHyphen", f"{{{W}}}br")).strip()
                if t:
                    out.append(t)
    return out


def file_codes(p):
    """파일 이름에서 이 문서가 갖는 문서 번호 집합. FIN_..._201-202 → FIN-201, FIN-202."""
    m = re.match(r"([A-Z]{3})(?:-(\d{3}))?_.*?(?:_(\d{3})-(\d{3}))?_", p.name)
    if not m:
        return set()
    pre, one, a, b = m.groups()
    if one:
        return {f"{pre}-{one}"}
    if a and b:
        return {f"{pre}-{n}" for n in range(int(a), int(b) + 1)}
    return set()


def main(argv):
    problems = []
    texts = {}
    for p in docs():
        lines, _ = _lines(p)
        texts[p] = header_lines(p) + [t for t, _ in lines]   # 머리말(쪽 머리 표) 줄은 맨 앞(줄 번호 0번대)
    known = set()
    for p in all_docx():          # 문서 번호 목록은 검사에서 뺀 문서(성가대)까지 모두 넣는다
        known |= file_codes(p)
    # 서식 정의: '서식' 이 들어간 줄에서 처음 보이는 서식 번호는 정의로 본다(서식 목록·표지 '관련 서식')
    defined_forms = set()
    for p, L in texts.items():
        for t in L:
            if "서식" in t:
                defined_forms |= {f"{a}-F{n}" for a, n in FORM_CODE.findall(t)}
    for p, L in texts.items():
        rel = p.relative_to(base_dir() or ROOT).as_posix()
        own = file_codes(p)
        seen_own = set()
        for i, t in enumerate(L, 1):
            for pre, n in DOC_CODE.findall(t):
                c = f"{pre}-{n}"
                if c in own:
                    seen_own.add(c)
                elif c not in known and pre not in {"ISO"}:
                    problems.append(dict(kind="없는 문서 번호", file=rel, line=i, found=c, text=t[:80]))
            for pat, right, why in STALE:
                if "→" in t and re.search(pat + r"\s*→", t):   # 개정 이력의 '옛 → 새' 설명은 기록이므로 뺀다
                    continue
                if re.search(pat, t):
                    problems.append(dict(kind="옛 표현", file=rel, line=i, found=re.search(pat, t).group(0), fix=right, why=why, text=t[:80]))
            for a, n in FORM_CODE.findall(t):
                f = f"{a}-F{n}"
                if f not in defined_forms:
                    problems.append(dict(kind="정의 안 된 서식", file=rel, line=i, found=f, text=t[:80]))
        miss = sorted(own - seen_own)
        if own and len(own) > 1 and miss:
            problems.append(dict(kind="파일 이름 범위 ↔ 본문", file=rel, line=0, found=",".join(miss), text="파일 이름에는 있는데 본문에 이 문서 번호가 없음"))
    UPPER = ("CPO-001_", "CPO-002_")   # 헌법·정관: 공동의회 사안이라 문서만 고치지 않는다 → 보고만, 판정에서 뺀다
    for x in problems:
        if any(u in x["file"] for u in UPPER):
            x["kind"] = "상위 규범(보고만)"
    fails = [x for x in problems if x["kind"] != "상위 규범(보고만)"]
    by = {}
    for x in problems:
        by.setdefault(x["kind"], []).append(x)
    for k, v in by.items():
        print(f"[{k}] {len(v)}건")
        for x in v[:40]:
            extra = f" → {x['fix']} ({x['why']})" if "fix" in x else ""
            print(f"   {x['file']}:{x['line']}  {x['found']}{extra}  | {x['text']}")
    if "--json" in argv:
        Path(argv[argv.index("--json") + 1]).write_text(json.dumps(problems, ensure_ascii=False, indent=1))
    print(f"검사한 문서 {len(texts)}개 · 상위 규범 보고만 {len(problems) - len(fails)} · 일치 검사: 문제 {len(fails)}")
    return 0 if not fails else 1


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
