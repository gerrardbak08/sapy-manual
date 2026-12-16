#!/usr/bin/env python3
# scripts/review1/build_download.py
"""download.html(사이트의 내려받기 쪽)의 문서 목록을 DB/ 의 실제 파일에서 다시 만든다.

문서 이름·번호는 각 docx 의 쪽 머리 표에서, 쪽 수는 PDF 에서, 용량은 파일에서 읽는다.
머리(<head>)와 스타일은 그대로 두고 <main> 안만 바꾼다. 몇 번을 돌려도 같은 결과(멱등).

사용: .venv/bin/python -m scripts.review1.build_download [--date 2026.12.16]   (저장소 맨 위 폴더에서)
"""
import argparse, re, subprocess, urllib.parse, zipfile
from pathlib import Path
from lxml import etree

ROOT = Path(__file__).resolve().parents[2]
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
q = lambda t: f"{{{W}}}{t}"

# (카드 id, 이름, 코드, 폴더, 파일 이름 앞부분)
DEPTS = [
    ("wor", "예배부", "WOR", "예배부", "WOR_"), ("fin", "재정부", "FIN", "재정부", "FIN_"),
    ("new", "새가족부", "NEW", "새가족부", "NEW_"), ("edu", "교육부", "EDU", "교육부", "EDU_"),
    ("fac", "시설관리부", "FAC", "시설관리부", "FAC_"), ("env", "환경미화부", "ENV", "환경미화부", "ENV_"),
    ("cel", "경조사부", "CEL", "경조사부", "CEL_"), ("fel", "친교봉사부", "FEL", "친교봉사부", "FEL_"),
    ("cul", "문화사역팀", "CUL", "문화사역팀", "CUL_"), ("cho", "성가대", "CHO", "성가대", "CHO_"),
    ("prs", "찬양팀", "PRS", "찬양팀", "PRS_"), ("brd", "방송팀", "BRD", "방송팀", "BRD_"),
    ("ops", "운영부", "OPS", "운영부", "OPS_"),
]
# (카드 id, 이름, 코드, 폴더, 파일 이름 앞부분, 꼬리표)
RULES = [
    ("cpo001", "교회 헌법", "CPO-001", "공통규정", "CPO-001_", ""),
    ("cpo002", "교회 정관", "CPO-002", "공통규정", "CPO-002_교회정관_사랑과평안의교회.", "현행"),
    ("cpo002d", "교회 정관 개정안", "CPO-002", "공통규정", "CPO-002_교회정관_사랑과평안의교회_개정안초안", "제직 검토용 초안"),
    ("cpo003", "목회 철학 및 사역 강령", "CPO-003", "공통규정", "CPO-003_", ""),
    ("cpo101", "제직회 운영 규정", "CPO-101", "공통규정", "CPO-101_", ""),
    ("cpo102", "직분자 임면 규정", "CPO-102", "공통규정", "CPO-102_", ""),
    ("cpo103", "교인 등록·이명 규정", "CPO-103", "공통규정", "CPO-103_", ""),
    ("adm101", "재정 관리 규정", "ADM-101", "재정부", "ADM-101_", "재정부"),
    ("adm102", "시설·자산 관리 규정", "ADM-102", "시설관리부", "ADM-102_", "시설관리부"),
    ("adm103", "감사 규정", "ADM-103", "감사부", "ADM-103_", "감사부"),
    ("index", "총괄 인덱스", "INDEX", "공통규정", "INDEX_", "전체 문서 목록"),
]


def find(folder, prefix):
    for p in sorted((ROOT / "DB" / folder).glob("*.docx")):
        if ".bak" in p.name or "backup" in p.name:
            continue
        if p.name.startswith(prefix) or (prefix.endswith(".") and p.name.startswith(prefix[:-1]) and "개정안" not in p.name):
            return p
    raise FileNotFoundError(f"{folder}/{prefix}")


def sections(docx):
    """구역마다 (문서번호, 이름) — 쪽 머리 표에서."""
    z = zipfile.ZipFile(docx)
    rels = {r.get("Id"): r.get("Target") for r in etree.fromstring(z.read("word/_rels/document.xml.rels"))}
    doc = etree.fromstring(z.read("word/document.xml"))
    out = []
    for sp in doc.iter(q("sectPr")):
        h = sp.find(q("headerReference"))
        if h is None:
            continue
        hx = etree.fromstring(z.read("word/" + rels[h.get(f"{{{R}}}id")]))
        cells = ["".join(x.text or "" for x in tc.iter(q("t"))).strip() for tc in hx.iter(q("tc"))]
        cells = [c for c in cells if c]
        out.append((cells[3], re.sub(r"\s*(매뉴얼|규정)$", "", cells[4]) if cells[3].startswith(("WOR", "FIN", "NEW", "EDU", "FAC", "ENV", "CEL", "FEL", "CUL", "CHO", "PRS", "BRD", "OPS")) else cells[4]))
    return out


def pages(pdf):
    out = subprocess.run(["pdfinfo", str(pdf)], capture_output=True, text=True, check=True).stdout
    return int(re.search(r"Pages:\s+(\d+)", out).group(1))


def kb(p):
    return f"{max(1, round(p.stat().st_size / 1024))}KB"


def href(p):
    return urllib.parse.quote(p.relative_to(ROOT).as_posix())


def buttons(docx):
    pdf = docx.with_suffix(".pdf")
    return (f'    <div class="acts">\n'
            f'      <a class="btn pdf" href="{href(pdf)}" target="_blank" rel="noopener">PDF로 보기 <small>{kb(pdf)}</small></a>\n'
            f'      <a class="btn word" href="{href(docx)}" download>Word 받기 <small>{kb(docx)}</small></a>\n'
            f'    </div>\n')


def card(cid, title, code, subs, meta, docx):
    lis = "".join(f'<li><span class="sc">{c}</span>{n}</li>' for c, n in subs)
    ul = f'    <ul class="subs">{lis}</ul>\n' if subs else ""
    return (f'  <article class="dept" id="{cid}">\n    <header class="dept-head">\n      <h2>{title}</h2>\n'
            f'      <span class="code">{code}</span>\n    </header>\n{ul}'
            f'    <p class="meta">{meta}</p>\n{buttons(docx)}  </article>\n')


CSS_ADD = ".sec-title { font-size:13px; font-weight:700; color:var(--navy); letter-spacing:-0.02em; margin:26px 2px 10px; }\n.sec-title:first-child { margin-top:0; }\n"


def build(date):
    cards_d, cards_r, nsub = [], [], 0
    for cid, name, code, folder, prefix in DEPTS:
        d = find(folder, prefix)
        subs = sections(d)
        nsub += len(subs)
        cards_d.append(card(cid, name, code, subs, f"{pages(d.with_suffix('.pdf'))}쪽 · {date} 수정", d))
    for cid, name, code, folder, prefix, tag in RULES:
        d = find(folder, prefix) if "개정안" in prefix or not prefix.endswith(".") else find(folder, prefix)
        meta = " · ".join(x for x in (tag, f"{pages(d.with_suffix('.pdf'))}쪽", f"{date} 수정") if x)
        cards_r.append(card(cid, name, code, [], meta, d))
    nrules = len({c for _, _, c, *_ in RULES if c != "INDEX"})
    jump = "".join(f'<a href="#{c[0]}">{c[1]}</a>' for c in DEPTS) + "".join(f'<a href="#{c[0]}">{c[1]}{"(초안)" if c[0]=="cpo002d" else ""}</a>' for c in RULES)
    return nsub, nrules, cards_d, cards_r, jump


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--date", default="2026.12.16")
    a = ap.parse_args()
    html_path = ROOT / "download.html"
    html = html_path.read_text(encoding="utf8")
    nsub, nrules, cards_d, cards_r, jump = build(a.date)
    main_html = f'''<main class="page">
  <section class="hero">
    <div class="hero-eyebrow">매뉴얼·규정 · 검토 배포</div>
    <h1 class="hero-title">우리 부서 매뉴얼을 확인해 주세요</h1>
    <p class="hero-desc"><span>제출해 주신 업무 내용을 반영해 부서별 매뉴얼 초안을 만들었습니다.</span><span>담당 부서 문서를 열어 실제 운영과 다른 부분이 있는지 살펴봐 주세요.</span><span>교회 규정(헌법·정관·운영규정)도 함께 올렸습니다.</span></p>
  </section>

  <div class="stats">
    <div class="stat"><b>{len(DEPTS)}</b><span>부서·팀 매뉴얼</span></div>
    <div class="stat"><b>{nsub}</b><span>하위 매뉴얼</span></div>
    <div class="stat"><b>{nrules}</b><span>규정</span></div>
  </div>

  <p class="notice"><strong>제정 전 검토본입니다.</strong> 휴대폰에서는 <strong>PDF로 보기</strong>가 편하고, 문서에 직접 고쳐 적으시려면 <strong>Word 받기</strong>를 눌러 주세요. 고칠 내용은 Word 파일에서 직접 수정하시고, 수정 완료 후에는 박찬욱 집사에게 전달해 주시기 바랍니다. 정관 개정안은 제직 검토용 초안이며, 의결 전에는 현행 정관이 유효합니다.</p>

  <nav class="jump" aria-label="바로가기">{jump}</nav>

  <div class="list">
  <h2 class="sec-title">부서·팀 매뉴얼</h2>
{"".join(cards_d)}  <h2 class="sec-title">규정</h2>
{"".join(cards_r)}  </div>
</main>'''
    html = re.sub(r'<main class="page">.*?</main>', lambda m: main_html, html, flags=re.S)
    if ".sec-title" not in html:
        html = html.replace("</style>", CSS_ADD + "</style>", 1)
    html_path.write_text(html, encoding="utf8")
    print(f"download.html 갱신: 부서·팀 {len(DEPTS)} · 하위 매뉴얼 {nsub} · 규정 {nrules} · 카드 {len(DEPTS)+len(RULES)}")


if __name__ == "__main__":
    main()
