#!/usr/bin/env python3
"""부서 확인용 PDF: 교정 전(기준 커밋)에 없던 문단을 노란 형광으로 칠해 Word로 PDF를 만든다.

본파일은 건드리지 않는다. 사본에 칠하고 PDF만 docs/review-1st/pdf/ 에 남긴다.
지운 문장은 PDF에 나오지 않으므로 부서별 대조표(docs/review-1st/<코드>_대조표.md)로 본다.

사용: .venv/bin/python -m scripts.review1.review_pdf <코드> <본파일.docx> [--base 281ffc7]
"""
import argparse, io, re, shutil, subprocess, tempfile
from pathlib import Path
from docx import Document
from docx.enum.text import WD_COLOR_INDEX
from scripts.review1.word_pdf import convert

OUT = Path("docs/review-1st/pdf")


def _n(s):
    return re.sub(r"\s+", " ", s).strip()


def _paras(doc):
    seen = set()
    for p in doc.paragraphs:
        yield p
    for t in doc.tables:
        for r in t.rows:
            for c in r.cells:
                if c._tc in seen:  # 병합 셀 중복 방지
                    continue
                seen.add(c._tc)
                yield from c.paragraphs


def build(code, src, base, base_path=None):
    old = subprocess.run(["git", "show", f"{base}:{base_path or src}"], capture_output=True, check=True).stdout
    before = {_n(p.text) for p in _paras(Document(io.BytesIO(old)))}
    with tempfile.TemporaryDirectory() as td:
        copy = Path(td) / f"{code}_수정표시.docx"
        shutil.copy(src, copy)
        d = Document(copy)
        hit = 0
        for p in _paras(d):
            t = _n(p.text)
            if t and t not in before:
                for r in p.runs:
                    r.font.highlight_color = WD_COLOR_INDEX.YELLOW
                hit += 1
        d.save(copy)
        out = convert(copy, OUT / f"{code}_수정표시.pdf")
    print(f"{code}: 바뀐·새 문단 {hit}개 표시 → {out}")
    return hit


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("code")
    ap.add_argument("docx")
    ap.add_argument("--base", default="281ffc7")
    ap.add_argument("--base-path", help="기준 판의 파일 경로가 다를 때(이름을 바꾼 문서)")
    a = ap.parse_args()
    build(a.code, a.docx, a.base, a.base_path)
