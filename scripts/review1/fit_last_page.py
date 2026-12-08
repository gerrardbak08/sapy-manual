#!/usr/bin/env python3
"""마지막 쪽에 개정 이력 표의 빈 행만 넘어간 문서를 바로잡는다.

Word로 PDF를 만들어 마지막 쪽에 머리글·바닥글 말고 글자가 없으면,
개정 이력 표 끝의 빈 행을 하나씩 지우고 다시 확인한다(빈 행은 최소 1개 남긴다).

사용: .venv/bin/python -m scripts.review1.fit_last_page <docx> [<docx> ...]
"""
import subprocess, sys, tempfile
from pathlib import Path
from docx import Document
from scripts.review1.word_pdf import convert

HEADER_FOOTER_MARKS = ("사랑과평안의교회", "기독교대한하나님의성회", "www.meslap.com", "도신로")


def last_page_empty(pdf):
    n = int(next(l.split()[-1] for l in subprocess.run(["pdfinfo", str(pdf)], capture_output=True,
             text=True).stdout.splitlines() if l.startswith("Pages")))
    txt = subprocess.run(["pdftotext", "-f", str(n), "-l", str(n), "-layout", str(pdf), "-"],
                         capture_output=True, text=True).stdout
    body = [l for l in txt.splitlines() if l.strip() and not any(m in l for m in HEADER_FOOTER_MARKS)
            and not l.strip().startswith("차수")]  # 반복된 개정 이력 머리행만 있는 쪽도 빈 쪽으로 본다
    return n, not body


def history_table(doc):
    for t in doc.tables:
        if [c.text.strip() for c in t.rows[0].cells][:2] == ["차수", "개정일자"]:
            return t
    return None


def fit(docx):
    docx = Path(docx)
    removed = 0
    with tempfile.TemporaryDirectory() as td:
        while True:
            pdf = convert(docx, Path(td) / "x.pdf")
            pages, empty = last_page_empty(pdf)
            if not empty:
                return pages, removed
            d = Document(docx)
            t = history_table(d)
            blanks = [r for r in t.rows[1:] if all(not c.text.strip() for c in r.cells)] if t else []
            if len(blanks) <= 1:
                return pages, removed  # 더 줄일 수 없음 — 보고만
            tr = blanks[-1]._tr
            tr.getparent().remove(tr)
            d.save(docx)
            removed += 1


if __name__ == "__main__":
    for f in sys.argv[1:]:
        pages, removed = fit(f)
        print(f"{Path(f).name}: {pages}쪽, 빈 행 {removed}개 줄임")
