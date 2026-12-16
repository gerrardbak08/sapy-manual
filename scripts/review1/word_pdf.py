#!/usr/bin/env python3
"""docx를 Microsoft Word로 PDF로 바꾼다 (맑은 고딕 내장 — 이 맥의 LibreOffice엔 맑은 고딕이 없음).

Word는 샌드박스라 자기 컨테이너 안 폴더만 묻지 않고 연다. 그래서 사본을 그 폴더로 옮겨 변환한 뒤 PDF를 가져온다.

사용: .venv/bin/python -m scripts.review1.word_pdf <docx> [<docx> ...] --outdir <폴더>
      --outdir 를 생략하면 docx 옆에 같은 이름의 .pdf 로 저장한다.
"""
import argparse, shutil, subprocess, tempfile, uuid
from pathlib import Path

WORD_DIR = Path.home() / "Library/Containers/com.microsoft.Word/Data/Documents/sapy_pdf"
SCRIPT = """
on run argv
    set inPath to item 1 of argv
    set outPath to item 2 of argv
    set docName to item 3 of argv
    tell application "Microsoft Word"
        open file name inPath
        delay 2
        -- 'active document'가 아니라 이름으로 집는다: 같은 Word에서 다른 변환이 동시에 돌면 남의 문서를 PDF로 저장·닫는 일이 생겼다
        set d to document docName
        save as d file name outPath file format format PDF
        close d saving no
    end tell
end run
"""


def convert(docx, out_pdf):
    docx, out_pdf = Path(docx), Path(out_pdf)
    WORD_DIR.mkdir(parents=True, exist_ok=True)
    key = uuid.uuid4().hex[:8]
    tmp_in = WORD_DIR / f"{key}.docx"
    tmp_out = WORD_DIR / f"{key}.pdf"
    shutil.copy(docx, tmp_in)
    with tempfile.NamedTemporaryFile("w", suffix=".applescript", delete=False) as f:
        f.write(SCRIPT)
        script = f.name
    try:
        subprocess.run(["osascript", script, str(tmp_in), str(tmp_out), tmp_in.name],
                       check=True, capture_output=True, text=True, timeout=180)
        if not tmp_out.exists():
            raise RuntimeError(f"PDF가 만들어지지 않음: {docx}")
        out_pdf.parent.mkdir(parents=True, exist_ok=True)
        shutil.move(str(tmp_out), out_pdf)
    finally:
        for p in (tmp_in, tmp_out, Path(script)):
            if p.exists():
                p.unlink()
    return out_pdf


if __name__ == "__main__":
    ap = argparse.ArgumentParser()
    ap.add_argument("docx", nargs="+")
    ap.add_argument("--outdir")
    a = ap.parse_args()
    for d in a.docx:
        d = Path(d)
        out = Path(a.outdir) / (d.stem + ".pdf") if a.outdir else d.with_suffix(".pdf")
        print("PDF:", convert(d, out))
