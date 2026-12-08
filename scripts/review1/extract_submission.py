#!/usr/bin/env python3
"""제출본과 본파일을 비교할 자료를 md로 뽑는다: 메모 표 + 문장 대조.

사용: .venv/bin/python scripts/review1/extract_submission.py <제출본.docx|pdf> <본파일.docx> <출력.md>
"""
import sys, zipfile, subprocess, difflib
from pathlib import Path
from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W}

def _local(el):
    return etree.QName(el).localname if isinstance(el.tag, str) else ""

def _ptext(p):
    return "".join(t.text or "" for t in p.iter(f"{{{W}}}t")).strip() if p is not None else ""

def comments(path):
    z = zipfile.ZipFile(path)
    if "word/comments.xml" not in z.namelist():
        return []
    cx = etree.fromstring(z.read("word/comments.xml"))
    bodies = {}
    for c in cx.findall("w:comment", NS):
        cid = c.get(f"{{{W}}}id")
        bodies[cid] = " / ".join(_ptext(p) for p in c.findall(".//w:p", NS) if _ptext(p))
    dx = etree.fromstring(z.read("word/document.xml"))
    opened, anchors, para_of = [], {k: [] for k in bodies}, {}
    for el in dx.iter():
        tag = _local(el)
        if tag == "commentRangeStart":
            cid = el.get(f"{{{W}}}id")
            opened.append(cid)
            p = next((a for a in el.iterancestors() if _local(a) == "p"), None)
            if p is None:
                p = el.getnext()
            para_of[cid] = _ptext(p)
        elif tag == "commentRangeEnd":
            cid = el.get(f"{{{W}}}id")
            if cid in opened:
                opened.remove(cid)
        elif tag == "t" and el.tag == f"{{{W}}}t":
            for cid in opened:
                anchors.setdefault(cid, []).append(el.text or "")
    return [{"no": i, "id": cid, "anchor": "".join(anchors.get(cid, [])).strip(),
             "paragraph": para_of.get(cid, ""), "comment": body}
            for i, (cid, body) in enumerate(bodies.items(), 1)]

def doc_lines(path):
    dx = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
    return [t for t in (_ptext(p) for p in dx.iter(f"{{{W}}}p")) if t]

def pdf_lines(path):
    out = subprocess.run(["pdftotext", "-layout", str(path), "-"],
                         capture_output=True, text=True, check=True).stdout
    return [l.strip() for l in out.splitlines() if l.strip()]

def _cell(s):
    return s.replace("|", "\\|").replace("\n", " ")

def render_report(submission, base):
    submission, base = Path(submission), Path(base)
    sub = pdf_lines(submission) if submission.suffix.lower() == ".pdf" else doc_lines(submission)
    md = [f"# 제출본 추출 — {submission.name}", "", f"- 본파일: `{base}`", ""]
    cs = [] if submission.suffix.lower() == ".pdf" else comments(submission)
    md += [f"## 메모 {len(cs)}개", ""]
    if cs:
        md += ["| no | 메모가 달린 글 | 그 문단 | 메모 |", "|---|---|---|---|"]
        md += [f"| {c['no']} | {_cell(c['anchor'])} | {_cell(c['paragraph'])} | {_cell(c['comment'])} |" for c in cs]
    md += ["", "## 문장 대조 (- 본파일 / + 제출본)", "", "```diff"]
    md += [l for l in difflib.unified_diff(doc_lines(base), sub, lineterm="", n=0)
           if not l.startswith(("---", "+++"))]
    md += ["```", ""]
    return "\n".join(md)

if __name__ == "__main__":
    s, b, o = sys.argv[1:4]
    Path(o).parent.mkdir(parents=True, exist_ok=True)
    Path(o).write_text(render_report(s, b), encoding="utf-8")
    print("저장:", o)
