# 1차 제출본 검토 · 본파일 전체 교정 — 실행 계획

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** `1차 제출본/` 7건의 의견을 DB 본파일 5개에 반영하고, 방송팀 매뉴얼과 ADM-103 감사규정을 새로 만든다. 교정한 문서는 전체 교정하고, DB 전 문서의 글자를 검정 · 맑은 고딕으로 통일한다.

**Architecture:** 공통 도구 4개를 먼저 만들고 시험한다(`scripts/review1/`).
- 제출본 추출
- docx 문단 편집
- 글꼴 통일
- 검증

그다음 부서별 교정(Task 6~10)을 병렬로 돌린다. 신설 문서(Task 11~12)와 예배부 이식(Task 13)은 재정부 결과를 받아 이어 하고, 마지막에 전 문서 글꼴 통일 → 색인 · PDF · 화면 검수 → 최종 검증 순으로 간다.

**Tech Stack:** Python 3 `.venv` (python-docx 1.2.0, lxml 6.1.1, pytest), `pdftotext`(poppler), `soffice`(LibreOffice) PDF 변환

**설계서:** `docs/superpowers/specs/2026-12-08-1st-round-review-proofread-design.md` (결정 D1~D6)

## Global Constraints

- 작업 브랜치: `review/1st-round`. push · GitHub Pages 배포 금지(승인 뒤에만).
- `git add`는 정확한 경로만. `git add -A` · `git add .` 금지. `git commit`은 반드시 `-- <경로들>`를 붙인다. 이미 스테이징된 `og-image.png` · `og-image.svg` 삭제가 섞여 들어가지 않게 하기 위해서다.
- `1차 제출본/`은 읽기만 한다.
- 커밋되지 않은 `DB/공통규정/CPO-001_…` · `CPO-102_…` · `INDEX_…`는 Task 0의 확인 전까지 열어서 저장하지 않는다.
- python 실행은 `.venv/bin/python`.
- 글자: 전부 검정 `000000`, 글꼴은 `맑은 고딕`(ascii · hAnsi · eastAsia · cs). 크기 · 굵기는 바꾸지 않는다. 표 격자(`B0C8E0`) · 개정 이력 머리행 음영(`F2F2F2`)은 유지한다.
- 서식 표준을 지킨다.
  - 한글 단일 표기, 영문 병기 0, 이모티콘 0, 색 박스 0
  - 남기는 기호: ☐ ①②③ → ■ ✓ ※ 【 】
- 매뉴얼 본문 · 대조표 · 출력에 개인 실명 · 전화번호를 쓰지 않는다. 직책으로 적는다(예: '계수위원', '재정 담당 장로').
- 지운 문장은 반드시 변경 대조표에 원문 그대로 남긴다.
- '협의 필요' 성격의 요청은 임의로 확정하지 않는다 → `docs/review-1st/결정대기.md`.
- 본파일에 이미 있는 메모(comments.xml)는 지우지 않는다.

## 파일 구조

| 파일 | 책임 |
|---|---|
| `scripts/review1/extract_submission.py` | 제출본(docx · pdf)과 본파일을 비교한 자료(메모 표 + 문장 대조)를 md로 출력 |
| `scripts/review1/docx_ops.py` | 서식을 보존하며 문단 바꾸기 · 지우기 · 뒤에 넣기, 조 찾기, 바뀐 문장 기록 |
| `scripts/review1/font_normalize.py` | docx 안 모든 글자색 · 글꼴을 검정 · 맑은 고딕으로. 감사(audit) 함수 포함 |
| `scripts/review1/verify_manual.py` | 장 · 조 연속, 조 수, 글자색 · 글꼴, 이모티콘, 영문 병기, 스텁, 표 셀 결손 검사 → 한 줄 결과 |
| `scripts/review1/review_pdf.py` | 바뀐 문단에 형광 표시한 **부서 확인용 사본** docx → PDF |
| `tests/review1/test_*.py` | 위 도구 시험 |
| `docs/review-1st/용어집.md` | 공통 용어 |
| `docs/review-1st/<코드>_대조표.md` | 부서별 요청 → 처리 → 결과 |
| `docs/review-1st/<코드>_changes.json` | 바뀐 문장 목록(검수 PDF용, docx_ops가 기록) |
| `docs/review-1st/결정대기.md` | 결정 대기 목록 + 추천안 |
| `docs/review-1st/pdf/` | 수정 표시 PDF |

## 모델 배정 (팀장 규칙)

| Task | 모델 | 이유 |
|---|---|---|
| 1~5 도구 · 용어집 | Sonnet | 규칙이 분명한 작은 코드 |
| 6~13 문서 교정 · 신설 | Opus | 여러 규칙(원본 보존 · 이동 · 서식)을 함께 붙잡아야 함 |
| 14 글꼴 통일 실행 | Sonnet | 도구 실행과 결과 확인 |
| 16 디자인 게이트 | Opus (다른 에이전트) | 만든 쪽과 다른 검수자 |

---

### Task 0: 시작 확인과 스냅샷 (총괄 직접)

**Files:** 없음(확인만)

- [ ] **Step 1: 브랜치 · 상태 확인**

Run: `git branch --show-current && git status --short`
Expected: `review/1st-round`. 수정 표시 `M`은 CPO-001 · CPO-102 · INDEX 3개뿐. `D  og-image.*` 2개. `?? 1차 제출본/`

- [ ] **Step 2: 결정자께 확인 (체크포인트)**

질문: "커밋되지 않은 CPO-001 교회헌법 · CPO-102 직분자 임면 규정 · INDEX 총괄인덱스 수정분이 있습니다. ① 그대로 커밋해 두고 진행 ② 그 3개는 이번 작업에서 제외 — 어느 쪽인가요?" 추천은 ①입니다. 이유: 글꼴 통일과 INDEX 등재 때 그 파일을 열어야 합니다.
- ①이면: `git commit -m "공통규정 작업분 보존(작업 전 스냅샷)" -- "DB/공통규정/CPO-001_교회헌법_사랑과평안의교회.docx" "DB/공통규정/CPO-102_직분자임면규정_사랑과평안의교회.docx" "DB/공통규정/INDEX_총괄인덱스_사랑과평안의교회.docx"`
- ②이면: Task 14 · 15에서 세 파일을 대상에서 뺀다.

- [ ] **Step 3: 제출본 무결성 기록**

Run: `shasum "1차 제출본"/* > /private/tmp/claude-501/-Users-gerrard-Projects-sapy-manual/4cfda0b8-163a-48cc-8c54-f457b04bba80/scratchpad/submission.sha`
(마지막 Task 17에서 다시 대조해 '읽기만 했음'을 증명)

- [ ] **Step 4: pytest 설치**

Run: `.venv/bin/pip install -q pytest && .venv/bin/python -m pytest --version`
Expected: `pytest 8.x`

---

### Task 1: 제출본 추출 도구

**Files:**
- Create: `scripts/review1/__init__.py` (빈 파일), `scripts/review1/extract_submission.py`
- Create: `tests/review1/__init__.py` (빈 파일), `tests/review1/conftest.py`, `tests/review1/test_extract.py`

**Interfaces:**
- Produces:
  - `comments(path) -> list[dict(no:int, id:str, anchor:str, paragraph:str, comment:str)]`
  - `doc_lines(path) -> list[str]`
  - `pdf_lines(path) -> list[str]`
  - `render_report(submission, base) -> str`(md)
  - CLI `extract_submission.py <제출본> <본파일> <출력.md>`

- [ ] **Step 1: 시험 준비 파일 작성**

```python
# tests/review1/conftest.py
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
```

```python
# tests/review1/test_extract.py
from docx import Document
from scripts.review1.extract_submission import comments, doc_lines, render_report

def _make(tmp_path, name, lines, comment_on=None, note=None):
    d = Document()
    for t in lines:
        p = d.add_paragraph(t)
        if comment_on and t == comment_on:
            d.add_comment(p.runs, text=note, author="검토자")
    path = tmp_path / name
    d.save(path)
    return path

def test_comments_returns_anchor_and_body(tmp_path):
    p = _make(tmp_path, "s.docx", ["제 1 조 (목적)", "당일 입금한다."],
              comment_on="당일 입금한다.", note="삭제 요망")
    cs = comments(p)
    assert len(cs) == 1
    assert cs[0]["anchor"] == "당일 입금한다."
    assert cs[0]["comment"] == "삭제 요망"
    assert cs[0]["no"] == 1

def test_doc_lines_skips_blank(tmp_path):
    p = _make(tmp_path, "b.docx", ["가", "", "나"])
    assert doc_lines(p) == ["가", "나"]

def test_report_has_comment_table_and_diff(tmp_path):
    s = _make(tmp_path, "s.docx", ["제 1 조 (목적)", "분기 보고한다."],
              comment_on="분기 보고한다.", note="분기로 수정")
    b = _make(tmp_path, "b.docx", ["제 1 조 (목적)", "월별 보고한다."])
    md = render_report(s, b)
    assert "| 1 |" in md and "분기로 수정" in md
    assert "-월별 보고한다." in md and "+분기 보고한다." in md
```

- [ ] **Step 2: 시험 실패 확인**

Run: `.venv/bin/python -m pytest tests/review1/test_extract.py -v`
Expected: FAIL — `ModuleNotFoundError: scripts.review1.extract_submission`

- [ ] **Step 3: 구현**

```python
# scripts/review1/extract_submission.py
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
```

- [ ] **Step 4: 시험 통과 확인**

Run: `.venv/bin/python -m pytest tests/review1/test_extract.py -v`
Expected: 3 passed

- [ ] **Step 5: 실제 7건 추출**

```bash
P=.venv/bin/python; X=scripts/review1/extract_submission.py; S="1차 제출본"; O=docs/review-1st/extract
$P $X "$S/FIN_재정부매뉴얼_201-203_사랑과평안의교회_재정부 검토_261128.docx" DB/재정부/FIN_재정부매뉴얼_201-203_사랑과평안의교회.docx $O/FIN.md
$P $X "$S/EDU_교육부매뉴얼_201-204_사랑과평안의교회_20261101.docx" DB/교육부/EDU_교육부매뉴얼_201-204_사랑과평안의교회.docx $O/EDU.md
$P $X "$S/FAC_시설관리부매뉴얼_201-203_사랑과평안의교회.docx" DB/시설관리부/FAC_시설관리부매뉴얼_201-203_사랑과평안의교회.docx $O/FAC.md
$P $X "$S/PRS_방송팀매뉴얼_201-203_사랑과평안의교회.docx" DB/찬양팀/PRS_찬양팀매뉴얼_201-203_사랑과평안의교회.docx $O/BRD.md
$P $X "$S/사랑과 평안의 교회 경조사 운영 규정_rev1.docx" DB/경조사부/CEL_경조사부매뉴얼_201-203_사랑과평안의교회.docx $O/CEL.md
$P $X "$S/새가족부_매뉴얼_정리본_20261130.pdf" DB/새가족부/NEW_새가족부매뉴얼_201-203_사랑과평안의교회.docx $O/NEW.md
$P $X "$S/교회 감사 업무표준제정_240128.docx" DB/재정부/FIN_재정부매뉴얼_201-203_사랑과평안의교회.docx $O/ADM-103.md
grep -c "^| [0-9]" $O/FIN.md
```
Expected: 7개 '저장:' 줄. 마지막 줄 `47`(재정부 메모 수)

- [ ] **Step 6: 실명 가림 확인 후 커밋**

Run: `grep -n -E "집사\)|장로님께" docs/review-1st/extract/*.md | head`
여기 나온 실명은 extract 파일에서 `○○○`로 가린다(`sed -i '' 's/고강미/○○○/g; s/박명랑/○○○/g'` 등). 그런 다음:
```bash
git add scripts/review1/__init__.py scripts/review1/extract_submission.py tests/review1/__init__.py tests/review1/conftest.py tests/review1/test_extract.py docs/review-1st/extract
git commit -m "1차 검토: 제출본 추출 도구 + 7건 추출" -- scripts/review1 tests/review1 docs/review-1st/extract
```

---

### Task 2: docx 문단 편집 도구

**Files:**
- Create: `scripts/review1/docx_ops.py`, `tests/review1/test_docx_ops.py`

**Interfaces:**
- Produces:
  - `class Editor(path, code)` — 문서를 열고 바뀐 문장을 기록한다.
    - `.find(text) -> Paragraph`: 앞뒤 공백을 무시하고 정확히 한 문단. 0개나 2개 이상이면 `LookupError`
    - `.replace(old, new) -> Paragraph`: 첫 run의 서식을 유지하고 나머지 run을 비움
    - `.delete(text) -> str`: 지운 원문을 돌려줌
    - `.insert_after(anchor_text, new_text, like=None) -> Paragraph`: `like`로 준 문단의 서식을 복사하고, 없으면 anchor의 서식을 복사
    - `.article(no:int, section:int) -> Paragraph`: section은 '제 1 장'이 나온 횟수로 센 하위 매뉴얼 순번(1부터)
    - `.save(out=None)`: 저장하고 `docs/review-1st/<code>_changes.json`에 `{"changed":[새 문장...],"deleted":[원문...]}`을 덧붙여 기록

- [ ] **Step 1: 시험 작성**

```python
# tests/review1/test_docx_ops.py
import json
from docx import Document
from docx.shared import Pt, RGBColor
import pytest
from scripts.review1.docx_ops import Editor

def _doc(tmp_path):
    d = Document()
    for t in ["제 1 장  총칙", "제 1 조 (목적)", "월별 보고한다.", "제 2 조 (계수)", "당일 입금한다.",
              "제 1 장  감사", "제 1 조 (감사)", "감사한다."]:
        p = d.add_paragraph()
        r = p.add_run(t); r.font.size = Pt(12); r.font.bold = t.startswith("제")
    path = tmp_path / "m.docx"; d.save(path); return path

def test_replace_keeps_format(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    e = Editor(_doc(tmp_path), "TST")
    p = e.replace("월별 보고한다.", "분기별 보고한다.")
    assert p.text == "분기별 보고한다." and p.runs[0].font.size == Pt(12)

def test_find_missing_raises(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    e = Editor(_doc(tmp_path), "TST")
    with pytest.raises(LookupError):
        e.find("제 1 조 (목적)x")

def test_delete_and_insert_and_log(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    src = _doc(tmp_path)
    e = Editor(src, "TST")
    assert e.delete("당일 입금한다.") == "당일 입금한다."
    e.insert_after("제 2 조 (계수)", "다음 영업일까지 입금한다.")
    e.save()
    texts = [p.text for p in Document(src).paragraphs]
    assert "당일 입금한다." not in texts
    assert texts[texts.index("제 2 조 (계수)") + 1] == "다음 영업일까지 입금한다."
    log = json.loads((tmp_path / "docs/review-1st/TST_changes.json").read_text())
    assert "다음 영업일까지 입금한다." in log["changed"] and "당일 입금한다." in log["deleted"]

def test_article_by_section(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    e = Editor(_doc(tmp_path), "TST")
    assert e.article(1, section=2).text == "제 1 조 (감사)"
```

- [ ] **Step 2: 실패 확인**

Run: `.venv/bin/python -m pytest tests/review1/test_docx_ops.py -v`
Expected: FAIL — ModuleNotFoundError

- [ ] **Step 3: 구현**

```python
# scripts/review1/docx_ops.py
"""서식을 보존하며 매뉴얼 문단을 고치는 도구. 바뀐 문장은 docs/review-1st/<코드>_changes.json에 기록."""
import copy, json, re
from pathlib import Path
from docx import Document
from docx.text.paragraph import Paragraph

def _norm(s):
    return re.sub(r"\s+", " ", s).strip()

class Editor:
    def __init__(self, path, code):
        self.path, self.code = Path(path), code
        self.doc = Document(self.path)
        self.changed, self.deleted = [], []

    def _all_paragraphs(self):
        ps = list(self.doc.paragraphs)
        for t in self.doc.tables:
            for row in t.rows:
                for c in row.cells:
                    ps.extend(c.paragraphs)
        return ps

    def find(self, text):
        hits = [p for p in self._all_paragraphs() if _norm(p.text) == _norm(text)]
        uniq = {id(p._p): p for p in hits}
        if len(uniq) != 1:
            raise LookupError(f"'{text[:40]}' 문단 {len(uniq)}개 (정확히 1개여야 함)")
        return next(iter(uniq.values()))

    def replace(self, old, new):
        p = self.find(old)
        runs = p.runs
        if runs:
            runs[0].text = new
            for r in runs[1:]:
                r._r.getparent().remove(r._r)
        else:
            p.add_run(new)
        self.changed.append(new)
        return p

    def delete(self, text):
        p = self.find(text)
        original = p.text
        p._p.getparent().remove(p._p)
        self.deleted.append(original)
        return original

    def insert_after(self, anchor_text, new_text, like=None):
        anchor = self.find(anchor_text)
        model = self.find(like) if like else anchor
        new_p = copy.deepcopy(model._p)
        for child in list(new_p):
            if child.tag.endswith("}r") or child.tag.endswith("}hyperlink"):
                new_p.remove(child)
        anchor._p.addnext(new_p)
        para = Paragraph(new_p, anchor._parent)
        run = para.add_run(new_text)
        if model.runs:
            rpr = model.runs[0]._r.rPr
            if rpr is not None:
                run._r.insert(0, copy.deepcopy(rpr))
        self.changed.append(new_text)
        return para

    def article(self, no, section):
        sec = 0
        for p in self.doc.paragraphs:
            t = _norm(p.text)
            if re.match(r"^제 ?1 ?장", t):
                sec += 1
            m = re.match(r"^제 ?(\d+) ?조", t)
            if m and sec == section and int(m.group(1)) == no:
                return p
        raise LookupError(f"{section}번째 하위 매뉴얼 제{no}조 없음")

    def save(self, out=None):
        self.doc.save(out or self.path)
        log_path = Path("docs/review-1st") / f"{self.code}_changes.json"
        log_path.parent.mkdir(parents=True, exist_ok=True)
        log = json.loads(log_path.read_text()) if log_path.exists() else {"changed": [], "deleted": []}
        log["changed"] += self.changed
        log["deleted"] += self.deleted
        log_path.write_text(json.dumps(log, ensure_ascii=False, indent=1), encoding="utf-8")
        self.changed, self.deleted = [], []
```

- [ ] **Step 4: 통과 확인**

Run: `.venv/bin/python -m pytest tests/review1/test_docx_ops.py -v`
Expected: 4 passed

- [ ] **Step 5: 커밋**

`git add scripts/review1/docx_ops.py tests/review1/test_docx_ops.py && git commit -m "1차 검토: 서식 보존 문단 편집 도구" -- scripts/review1/docx_ops.py tests/review1/test_docx_ops.py`

---

### Task 3: 글꼴 · 글자색 통일 도구 (D5)

**Files:**
- Create: `scripts/review1/font_normalize.py`, `tests/review1/test_font.py`

**Interfaces:**
- Produces:
  - `normalize_xml(xml:bytes) -> tuple[bytes, int]`(바꾼 개수)
  - `normalize_docx(src, dst=None) -> int`
  - `audit_docx(path) -> dict(non_black:int, non_malgun:int)`
  - CLI `font_normalize.py <docx...>`(제자리 저장 · 개수 출력), `font_normalize.py --audit <docx...>`

- [ ] **Step 1: 시험 작성**

```python
# tests/review1/test_font.py
from docx import Document
from docx.shared import RGBColor
from scripts.review1.font_normalize import normalize_docx, audit_docx

def test_normalize_makes_black_malgun(tmp_path):
    d = Document()
    r = d.add_paragraph().add_run("제 1 장  총칙")
    r.font.color.rgb = RGBColor(0x1A, 0x3A, 0x5C); r.font.name = "Arial"
    t = d.add_table(rows=1, cols=1); t.style = "Table Grid"
    tr = t.cell(0, 0).paragraphs[0].add_run("표 글자"); tr.font.color.rgb = RGBColor(0x55, 0x55, 0x55)
    p = tmp_path / "a.docx"; d.save(p)
    assert audit_docx(p)["non_black"] >= 2
    n = normalize_docx(p)
    assert n > 0
    a = audit_docx(p)
    assert a == {"non_black": 0, "non_malgun": 0}
    assert Document(p).paragraphs[0].runs[0].font.size == r.font.size  # 크기 그대로

def test_table_border_color_untouched(tmp_path):
    d = Document(); t = d.add_table(rows=1, cols=1)
    p = tmp_path / "b.docx"; d.save(p)
    import zipfile
    before = zipfile.ZipFile(p).read("word/document.xml").count(b"w:tblBorders")
    normalize_docx(p)
    after = zipfile.ZipFile(p).read("word/document.xml").count(b"w:tblBorders")
    assert before == after
```

- [ ] **Step 2: 실패 확인**

Run: `.venv/bin/python -m pytest tests/review1/test_font.py -v`
Expected: FAIL — ModuleNotFoundError

- [ ] **Step 3: 구현**

```python
# scripts/review1/font_normalize.py
#!/usr/bin/env python3
"""docx의 모든 글자를 검정(000000) · 맑은 고딕으로 맞춘다. 크기 · 굵기 · 표 격자 · 음영은 그대로.

사용: .venv/bin/python scripts/review1/font_normalize.py <docx...>
      .venv/bin/python scripts/review1/font_normalize.py --audit <docx...>
"""
import sys, re, zipfile, shutil, tempfile
from pathlib import Path
from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
FONT, BLACK = "맑은 고딕", "000000"
PART = re.compile(r"^word/(document|styles|numbering|footnotes|endnotes|comments|header\d*|footer\d*)\.xml$")
FONT_ATTRS = ("ascii", "hAnsi", "eastAsia", "cs")
THEME_ATTRS = ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme")
COLOR_THEME = ("themeColor", "themeTint", "themeShade")

def _w(n):
    return f"{{{W}}}{n}"

def normalize_xml(xml):
    root = etree.fromstring(xml)
    n = 0
    for c in root.iter(_w("color")):
        if c.get(_w("val")) != BLACK or any(c.get(_w(a)) for a in COLOR_THEME):
            c.set(_w("val"), BLACK); n += 1
        for a in COLOR_THEME:
            c.attrib.pop(_w(a), None)
    for f in root.iter(_w("rFonts")):
        if any(f.get(_w(a)) != FONT for a in FONT_ATTRS) or any(f.get(_w(a)) for a in THEME_ATTRS):
            n += 1
        for a in THEME_ATTRS:
            f.attrib.pop(_w(a), None)
        for a in FONT_ATTRS:
            f.set(_w(a), FONT)
    for rpr in root.iter(_w("rPr")):
        if rpr.find(_w("rFonts")) is None:
            el = etree.Element(_w("rFonts"))
            for a in FONT_ATTRS:
                el.set(_w(a), FONT)
            rpr.insert(0, el); n += 1
    dd = root.find(f"{_w('docDefaults')}/{_w('rPrDefault')}/{_w('rPr')}")
    if dd is not None and dd.find(_w("color")) is None:
        c = etree.SubElement(dd, _w("color")); c.set(_w("val"), BLACK); n += 1
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True), n

def normalize_docx(src, dst=None):
    src = Path(src); dst = Path(dst or src); total = 0
    with zipfile.ZipFile(src) as zin, tempfile.NamedTemporaryFile(delete=False, suffix=".docx") as tmp:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if PART.match(item.filename):
                    data, n = normalize_xml(data); total += n
                zout.writestr(item, data)
    shutil.move(tmp.name, dst)
    return total

def audit_docx(path):
    nb = nm = 0
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if not PART.match(name):
                continue
            root = etree.fromstring(z.read(name))
            nb += sum(1 for c in root.iter(_w("color")) if c.get(_w("val")) != BLACK or c.get(_w("themeColor")))
            nm += sum(1 for f in root.iter(_w("rFonts"))
                      if any(f.get(_w(a)) not in (None, FONT) for a in FONT_ATTRS) or any(f.get(_w(a)) for a in THEME_ATTRS))
    return {"non_black": nb, "non_malgun": nm}

if __name__ == "__main__":
    args = sys.argv[1:]
    if args and args[0] == "--audit":
        for p in args[1:]:
            print(audit_docx(p), p)
    else:
        for p in args:
            print(normalize_docx(p), "곳 수정:", p)
```

주의: 표 격자 · 음영은 `w:color` **요소**가 아니라 `w:top/@w:color` · `w:shd/@w:fill` **속성**이다. 그래서 위 코드는 건드리지 않는다. 시험 2가 이를 확인한다.

- [ ] **Step 4: 통과 확인**

Run: `.venv/bin/python -m pytest tests/review1/test_font.py -v`
Expected: 2 passed

- [ ] **Step 5: 실제 문서 한 개로 시범 (사본)**

```bash
SP=/private/tmp/claude-501/-Users-gerrard-Projects-sapy-manual/4cfda0b8-163a-48cc-8c54-f457b04bba80/scratchpad
cp DB/재정부/FIN_재정부매뉴얼_201-203_사랑과평안의교회.docx $SP/fin_try.docx
.venv/bin/python scripts/review1/font_normalize.py --audit $SP/fin_try.docx
.venv/bin/python scripts/review1/font_normalize.py $SP/fin_try.docx
.venv/bin/python scripts/review1/font_normalize.py --audit $SP/fin_try.docx
cd $SP && soffice --headless --convert-to pdf fin_try.docx >/dev/null && pdftoppm -r 60 -png -f 1 -l 3 fin_try.pdf fin_try
```
Expected: 첫 audit는 `non_black` 300 이상, 마지막 audit는 `{'non_black': 0, 'non_malgun': 0}`. `fin_try-1.png` 등을 Read로 열어 표지 · 제목이 검정이고 깨짐이 없는지 눈으로 확인한다.

- [ ] **Step 6: 커밋**

`git add scripts/review1/font_normalize.py tests/review1/test_font.py && git commit -m "1차 검토: 글자 검정·맑은 고딕 통일 도구" -- scripts/review1/font_normalize.py tests/review1/test_font.py`

---

### Task 4: 검증 도구

**Files:**
- Create: `scripts/review1/verify_manual.py`, `tests/review1/test_verify.py`

**Interfaces:**
- Consumes: `audit_docx` (Task 3)
- Produces:
  - `check(path) -> dict`. 키:
    - `articles:int`, `sections:int`
    - `numbering_errors:list[str]`
    - `non_black:int`, `non_malgun:int`
    - `emoji:list[str]`, `english_heading:list[str]`, `stub:list[str]`
    - `cell_gaps:int`
  - `line(code, result, base_articles=None, moved=0) -> str`
  - CLI `verify_manual.py <docx> [--base <원본docx>] [--moved N]`. 문제가 있으면 종료코드 1

- [ ] **Step 1: 시험 작성**

```python
# tests/review1/test_verify.py
from docx import Document
from scripts.review1.verify_manual import check

def _doc(tmp_path, lines, name="v.docx"):
    d = Document()
    for t in lines: d.add_paragraph(t)
    p = tmp_path / name; d.save(p); return p

def test_clean_doc_passes(tmp_path):
    r = check(_doc(tmp_path, ["제 1 장  총칙", "제 1 조 (목적)", "제 2 조 (정의)",
                              "제 2 장  운영", "제 3 조 (계수)", "제 1 장  감사", "제 1 조 (목적)"]))
    assert r["articles"] == 4 and r["sections"] == 2 and r["numbering_errors"] == []

def test_numbering_gap_found(tmp_path):
    r = check(_doc(tmp_path, ["제 1 장  총칙", "제 1 조 (목적)", "제 3 조 (계수)"]))
    assert r["numbering_errors"] == ["1번째 하위 매뉴얼: 제1조 다음 제3조"]

def test_emoji_english_stub(tmp_path):
    r = check(_doc(tmp_path, ["제 1 장  총칙 Overview", "제 1 조 (목적)", "📖 말씀", "☐ 확인 ✓ ※", "작성 예정"]))
    assert r["emoji"] == ["📖 말씀"]
    assert r["english_heading"] == ["제 1 장  총칙 Overview"]
    assert r["stub"] == ["작성 예정"]

def test_allowed_english_ok(tmp_path):
    r = check(_doc(tmp_path, ["제 1 장  JESUSON 회계 프로그램", "제 1 조 (CCLI 저작권)"]))
    assert r["english_heading"] == []
```

- [ ] **Step 2: 실패 확인**

Run: `.venv/bin/python -m pytest tests/review1/test_verify.py -v`
Expected: FAIL — ModuleNotFoundError

- [ ] **Step 3: 구현**

```python
# scripts/review1/verify_manual.py
#!/usr/bin/env python3
"""매뉴얼 한 개를 검사해 한 줄 결과를 낸다.

사용: .venv/bin/python -m scripts.review1.verify_manual <docx> [--base <원본docx>] [--moved N]  (저장소 맨 위 폴더에서)
"""
import re, sys, zipfile
from lxml import etree
from scripts.review1.font_normalize import audit_docx

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
ALLOWED_EN = {"JESUSON", "CCLI", "PPT", "Tier", "www", "meslap", "com", "PDF", "USB", "PA", "DI", "CCM", "OHP"}
CODE = re.compile(r"\b[A-Z]{2,4}-F?\d{2,3}\b")
EMOJI = re.compile("[\U0001F000-\U0001FAFF\u2600-\u27BF\u2B50\u2B55\uFE0F]")
KEEP_SYMBOLS = set("☐✓※→■①②③④⑤⑥⑦⑧⑨⑩")

def _lines(path):
    root = etree.fromstring(zipfile.ZipFile(path).read("word/document.xml"))
    out = []
    for p in root.iter(f"{{{W}}}p"):
        t = "".join(x.text or "" for x in p.iter(f"{{{W}}}t")).strip()
        if t:
            out.append(t)
    return out, root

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
    lines, root = _lines(path)
    sec, last_ch, last_ar, articles, errors = 0, 0, 0, 0, []
    emoji, eng, stub = [], [], []
    for t in lines:
        ch = re.match(r"^제\s*(\d+)\s*장", t)
        ar = re.match(r"^제\s*(\d+)\s*조", t)
        if ch:
            n = int(ch.group(1))
            if n == 1:
                sec += 1; last_ch = 0; last_ar = 0
            if n != last_ch + 1:
                errors.append(f"{sec}번째 하위 매뉴얼: 제{last_ch}장 다음 제{n}장")
            last_ch = n
        if ar:
            n = int(ar.group(1)); articles += 1
            if n != last_ar + 1:
                errors.append(f"{sec}번째 하위 매뉴얼: 제{last_ar}조 다음 제{n}조")
            last_ar = n
        if any(ch_ not in KEEP_SYMBOLS for ch_ in EMOJI.findall(t)):
            emoji.append(t)
        if ch or ar:
            words = re.findall(r"[A-Za-z]{3,}", CODE.sub("", t))
            if any(w not in ALLOWED_EN for w in words):
                eng.append(t)
        if re.search(r"(작성|제출)\s*예정", t):
            stub.append(t)
    a = audit_docx(path)
    return {"articles": articles, "sections": sec, "numbering_errors": errors,
            "non_black": a["non_black"], "non_malgun": a["non_malgun"],
            "emoji": emoji, "english_heading": eng, "stub": stub, "cell_gaps": _cell_gaps(root)}

def problems(r, base_articles=None, moved=0):
    p = []
    if r["numbering_errors"]: p.append(f"번호 {len(r['numbering_errors'])}")
    if r["non_black"]: p.append(f"검정 아님 {r['non_black']}")
    if r["non_malgun"]: p.append(f"맑은고딕 아님 {r['non_malgun']}")
    for k, name in (("emoji", "이모티콘"), ("english_heading", "영문병기"), ("stub", "스텁")):
        if r[k]: p.append(f"{name} {len(r[k])}")
    if r["cell_gaps"]: p.append(f"셀 결손 {r['cell_gaps']}")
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
    for k in ("numbering_errors", "emoji", "english_heading", "stub"):
        for x in r[k]:
            print(f"  [{k}] {x}")
    sys.exit(1 if problems(r, b, a.moved) else 0)
```

- [ ] **Step 4: 통과 확인**

Run: `.venv/bin/python -m pytest tests/review1 -v`
Expected: 13 passed (1 · 2 · 3 · 4 전체)

- [ ] **Step 5: 현재 본파일 기준선 측정**

Run: `for f in DB/재정부/FIN_*사랑과평안의교회.docx DB/교육부/EDU_*교회.docx DB/시설관리부/FAC_*교회.docx DB/경조사부/CEL_*교회.docx DB/새가족부/NEW_*교회.docx; do .venv/bin/python -m scripts.review1.verify_manual "$f"; done | tee docs/review-1st/baseline.txt`
Expected: 5줄. 지금은 `검정 아님`이 문제로 나온다(정상 — Task 14에서 해결). 조 수는 FIN 32 · EDU 44 · FAC 30 · CEL 29 · NEW 39를 기준선으로 둔다.

- [ ] **Step 6: 커밋**

`git add scripts/review1/verify_manual.py tests/review1/test_verify.py docs/review-1st/baseline.txt && git commit -m "1차 검토: 매뉴얼 검증 도구 + 기준선" -- scripts/review1/verify_manual.py tests/review1/test_verify.py docs/review-1st/baseline.txt`

---

### Task 5: 공통 용어집 · 대조표 양식

**Files:**
- Create: `docs/review-1st/용어집.md`, `docs/review-1st/_대조표_양식.md`, `docs/review-1st/결정대기.md`

- [ ] **Step 1: 용어 후보 수집**

Run: `grep -h -o -E "지저스온|JESUSON|지저스 온|제정부|재정부|계수 ?위원|헌금 ?위원|담임 ?목사|제직회의?|감사 ?위원회?|감사부" docs/review-1st/extract/*.md | sort | uniq -c | sort -rn`

- [ ] **Step 2: 용어집 작성** (아래 내용 그대로. Step 1에서 새로 나온 변형은 표에 추가)

```markdown
# 공통 용어집 — 1차 검토 교정 (2026-12-08)

| 쓸 말 | 쓰지 않을 말 | 비고 |
|---|---|---|
| 재정부 | 제정부 | 오타 |
| 지저스온(JESUSON) 회계 프로그램 | 지저스 온, JesusOn | 문서에서 처음 나올 때만 괄호 병기, 이후 '지저스온' |
| 계수위원 | 계수 위원, 계수자 | 붙여 씀 |
| 헌금위원 | 헌금 위원 | 붙여 씀 |
| 담임목사 | 담임 목사, 담임목사님 | 규정 문장에 '님' 쓰지 않음 |
| 제직회 | 제직회의 | |
| 감사위원 | 감사 위원 | ADM-103 기준 |
| 분기 재정결산보고서 | 월별 재정 보고서 | 재정부 요청 반영 |
| 파일 철 또는 전자파일 | 파일 철 | 재정부 요청 반영 |
| 방송팀 | 찬양팀(방송 문서 안에서) | BRD 문서 |
```

- [ ] **Step 3: 대조표 양식 작성**

```markdown
# <코드> 변경 대조표 — 1차 검토 반영

- 제출본: `1차 제출본/<파일>` · 본파일: `DB/<부서>/<파일>`
- 요약: 요청 N건 = 반영 a · 이동 b · 결정 대기 c · 반영 안 함 d(사유 기재)

| no | 위치(하위매뉴얼 · 조) | 요청(원문) | 처리 | 결과 문장 / 이동한 곳 | 지운 원문 |
|---|---|---|---|---|---|
| 1 | 201 · 제3조 | 삭제 요망 — 당일 입금 불가 | 반영(수정) | 다음 영업일 이내 입금한다. | 당일 입금한다. |

## 전체 교정(맞춤법 · 띄어쓰기 · 문장)
| 위치 | 전 | 후 |
|---|---|---|
```

- [ ] **Step 4: 결정대기 파일 머리 작성**

```markdown
# 결정 대기 — 1차 검토

> 담임목사 · 부서 확인이 필요한 것. 매뉴얼에는 현행 문장을 유지하고 여기에 추천안을 붙였다.

| no | 문서 · 위치 | 질문 | 선택지 | 추천 | 근거 |
|---|---|---|---|---|---|
| Q1 | 방송팀 문서 코드 | 방송팀 문서 코드를 무엇으로? | BRD / MED / 기타 | BRD | 방송(Broadcast). 기존 3글자 코드 규칙 |
```

- [ ] **Step 5: 커밋**

`git add docs/review-1st/용어집.md docs/review-1st/_대조표_양식.md docs/review-1st/결정대기.md && git commit -m "1차 검토: 용어집·대조표 양식·결정대기" -- docs/review-1st/용어집.md docs/review-1st/_대조표_양식.md docs/review-1st/결정대기.md`

---

## 부서별 교정 (Task 6~10 · 서로 독립 · 병렬 가능)

각 Task의 공통 절차는 아래와 같다. Task마다 반복하는 이유는, 작업자가 자기 Task만 읽기 때문이다.

1. `docs/review-1st/extract/<코드>.md`와 본파일을 읽는다.
2. 대조표 `docs/review-1st/<코드>_대조표.md`를 양식으로 만든다. 요청을 **전부** 적고, 처리를 '반영 / 이동 / 결정 대기 / 반영 안 함(사유)' 가운데 하나로 정한다.
3. 반영은 `.venv/bin/python` 스크립트(`scratchpad`에 작성)로 `Editor`를 써서 본파일에 적용한다. 조를 지우거나 넣으면 뒤 조 번호를 다시 매긴다(`Editor.replace`로 '제 n 조' 줄 수정).
4. 전체 교정: 문서 전 문장을 읽고 맞춤법 · 띄어쓰기 · 깨진 문장 · 용어집 위반을 고친다. 대조표 '전체 교정' 표에 기록한다.
5. 개정 이력 표에 한 줄을 넣는다: `| 2 | 2026-12-08 | 1차 부서 검토 의견 반영 및 전체 교정 | 문서사역 | 담임목사 |`. 기존 차수 다음 번호로 넣는다.
6. 검증: `.venv/bin/python -m scripts.review1.verify_manual <본파일> --base <git HEAD 사본> --moved <이동한 조 수>`. 글자색 문제는 Task 14 전이므로 무시하고, 나머지는 0이어야 한다.
7. 커밋은 정확한 경로만: 본파일, 대조표, changes.json.

`git HEAD 사본` 만드는 법: `git show HEAD:"<본파일 경로>" > $SP/<코드>_head.docx` (SP = scratchpad 경로)

### Task 6: 재정부 FIN (메모 47개)

**Files:**
- Modify: `DB/재정부/FIN_재정부매뉴얼_201-203_사랑과평안의교회.docx`
- Create: `docs/review-1st/FIN_대조표.md`, `docs/review-1st/FIN_changes.json`, `docs/review-1st/moved/FIN_to_ADM-103.md`, `docs/review-1st/moved/FIN_to_WOR.md`
- Modify: `docs/review-1st/결정대기.md`

**Interfaces:**
- Consumes: `Editor` (Task 2), `check` · `line` (Task 4), `docs/review-1st/extract/FIN.md`
- Produces:
  - `moved/FIN_to_ADM-103.md`: 재정부에서 뺀 감사 장의 **원문 전체**(조 제목 · 항 · 표). Task 11이 읽는다
  - `moved/FIN_to_WOR.md`: 헌금자 준수 사항 원문. Task 13이 읽는다

- [ ] **Step 1: 대조표에 메모 47개를 모두 옮긴다** (extract/FIN.md 메모 표 → 대조표 행. 실명은 직책으로)
- [ ] **Step 2: 처리를 정한다.** 아래 표는 메모 원문에서 정한 처리다.

| 메모 성격 | 처리 |
|---|---|
| "재정감사는 감사부 업무…삭제", "재감 감사는 감사부 업무…이하 삭제", "일괄 삭제" | **이동** → `moved/FIN_to_ADM-103.md`에 원문 전체 저장 후 감사 하위 매뉴얼(감사위원회 · 정기 · 특별 감사 · 보칙) 삭제. 표지 메타표 · 업무총괄표의 감사 언급도 정정 |
| "재정부 이외 헌금하는 사람이 지켜야 하는 사항" | **이동** → `moved/FIN_to_WOR.md` |
| 당일 작성 · 당일 입금 · 당일 입력 · 2인 동시 계수 · 50만원 금고 한도 · 입금 영수증 첨부 · 여러 번 계수 | **반영(수정)**: 메모가 설명한 현행 절차로 다시 쓴다. 예: '다음 영업일 이후 담당자 일정에 따라 입금하되 금고 보관 중에는 봉인 · 기록한다' |
| "단독계수가 불가할 경우…예외사항 규정 필요" | **반영(추가)**: 해당 조에 '단독 계수 예외' 항 추가(먼저 온 위원이 준비하고, 2인 확인 서명은 계수 완료 시) |
| "월별로 편성하고 있지 않음…계수위원 2인 이상" | **반영**: '계수위원은 2인 이상으로 구성한다' |
| "분기로 수정", "분기보고서로 대체", "분기별 재정결산보고서를 교회에 보고함" | **반영** |
| "파일 철 → 파일 철 혹은 전자파일" | **반영** |
| 절기 · 일반 · 목적 헌금 정의 | **반영**: 메모 정의대로 3종 정의 항으로 다시 쓴다. 목적 외 사용은 제직회 등 협의체 협의 |
| 지출결의서 = 각 부서가 지저스온으로 작성 | **반영** |
| "예산을 사용하는 부서에서 챙겨야 할 사항" | **반영(수정)**: 부서 책임으로 바꾸고 '재정부는 예산 부족이 예상되면 협조할 수 있다'를 남긴다 |
| "예산 변경 시 제직회 보고 · 승인 내용 추가" | **반영(추가)** |
| "삭제(서식은 추후 지정 필요)" | **반영(서식번호만 삭제)** + 결정 대기 Q(서식 지정) |
| 건축 관련 "재정부 고유 업무 아님…건축위원회 협조" | **결정 대기**(옮길 문서가 없음) — 원문 유지 |
| 결재 라인 · "담임목사님 포함 ??" · "날짜는 협의 필요" · 12월 중순 결산 | **결정 대기**. 단 '12월 중순(재정 결산이 15일 이후 완료)'처럼 메모가 현행 사실을 적은 것은 반영 |
| 단순 "삭제 요망"(사유 없음) | 해당 문장이 다른 조와 겹치면 반영. 아니면 **결정 대기**에 원문과 함께 '사유 확인' |

- [ ] **Step 3: 이동할 원문을 저장한다**

```bash
SP=/private/tmp/claude-501/-Users-gerrard-Projects-sapy-manual/4cfda0b8-163a-48cc-8c54-f457b04bba80/scratchpad
git show HEAD:"DB/재정부/FIN_재정부매뉴얼_201-203_사랑과평안의교회.docx" > $SP/FIN_head.docx
mkdir -p docs/review-1st/moved
.venv/bin/python - <<'EOF'
import docx, re
d = docx.Document("/private/tmp/claude-501/-Users-gerrard-Projects-sapy-manual/4cfda0b8-163a-48cc-8c54-f457b04bba80/scratchpad/FIN_head.docx")
body = d.element.body
out, sec, on = [], 0, False
for el in body.iterchildren():
    tag = el.tag.split('}')[1]
    if tag == 'p':
        t = ''.join(x.text or '' for x in el.iter('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t')).strip()
        if re.match(r'^제\s*1\s*장', t): sec += 1
        if re.match(r'^제\s*1\s*장\s*감사위원회', t): on = True
        if t.startswith('위 매뉴얼을 제정함') or t.startswith('■ 개정 이력'): on = False
        if on and t: out.append(t)
    elif tag == 'tbl' and on:
        for tr in el.iter('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tr'):
            cells = [''.join(x.text or '' for x in tc.iter('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t')).strip() for tc in tr.iter('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}tc')]
            out.append('| ' + ' | '.join(cells) + ' |')
open('docs/review-1st/moved/FIN_to_ADM-103.md','w').write('# 재정부 매뉴얼에서 옮긴 감사 원문 (git HEAD)\n\n' + '\n'.join(out) + '\n')
print(len(out), '줄')
EOF
```
Expected: 수십 줄. 첫 줄이 `제 1 장  감사위원회`. 헌금자 준수 사항도 같은 방식으로 해당 조 원문을 `moved/FIN_to_WOR.md`에 저장한다(대조표의 해당 행 위치 사용).

- [ ] **Step 4: 반영 스크립트 작성 · 실행** (`$SP/apply_fin.py`. 대조표 '반영' 행마다 `e.replace` / `e.delete` / `e.insert_after` 한 줄씩. 감사 하위 매뉴얼은 `제 1 장  감사위원회`부터 그 하위 매뉴얼 끝까지의 body 요소를 지운다. 이때 지운 문장은 `e.deleted`에 넣는다. 마지막에 `e.save()`)
- [ ] **Step 5: 전체 교정 · 개정 이력 한 줄** (공통 절차 4 · 5)
- [ ] **Step 6: 결정 대기 추가** (Q2부터 번호를 이어서. 질문 · 선택지 · 추천 · 근거(메모 원문))
- [ ] **Step 7: 검증**

Run: `.venv/bin/python -m scripts.review1.verify_manual DB/재정부/FIN_재정부매뉴얼_201-203_사랑과평안의교회.docx --base $SP/FIN_head.docx --moved <감사 하위 매뉴얼 조 수 + 이동 조 수>`
Expected: `조 소실`, 번호, 이모티콘, 영문, 스텁, 셀 결손이 모두 0. (`검정 아님`만 남음)
그리고 대조표 요약 줄의 합이 47인지 확인한다: `grep -c "^| [0-9]" docs/review-1st/FIN_대조표.md` → 47 + 전체 교정 행 수

- [ ] **Step 8: 커밋**

`git add DB/재정부/FIN_재정부매뉴얼_201-203_사랑과평안의교회.docx docs/review-1st/FIN_대조표.md docs/review-1st/FIN_changes.json docs/review-1st/moved docs/review-1st/결정대기.md && git commit -m "재정부: 1차 검토 메모 47건 반영·감사 장 이동·전체 교정" -- DB/재정부/FIN_재정부매뉴얼_201-203_사랑과평안의교회.docx docs/review-1st/FIN_대조표.md docs/review-1st/FIN_changes.json docs/review-1st/moved docs/review-1st/결정대기.md`

### Task 7: 경조사부 CEL (rev1 운영 규정 이식)

**Files:**
- Modify: `DB/경조사부/CEL_경조사부매뉴얼_201-203_사랑과평안의교회.docx`
- Create: `docs/review-1st/CEL_대조표.md`, `docs/review-1st/CEL_changes.json`

- [ ] **Step 1:** rev1의 항목을 대조표 행으로 만든다.
  - 목적 3개
  - 참석 대상: 출석 3개월 이상, 회원이 아니어도 됨
  - 사망(본인 · …) · 결혼 범위
  - 교회가 필요하다고 판단하면 협의 후 시행
  - 절차 1~5: 문자 통보 → 검토 → 참석 / 비참석 → 미규정 사항 협의
  - 각 항목을 본파일의 해당 조와 짝짓는다.
- [ ] **Step 2:** 처리 규칙
  - 본파일에 같은 주제의 조가 있으면 값을 rev1로 바꾼다(반영 · 수정).
  - 없으면 가장 가까운 장에 새 조를 넣는다(반영 · 추가).
  - rev1에 없고 본파일에만 있는 상세는 유지한다.
  - rev1의 'a. b.' 기호는 ①②③으로 정리한다.
  - '목사나 집사회와의 협의'는 문서의 직제에 맞게 '담임목사 및 제직회와의 협의'로 쓰고, 결정 대기에 원문 표현을 확인하는 질문을 올린다.
- [ ] **Step 3:** `$SP/apply_cel.py`로 반영하고 → 전체 교정 → 개정 이력 한 줄
- [ ] **Step 4: 검증**

`git show HEAD:"DB/경조사부/CEL_경조사부매뉴얼_201-203_사랑과평안의교회.docx" > $SP/CEL_head.docx && .venv/bin/python -m scripts.review1.verify_manual DB/경조사부/CEL_경조사부매뉴얼_201-203_사랑과평안의교회.docx --base $SP/CEL_head.docx`
Expected: 조 수 ≥ 29, 나머지 0. 확인: `grep -c "3개월" <(.venv/bin/python -c "from scripts.review1.extract_submission import doc_lines;print('\n'.join(doc_lines('DB/경조사부/CEL_경조사부매뉴얼_201-203_사랑과평안의교회.docx')))")` ≥ 1

- [ ] **Step 5: 커밋**

`git add DB/경조사부/CEL_경조사부매뉴얼_201-203_사랑과평안의교회.docx docs/review-1st/CEL_대조표.md docs/review-1st/CEL_changes.json && git commit -m "경조사부: 운영 규정 rev1 반영·전체 교정" -- DB/경조사부/CEL_경조사부매뉴얼_201-203_사랑과평안의교회.docx docs/review-1st/CEL_대조표.md docs/review-1st/CEL_changes.json docs/review-1st/결정대기.md`

### Task 8: 교육부 EDU (201 · 202 반영, 203 · 204 유지)

**Files:**
- Modify: `DB/교육부/EDU_교육부매뉴얼_201-204_사랑과평안의교회.docx`
- Create: `docs/review-1st/EDU_대조표.md`, `docs/review-1st/EDU_changes.json`

- [ ] **Step 1:** `extract/EDU.md` 대조에서 `-`(본파일에만 있음)와 `+`(제출본에만 있음)를 분류한다.
  - **문장이 바뀐 쌍**(같은 조에서 `-` 한 줄과 `+` 한 줄): 반영
  - **`+`만 있는 것**(새 내용): 반영(추가)
  - **`-`만 있는 것**(제출본에 없음): 지우라는 표시가 없으므로 **유지**한다. 대조표 처리는 '유지(제출본 누락 · 삭제 표시 없음)'
  - 203 청년부 · 204 교육: 손대지 않음(전체 교정만)
- [ ] **Step 2:** 결정 대기에 추가: "교육부 제출본에 201 · 202만 있고 본파일 조항 일부가 빠져 있음 — 삭제 의도인가? 203 청년부 · 204도 검토 요청할까?" (추천: 부서에 확인. 그전까지 유지)
- [ ] **Step 3:** 반영(`$SP/apply_edu.py`) → 전체 교정 → 개정 이력
- [ ] **Step 4: 검증** `--base $SP/EDU_head.docx`(git show로 생성) → 조 ≥ 44, 나머지 0
- [ ] **Step 5: 커밋** (본파일 · 대조표 · changes.json · 결정대기.md, `-- 경로` 형식)

### Task 9: 시설관리부 FAC

**Files:** Modify `DB/시설관리부/FAC_시설관리부매뉴얼_201-203_사랑과평안의교회.docx` · Create `docs/review-1st/FAC_대조표.md`, `FAC_changes.json`

- [ ] **Step 1:** `extract/FAC.md`의 바뀐 쌍을 반영 대상으로 삼는다. `-`만 있는 것은 Task 8과 같은 규칙(유지 + 대조표 기록)으로 처리한다.
- [ ] **Step 2:** 반영 → 전체 교정 → 개정 이력
- [ ] **Step 3: 검증** `--base $SP/FAC_head.docx` → 조 ≥ 30, 나머지 0
- [ ] **Step 4: 커밋** (`-- 경로` 형식)

### Task 10: 새가족부 NEW (PDF 제출본)

**Files:** Modify `DB/새가족부/NEW_새가족부매뉴얼_201-203_사랑과평안의교회.docx` · Create `docs/review-1st/NEW_대조표.md`, `NEW_changes.json`

- [ ] **Step 1:** PDF는 줄바꿈 때문에 대조에 가짜 차이가 생긴다. `extract/NEW.md`의 `+` 줄은 이어 붙여 문장 단위로 비교한다. PDF 쪽 이미지(`pdftoppm -r 80 -png "1차 제출본/새가족부_매뉴얼_정리본_20261130.pdf" $SP/new`)도 함께 보고, 형광 · 붉은 글씨 · 손글씨 등 PDF 안의 수정 표시가 있으면 그것을 요청으로 잡는다.
- [ ] **Step 2:** 반영 → 전체 교정 → 개정 이력
- [ ] **Step 3: 검증** `--base $SP/NEW_head.docx` → 조 ≥ 39, 나머지 0
- [ ] **Step 4: 커밋** (`-- 경로` 형식)

---

### Task 11: ADM-103 감사규정 신설 (Task 6 뒤)

**Files:**
- Create: `DB/공통규정/ADM-103_감사규정_사랑과평안의교회.docx`, `docs/review-1st/ADM-103_대조표.md`

**Interfaces:**
- Consumes: `docs/review-1st/moved/FIN_to_ADM-103.md` (Task 6), `docs/review-1st/extract/ADM-103.md`

- [ ] **Step 1: 틀 복제**

표준 서식을 그대로 물려받기 위해 기존 부속 규정을 복사해 틀로 쓴다.
`cp DB/재정부/ADM-101_재정관리규정_사랑과평안의교회.docx DB/공통규정/ADM-103_감사규정_사랑과평안의교회.docx`
- [ ] **Step 2: 표지 · 머리글 · 메타표 수정** (`Editor.replace`)
  - 제목: '감사규정'
  - 문서번호: ADM-103
  - 상위문서: CPO-002 교회정관
  - 관련부서: 감사부 · 재정부
  - 제정일자: 2026-12-08(안)
  - 머리글: `사랑과평안의교회  |  감사규정  ADM-103`
- [ ] **Step 3: 본문 교체**
  - ADM-101 본문(첫 '제 1 장'부터 '위 매뉴얼을 제정함' 앞까지)을 지운다.
  - 다음 구성으로 다시 쓴다.
    - 제1장 총칙: 원문 제66조 목적 · 제67조 적격성 · 제68조 독립성
    - 제2장 감사위원회: 재정부에서 옮긴 감사위원회 조
    - 제3장 감사계획 및 절차: 원문 제69조~(내부통제 · 계정잔액 감사 · 현금과 예금 등) + 재정부 정기 감사 절차
    - 제4장 특별 감사: 재정부 특별 감사
    - 제5장 감사보고 및 조치: 원문 감사보고서 · 이행 조항
    - 제6장 보칙
  - 겹치면 더 상세한 쪽을 남기고 대조표에 기록한다.
  - 원문의 '가. ⦁' 기호는 ①② 항과 1. 2. 호로 정리한다.
- [ ] **Step 4: 개정 이력 정리**

ADM-101에서 복사된 이력 행을 지우고 `| 1 | 2026-12-08 | 제정(안) — 교회 감사 업무표준(2024-01-28)과 재정부 매뉴얼 감사 장 통합 | 문서사역 | 담임목사 |` 한 줄만 남긴다.
- [ ] **Step 5: 원문 보존 확인**

`extract/ADM-103.md`의 '+' 문장과 `moved/FIN_to_ADM-103.md`의 문장이 새 문서에 담겼는지 대조표로 전부 대응시킨다. 버린 문장은 0이어야 하고, 합친 것은 '통합'으로 표시한다.
- [ ] **Step 6: 검증** `.venv/bin/python -m scripts.review1.verify_manual DB/공통규정/ADM-103_감사규정_사랑과평안의교회.docx` → 번호 · 이모티콘 · 영문 · 스텁 · 셀 결손 0. 머리글에 'ADM-101'이 남지 않았는지: `unzip -p DB/공통규정/ADM-103_감사규정_사랑과평안의교회.docx word/header*.xml word/document.xml | grep -c "ADM-101\|재정관리규정"` → 0(상호참조로 남긴 경우만 예외, 대조표에 표시)
- [ ] **Step 7: 커밋** (`-- DB/공통규정/ADM-103_감사규정_사랑과평안의교회.docx docs/review-1st/ADM-103_대조표.md`)

### Task 12: 방송팀 매뉴얼 신설 (BRD · 코드는 결정 대기 Q1)

**Files:**
- Create: `DB/방송팀/BRD_방송팀매뉴얼_201-203_사랑과평안의교회.docx`, `docs/review-1st/BRD_대조표.md`

- [ ] **Step 1:** 제출본을 복사해 틀로 쓴다(이미 방송팀 표지임).
`mkdir -p DB/방송팀 && cp "1차 제출본/PRS_방송팀매뉴얼_201-203_사랑과평안의교회.docx" DB/방송팀/BRD_방송팀매뉴얼_201-203_사랑과평안의교회.docx`
(제출본 원본은 그대로 두고 사본만 고친다)
- [ ] **Step 2: 빼낼 것**
  - 하위 매뉴얼 '찬양 인도 철학 · 예배 찬양 흐름 · 인도자 영적 준비 · 팀 성장'을 지운다.
  - '온라인 예배 연계' 장은 방송 업무이므로 남기고, 찬양 인도 관련 문장만 뺀다.
  - 지운 것은 찬양팀 PRS 본파일에 이미 있는지 대조표에서 확인한다. 없으면 '찬양팀 이식 필요'로 결정 대기에 올린다.
- [ ] **Step 3: 고칠 것**
  - 문서번호 PRS-20x → BRD-20x, 서식번호 PRS-F0n → BRD-F0n
  - '찬양팀이 제출한' → '방송팀이 제출한'
  - 상위문서 · 관련부서(예배부 · 찬양팀) 메타표
  - 남은 하위 매뉴얼의 장 · 조 번호를 다시 매긴다
  - 개정 이력은 `| 1 | 2026-12-08 | 제정(안) — 방송팀 1차 제출본 기반 | 문서사역 | 담임목사 |`
- [ ] **Step 4: 검증** `verify_manual` → 번호 등 0. 그리고 `grep -c "PRS-\|찬양팀이 제출"` 결과가 0이어야 한다(관련부서 표기는 예외)
- [ ] **Step 5: 커밋** (`-- DB/방송팀/BRD_방송팀매뉴얼_201-203_사랑과평안의교회.docx docs/review-1st/BRD_대조표.md docs/review-1st/결정대기.md`)

### Task 13: 예배부에 헌금자 준수 사항 이식 (Task 6 뒤)

**Files:** Modify `DB/예배부/WOR_예배부매뉴얼_201-203_사랑과평안의교회.docx` · Create `docs/review-1st/WOR_대조표.md`

- [ ] **Step 1:** 예배부에서 헌금 관련 조를 찾는다: `grep -n "헌금" <(...doc_lines(WOR))`. 그 조의 항으로 `moved/FIN_to_WOR.md` 내용을 넣는다. 맞는 조가 없으면 헌금 관련 장 끝에 새 조를 넣는다.
- [ ] **Step 2:** 예배부는 미제출 부서이므로 **이식한 조항 외 문장은 고치지 않는다.** 개정 이력에는 `| n | 2026-12-08 | 재정부 매뉴얼에서 헌금자 준수 사항 이관 | 문서사역 | 담임목사 |`
- [ ] **Step 3: 검증** `--base $SP/WOR_head.docx` → 조 수 ≥ 원본, 번호 0
- [ ] **Step 4: 커밋** (`-- 경로` 형식)

---

### Task 14: DB 전 문서 글꼴 · 글자색 통일 + 서식 표준 개정

**Files:**
- Modify: `DB/**/*.docx`(`_backup_orig` 제외. Task 0에서 ②를 골랐으면 CPO-001 · CPO-102 · INDEX도 제외)
- Modify: `DESIGN.md` §2 · §3, `CLAUDE.md` 표준 서식 절

- [ ] **Step 1: 대상 목록**

Run: `find DB -name "*.docx" ! -name "*_backup_orig*" ! -name "~\$*" | sort > $SP/font_targets.txt && wc -l < $SP/font_targets.txt`
Expected: 28개 안팎(현재 25 + ADM-103 + BRD)

- [ ] **Step 2: 실행**

Run: `while IFS= read -r f; do .venv/bin/python -m scripts.review1.font_normalize "$f"; done < $SP/font_targets.txt`

- [ ] **Step 3: 전수 감사**

Run: `while IFS= read -r f; do .venv/bin/python -m scripts.review1.font_normalize --audit "$f"; done < $SP/font_targets.txt | grep -v "'non_black': 0, 'non_malgun': 0" ; echo "남은 문서 수: $?"`
Expected: 출력 없음(grep이 아무것도 못 찾아 종료코드 1)

- [ ] **Step 4: DESIGN.md 개정** (현재 파일 위에서 해당 부분만 고친다)
  - §2 폰트: `기본 폰트 맑은 고딕` 아래에 `모든 글자(제목 · 본문 · 표 · 머리글 · 바닥글)는 맑은 고딕 단일 (2026-12-08 확정)`
  - §3 색상 토큰 블록을 아래로 바꾼다:
```
글자(전부)          #000000     ← 제목 · 본문 · 표 · 머리글 모두 검정 (2026-12-08 확정)
표 격자            #B0C8E0     ← 데이터 표 테두리
배경              #FFFFFF     ← 전 영역 흰색
개정 이력 머리행     #F2F2F2     ← 유일하게 허용되는 배경 음영
```
  - 위계는 글자 크기 · 굵기로만 준다는 문장을 추가한다. 네이비 · 회색이 언급된 다른 줄(`grep -n "1A3A5C\|555555\|1A1A1A\|네이비" DESIGN.md CLAUDE.md`)도 모두 정정한다.
- [ ] **Step 5: CLAUDE.md**
  - '부서 · 문서 체계'에 방송팀 BRD(코드 확정 전 '안')와 `부속 규정: ADM-103 감사규정(공통규정)`을 추가한다.
  - 사용하지 않는 요소에 `검정 외 글자색`을 추가한다.
- [ ] **Step 6: 커밋**

목록 파일로 정확한 경로만 넘긴다:
```bash
git add -- DESIGN.md CLAUDE.md
tr '\n' '\0' < $SP/font_targets.txt | xargs -0 git add --
tr '\n' '\0' < $SP/font_targets.txt | xargs -0 git commit -m "DB 전 문서 글자 검정·맑은 고딕 통일, 서식 표준 개정" -- DESIGN.md CLAUDE.md
```

### Task 15: 총괄인덱스 등재 · PDF 재생성 · 수정 표시 PDF

**Files:**
- Modify: `DB/공통규정/INDEX_총괄인덱스_사랑과평안의교회.docx` (Task 0 ①일 때만)
- Modify: `DB/**/*.pdf` (교정 · 신설 문서)
- Create: `scripts/review1/review_pdf.py`, `docs/review-1st/pdf/*.pdf`

- [ ] **Step 1: INDEX 등재.** INDEX 문서 목록 표의 마지막 행을 복제(`copy.deepcopy(row._tr)`)해 두 행을 넣는다.
  - `ADM-103 | 감사규정 | 공통규정 | 2026-12-08(안)`
  - `BRD-201~203 | 방송팀 매뉴얼 | 방송팀 | 2026-12-08(안)`
  - 열 순서는 INDEX 표 머리행을 따른다.
- [ ] **Step 2: 검수 PDF 도구 작성**

```python
# scripts/review1/review_pdf.py
#!/usr/bin/env python3
"""부서 확인용: 교정본 사본에서 바뀐 문단을 노란 형광으로 칠해 PDF로 만든다. 본파일은 건드리지 않는다.

사용: .venv/bin/python -m scripts.review1.review_pdf <코드> <본파일.docx>
"""
import sys, json, re, shutil, subprocess, tempfile
from pathlib import Path
from docx import Document
from docx.enum.text import WD_COLOR_INDEX

def _n(s):
    return re.sub(r"\s+", " ", s).strip()

def build(code, src):
    log = json.loads(Path(f"docs/review-1st/{code}_changes.json").read_text())
    targets = {_n(t) for t in log["changed"]}
    tmpdir = Path(tempfile.mkdtemp())
    copy = tmpdir / f"{code}_수정표시.docx"
    shutil.copy(src, copy)
    d = Document(copy); hit = 0
    paras = list(d.paragraphs) + [p for t in d.tables for r in t.rows for c in r.cells for p in c.paragraphs]
    for p in paras:
        if _n(p.text) in targets:
            for r in p.runs:
                r.font.highlight_color = WD_COLOR_INDEX.YELLOW
            hit += 1
    d.save(copy)
    out = Path("docs/review-1st/pdf"); out.mkdir(parents=True, exist_ok=True)
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(out), str(copy)],
                   check=True, capture_output=True)
    print(f"{code}: 표시 {hit} / 기록 {len(targets)} → {out}/{copy.stem}.pdf")
    return hit, len(targets)

if __name__ == "__main__":
    build(sys.argv[1], sys.argv[2])
```

- [ ] **Step 3: 실행** (FIN · CEL · EDU · FAC · NEW · WOR)

Run: `.venv/bin/python -m scripts.review1.review_pdf FIN DB/재정부/FIN_재정부매뉴얼_201-203_사랑과평안의교회.docx` (나머지 5개도 같은 방식)
Expected: '표시 n / 기록 m'에서 n ≥ m × 0.9. 모자라면 표 안 문장이나 중복 문장 때문이므로 원인을 대조표에 적는다.
- [ ] **Step 4: 본 PDF 재생성** — 기존에 PDF가 있던 문서와 신설 2개: `cd DB/<부서> && soffice --headless --convert-to pdf <파일>.docx`
- [ ] **Step 5: 커밋** (INDEX · DB pdf · review_pdf.py · docs/review-1st/pdf, `-- 경로` 형식)

### Task 16: 화면 비교 · 디자인 게이트

**Files:** Create `docs/review-1st/screens/<코드>_전후.png`

- [ ] **Step 1: 전후 쪽 이미지 생성** (표지 + 첫 본문 쪽 + 바뀐 곳이 있는 쪽)

```bash
for c in FIN CEL EDU FAC NEW; do
  pdftoppm -r 70 -png -f 1 -l 3 $SP/${c}_head.pdf $SP/${c}_before   # head docx를 soffice로 pdf 변환해 둔다
  pdftoppm -r 70 -png -f 1 -l 3 <새 PDF> $SP/${c}_after
done
```
전 · 후를 나란히 붙인 이미지를 `screens/`에 저장한다(`magick`가 있으면 `+append`, 없으면 python PIL).
- [ ] **Step 2: 디자인 게이트** — 만든 쪽과 다른 검수 에이전트(Opus)에게 맡긴다. 지시: DESIGN.md(개정본) · 이 설계서 §5 기준으로 PDF 7개(교정 5 + 신설 2)를 보고 지적 목록을 낸다. 확인할 것:
  - 표지 · 메타표 · 머리글 · 바닥글 · 제정란 · 개정 이력 표
  - 글자 검정, 맑은 고딕
  - 표 깨짐, 쪽 넘김 어색함
  - 영문 · 이모티콘
- [ ] **Step 3:** 지적을 고치고 → 같은 검수자가 다시 본다(최대 2바퀴). 결과 '지적 N · 고침 N · 남김(사유)'을 `docs/review-1st/게이트.md`에 쓴다.
- [ ] **Step 4: 커밋** (`-- docs/review-1st/screens docs/review-1st/게이트.md` + 고친 문서 경로)

### Task 17: 최종 검증 · 보고

- [ ] **Step 1: 시험 전체** `.venv/bin/python -m pytest tests/review1 -q` → all passed
- [ ] **Step 2: 문서 검증 한 줄씩**

```bash
for f in DB/재정부/FIN_*교회.docx DB/경조사부/CEL_*교회.docx DB/교육부/EDU_*교회.docx DB/시설관리부/FAC_*교회.docx DB/새가족부/NEW_*교회.docx DB/예배부/WOR_*교회.docx DB/공통규정/ADM-103_*.docx DB/방송팀/BRD_*.docx; do .venv/bin/python -m scripts.review1.verify_manual "$f"; done | tee docs/review-1st/final.txt
```
Expected: 전부 `통과`. (FIN · CEL · EDU · FAC · NEW · WOR는 `--base`와 `--moved`를 붙여 소실 0까지 확인)
- [ ] **Step 3: 제출본 무결성** `shasum -c $SP/submission.sha` → 7개 모두 OK
- [ ] **Step 4: 실명 노출 검사** `grep -rn -E "고강미|박명랑" DB docs/review-1st --include=*.md; for f in $(find DB -name "*.docx" ! -name "*backup*"); do .venv/bin/python -c "from scripts.review1.extract_submission import doc_lines;import sys;t='\n'.join(doc_lines(sys.argv[1]));print(sys.argv[1]) if ('고강미' in t or '박명랑' in t) else None" "$f"; done` → 출력 없음
- [ ] **Step 5: 결정자께 보고** (한국어)
  - 부서별 '요청 N = 반영 · 이동 · 대기'
  - 검증 결과 한 줄씩
  - 전후 화면
  - 결정 대기(추천안 포함, 3개 이하로 추려서 먼저, 나머지는 결정대기.md)
  - 진척률 표
  - push · Pages 배포는 승인을 기다린다고 명시

---

## 의존 관계

```
Task 0 → 1·2·3·4·5 (병렬) → 6·7·8·9·10 (병렬)
                              6 → 11, 13
                              (제출본만 필요) → 12
6~13 완료 → 14 → 15 → 16 → 17
```
