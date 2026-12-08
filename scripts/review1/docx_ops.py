"""서식을 보존하며 매뉴얼 문단을 고치는 도구. 바뀐 문장은 docs/review-1st/<코드>_changes.json에 기록."""
import copy, json, re
from pathlib import Path
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.text.paragraph import Paragraph

_UNSAFE = ["hyperlink", "fldSimple", "fldChar", "instrText", "commentReference",
           "drawing", "commentRangeStart", "commentRangeEnd"]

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
        found = [n for n in _UNSAFE if p._p.find(".//" + qn("w:" + n)) is not None]
        if found:
            raise ValueError(f"replace 불가: 문단에 {', '.join(found)} 포함 (손으로 처리)")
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
        pPr = p._p.pPr
        if pPr is not None and pPr.find(qn("w:sectPr")) is not None:
            raise ValueError("구역 나눔 문단은 지울 수 없음")
        parent = p._p.getparent()
        if parent.tag == qn("w:tc") and len(parent.findall(qn("w:p"))) == 1:
            for child in list(p._p):
                if child is not pPr:
                    p._p.remove(child)
        else:
            parent.remove(p._p)
        self.deleted.append(original)
        return original

    def insert_after(self, anchor_text, new_text, like=None):
        anchor = self.find(anchor_text)
        model = self.find(like) if like else anchor
        new_p = OxmlElement("w:p")
        if model._p.pPr is not None:
            pPr = copy.deepcopy(model._p.pPr)
            for tag in ("w:sectPr", "w:ins", "w:del"):
                for el in pPr.findall(qn(tag)):
                    pPr.remove(el)
            rPr_in_pPr = pPr.find(qn("w:rPr"))
            if rPr_in_pPr is not None:
                for tag in ("w:ins", "w:del"):
                    for el in rPr_in_pPr.findall(qn(tag)):
                        rPr_in_pPr.remove(el)
            new_p.append(pPr)
        anchor._p.addnext(new_p)
        para = Paragraph(new_p, anchor._parent)
        run = para.add_run(new_text)
        for r in model._p.iter(qn("w:r")):
            if r.find(qn("w:rPr")) is not None:
                run._r.insert(0, copy.deepcopy(r.find(qn("w:rPr"))))
                break
        self.changed.append(new_text)
        return para

    def article(self, no, section):
        sec = 0
        for p in self.doc.paragraphs:
            t = _norm(p.text)
            if re.match(r"^제 ?1 ?장", t):
                sec += 1
            m = re.match(r"^제 ?(\d+) ?조 ?\(", t)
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
