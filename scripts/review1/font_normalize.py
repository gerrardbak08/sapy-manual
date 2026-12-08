#!/usr/bin/env python3
"""docx의 모든 글자를 검정(000000) · 맑은 고딕으로 맞춘다. 크기 · 굵기 · 표 격자 · 음영은 그대로.

사용: .venv/bin/python scripts/review1/font_normalize.py <docx...>
      .venv/bin/python scripts/review1/font_normalize.py --audit <docx...>
"""
import sys, os, re, zipfile, tempfile, shutil
from pathlib import Path
from lxml import etree

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
FONT, BLACK = "맑은 고딕", "000000"
PART = re.compile(r"^word/(document|styles|numbering|footnotes|endnotes|comments|header\d*|footer\d*)\.xml$")
FONT_ATTRS = ("ascii", "hAnsi", "eastAsia", "cs")
THEME_ATTRS = ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme")
COLOR_THEME = ("themeColor", "themeTint", "themeShade")

RPR_ORDER = ("rStyle rFonts b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint "
             "noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect "
             "bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath").split()

def _w(n):
    return f"{{{W}}}{n}"

def normalize_xml(xml):
    root = etree.fromstring(xml)
    n = 0
    for c in root.iter(_w("color")):
        if c.getparent() is None or c.getparent().tag != _w("rPr"):
            continue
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
            rs = rpr.find(_w("rStyle"))
            rpr.insert(0 if rs is None else list(rpr).index(rs) + 1, el); n += 1
    dd = root.find(f"{_w('docDefaults')}/{_w('rPrDefault')}/{_w('rPr')}")
    if dd is not None and dd.find(_w("color")) is None:
        c = etree.Element(_w("color")); c.set(_w("val"), BLACK)
        later = set(RPR_ORDER[RPR_ORDER.index("color") + 1:])
        idx = next((i for i, ch in enumerate(dd) if etree.QName(ch).localname in later), len(dd))
        dd.insert(idx, c); n += 1
    return etree.tostring(root, xml_declaration=True, encoding="UTF-8", standalone=True), n

def normalize_docx(src, dst=None):
    src = Path(src); dst = Path(dst or src); total = 0
    fd, tmp = tempfile.mkstemp(dir=dst.parent, suffix=".tmp")
    os.close(fd)
    try:
        with zipfile.ZipFile(src) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                if PART.match(item.filename):
                    data, n = normalize_xml(data); total += n
                zout.writestr(item, data)
        shutil.copymode(src, tmp)
        os.replace(tmp, dst)
    finally:
        if os.path.exists(tmp):
            os.remove(tmp)
    return total

def audit_docx(path):
    nb = nm = 0
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            if not PART.match(name):
                continue
            root = etree.fromstring(z.read(name))
            nb += sum(1 for c in root.iter(_w("color"))
                      if c.getparent() is not None and c.getparent().tag == _w("rPr")
                      and (c.get(_w("val")) != BLACK or any(c.get(_w(a)) for a in COLOR_THEME)))
            nm += sum(1 for f in root.iter(_w("rFonts"))
                      if any(f.get(_w(a)) != FONT for a in FONT_ATTRS) or any(f.get(_w(a)) for a in THEME_ATTRS))
            nm += sum(1 for r in root.iter(_w("rPr")) if r.find(_w("rFonts")) is None)
    return {"non_black": nb, "non_malgun": nm}

if __name__ == "__main__":
    args = sys.argv[1:]
    if args and args[0] == "--audit":
        for p in args[1:]:
            print(audit_docx(p), p)
    else:
        for p in args:
            print(normalize_docx(p), "곳 수정:", p)
