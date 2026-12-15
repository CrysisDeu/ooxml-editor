# Images / charts / shapes presence: for every two-cell or one-cell anchor of the first sheet's drawing, is
# something painted inside the anchored cell area, in our viewer and in LibreOffice?
# usage: python3 drawings.py <capture-dir> <src-dir> <base>...
import json, re, sys, zipfile, posixpath
import numpy as np
from PIL import Image
sys.path.insert(0, __file__.rsplit("/", 1)[0])
from compare import Render

d, src, bases = sys.argv[1], sys.argv[2], sys.argv[3:]
tot = [0, 0, 0]  # anchors, viewer painted, lo painted
rows = []
for base in bases:
    try:
        z = zipfile.ZipFile(f"{src}/{base}.xlsx")
        v = json.load(open(f"{d}/{base}.viewer.json"))
        l = json.load(open(f"{d}/{base}.lo.json"))
    except Exception:
        continue
    names = {n.lower(): n for n in z.namelist()}
    wb = z.read(names["xl/workbook.xml"]).decode()
    rels = z.read(names["xl/_rels/workbook.xml.rels"]).decode()
    first = re.search(r'<sheet [^>]*?name="([^"]+)"[^>]*?r:id="([^"]+)"', wb)
    if not first:
        continue
    sname, rid = first.groups()
    tgt = re.search(r'<Relationship [^>]*?Id="%s"[^>]*?Target="([^"]+)"' % rid, rels) or re.search(r'<Relationship [^>]*?Target="([^"]+)"[^>]*?Id="%s"' % rid, rels)
    if not tgt:
        continue
    sp = posixpath.normpath("xl/" + tgt.group(1)) if not tgt.group(1).startswith("/") else tgt.group(1)[1:]
    srels = posixpath.join(posixpath.dirname(sp), "_rels", posixpath.basename(sp) + ".rels")
    if srels.lower() not in names:
        continue
    sr = z.read(names[srels.lower()]).decode()
    dr = re.search(r'Target="([^"]*drawings/drawing\d+\.xml)"', sr)
    if not dr:
        continue
    dp = posixpath.normpath(posixpath.join(posixpath.dirname(sp), dr.group(1)))
    if dp.lower() not in names:
        continue
    dx = z.read(names[dp.lower()]).decode()
    anchors = re.findall(r"<xdr:from><xdr:col>(\d+)</xdr:col>.*?<xdr:row>(\d+)</xdr:row>.*?</xdr:from>\s*<xdr:to><xdr:col>(\d+)</xdr:col>.*?<xdr:row>(\d+)</xdr:row>", dx, re.S)
    vs = next((s for s in v["sheets"] if s["name"] == sname), None)
    ls = next((s for s in l["sheets"] if s["name"] == sname), None)
    if not vs or not ls:
        continue
    V, L = Render(vs["png"], vs["cells"], "v"), Render(ls["png"], ls["cells"], "l")
    col = lambda c: "".join(chr(65 + x) for x in ([c] if c < 26 else [c // 26 - 1, c % 26]))
    for c0, r0, c1, r1 in anchors:
        c0, r0, c1, r1 = int(c0), int(r0), min(int(c1), 19), min(int(r1), 59)
        if c1 <= c0 or r1 <= r0:
            continue
        res = []
        for R in (V, L):
            a, b = R.rect(f"{col(c0)}{r0 + 1}"), R.rect(f"{col(c1)}{r1 + 1}")
            if not a or not b:
                res.append(None)
                continue
            reg = R.a[int(a[1]):int(b[1]), int(a[0]):int(b[0])]
            res.append(float((np.abs(reg - 255).sum(2) > 60).mean()) if reg.size else None)
        tot[0] += 1
        tot[1] += bool(res[0] and res[0] > 0.02)
        tot[2] += bool(res[1] and res[1] > 0.02)
        rows.append((base, f"{col(c0)}{r0+1}:{col(c1)}{r1+1}", res))
for r in rows:
    print(r)
print("anchors", tot[0], "viewer painted", tot[1], "lo painted", tot[2])
