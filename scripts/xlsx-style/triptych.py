# Full-page before / after / LibreOffice image of every captured sheet, numbered, with index.md.
# usage: python3 triptych.py <before-dir> <after-dir> <out-dir> <start-number> <base>... [--label prefix]
import json, os, sys
import numpy as np
from PIL import Image, ImageDraw

bdir, adir, out, start = sys.argv[1], sys.argv[2], sys.argv[3], int(sys.argv[4])
bases = sys.argv[5:]
os.makedirs(out, exist_ok=True)
idx = open(os.path.join(out, "index.md"), "a")
n = start
MAXW, MAXH = 1700, 3600


def extent(im, x0, y0):
    a = np.asarray(im)[y0:, x0:]
    nz = (a < 245).any(2).nonzero()
    return (200, 100) if len(nz[0]) == 0 else (int(nz[1].max()) + 12, int(nz[0].max()) + 12)


for base in bases:
    try:
        vb = json.load(open(f"{bdir}/{base}.viewer.json"))
        va = json.load(open(f"{adir}/{base}.viewer.json"))
        lo = json.load(open(f"{adir}/{base}.lo.json"))
    except Exception as e:
        print("skip", base, e)
        continue
    for s in range(min(len(vb["sheets"]), len(va["sheets"]), len(lo["sheets"]))):
        crops, ext = [], []
        for v in (vb["sheets"][s], va["sheets"][s]):
            a1 = next(c for c in v["cells"] if c["ref"] == "A1")["rect"]
            im = Image.open(v["png"]).convert("RGB")
            crops.append((im, a1["x"], a1["y"]))
            ext.append(extent(im, a1["x"], a1["y"]))
        li = Image.open(lo["sheets"][s]["png"]).convert("RGB")
        crops.append((li, 0, 0))
        ext.append(extent(li, 0, 0))
        w = min(max(e[0] for e in ext), MAXW)
        h = min(max(e[1] for e in ext), MAXH)
        img = Image.new("RGB", (w * 3 + 40, h + 30), "white")
        dr = ImageDraw.Draw(img)
        for k, (im, x0, y0) in enumerate(crops):
            img.paste(im.crop((x0, y0, x0 + w, y0 + h)), (k * (w + 20), 28))
            dr.text((k * (w + 20) + 4, 6), ["#%d before (main)" % n, "#%d after (xlsx-style)" % n, "#%d LibreOffice 26.8" % n][k] + f"  {base} / {va['sheets'][s]['name']}", fill="black")
        for k in (1, 2):
            dr.line([(k * (w + 20) - 10, 0), (k * (w + 20) - 10, h + 30)], fill="red", width=2)
        name = f"{n:03d}-{base}-s{s}.png"
        img.save(os.path.join(out, name))
        idx.write(f"| {n} | {base} | {va['sheets'][s]['name']} | [{name}]({name}) |\n")
        n += 1
idx.close()
print("next", n)
