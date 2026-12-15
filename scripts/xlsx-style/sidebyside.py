# Side-by-side image of one sheet: our viewer (left, from A1, headers cropped) and LibreOffice (right).
# usage: python3 sidebyside.py <dir> <base> <sheet> <out.png> [maxw maxh]
import json, sys
from PIL import Image, ImageDraw

d, base, s, out = sys.argv[1], sys.argv[2], int(sys.argv[3]), sys.argv[4]
maxw = int(sys.argv[5]) if len(sys.argv) > 5 else 1400
maxh = int(sys.argv[6]) if len(sys.argv) > 6 else 2400
v = json.load(open(f"{d}/{base}.viewer.json"))["sheets"][s]
lo = json.load(open(f"{d}/{base}.lo.json"))["sheets"][s]
a1 = next(c for c in v["cells"] if c["ref"] == "A1")["rect"]
vi = Image.open(v["png"]).convert("RGB")
li = Image.open(lo["png"]).convert("RGB")
# the extent: the farther of both renders' last non-white pixel, capped
def extent(im, x0, y0):
    import numpy as np
    a = np.asarray(im)[y0:, x0:]
    nz = (a < 245).any(2).nonzero()
    if len(nz[0]) == 0:
        return 200, 100
    return int(nz[1].max()) + 10, int(nz[0].max()) + 10
ew, eh = extent(li, 0, 0)
vw, vh = extent(vi, a1["x"], a1["y"])
w, h = min(max(ew, vw), maxw), min(max(eh, vh), maxh)
vc = vi.crop((a1["x"], a1["y"], a1["x"] + w, a1["y"] + h))
lc = li.crop((0, 0, w, h))
img = Image.new("RGB", (w * 2 + 30, h + 30), "white")
dr = ImageDraw.Draw(img)
dr.text((4, 4), f"our viewer (@silurus/ooxml) - {v['name']}", fill="black")
dr.text((w + 34, 4), f"LibreOffice - {lo['name']}", fill="black")
img.paste(vc, (0, 26))
img.paste(lc, (w + 30, 26))
dr.line([(w + 15, 0), (w + 15, h + 30)], fill="red", width=2)
img.save(out)
print(out, img.size)
