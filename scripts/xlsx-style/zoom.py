# Zoomed crops of chosen cases: for each, viewer (left) and LibreOffice (right), columns A..last, scaled.
# usage: python3 zoom.py <dir> <cases.json> <out.png> <label-substring>... [--cols N] [--scale S]
import json, sys
from PIL import Image, ImageDraw
sys.path.insert(0, __file__.rsplit("/", 1)[0])
from compare import Render, load

d, cp, out = sys.argv[1], sys.argv[2], sys.argv[3]
args = sys.argv[4:]
cols, scale = 2, 2
if "--cols" in args:
    cols = int(args[args.index("--cols") + 1]); args = [a for i, a in enumerate(args) if a != "--cols" and (i == 0 or args[i - 1] != "--cols")]
if "--scale" in args:
    scale = float(args[args.index("--scale") + 1]); args = [a for i, a in enumerate(args) if a != "--scale" and (i == 0 or args[i - 1] != "--scale")]
cases = [c for c in json.load(open(cp)) if any(a in f"{c['feature']}: {c['label']}" for a in args)]
v, l = load(d, "probes")
tiles = []
for cs in cases:
    s = cs["sheet"]
    vs, ls = v["sheets"][s], l["sheets"][s]
    V, L = Render(vs["png"], vs["cells"], "v"), Render(ls["png"], ls["cells"], "l")
    last = "ABCDEFGH"[cols]
    def span(R):
        a, b = R.rect(f"B{cs['row']}"), R.rect(f"{last}{cs['row']}")
        return (int(a[0]) - 4, int(a[1]) - 4, int(b[0] + b[2]) + 4, int(a[1] + a[3]) + 4)
    iv = Image.fromarray(V.a.astype("uint8")).crop(span(V))
    il = Image.fromarray(L.a.astype("uint8")).crop(span(L))
    tiles.append((f"{cs['feature']}: {cs['label']}", iv, il))
W = max(t[1].width + t[2].width for t in tiles) + 30
H = sum(max(t[1].height, t[2].height) + 18 for t in tiles)
img = Image.new("RGB", (W, H), "white")
dr = ImageDraw.Draw(img)
y = 0
for lab, a, b in tiles:
    dr.text((2, y + 2), lab + "   (left: our viewer, right: LibreOffice)", fill="black")
    img.paste(a, (0, y + 16)); img.paste(b, (a.width + 20, y + 16))
    y += max(a.height, b.height) + 18
img = img.resize((int(W * scale), int(H * scale)), Image.NEAREST)
img.save(out)
print(out, img.size)
