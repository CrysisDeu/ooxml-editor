# Score our viewer's render against LibreOffice's (and, where a case states it, against the value Excel's
# documented behaviour gives), per cell region.
#   python3 compare.py probes <dir> <cases.json> [out.json]   per-case pass/fail, grouped by feature
#   python3 compare.py real <dir> <base>... [--out out.json]   per-cell metrics over real files
import json, sys, colorsys, math
import numpy as np
from PIL import Image

K = 2268 / 60000  # LibreOffice px per 1/100 mm (96 dpi)

# ---- Excel's colours --------------------------------------------------------------------------
THEME = ["FFFFFF", "000000", "E7E6E6", "44546A", "4472C4", "ED7D31", "A5A5A5", "FFC000", "5B9BD5", "70AD47"]  # theme index order lt1,dk1,lt2,dk2
INDEXED = ["000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF", "000000", "FFFFFF", "FF0000", "00FF00",
           "0000FF", "FFFF00", "FF00FF", "00FFFF", "800000", "008000", "000080", "808000", "800080", "008080", "C0C0C0", "808080",
           "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF", "000080", "FF00FF", "FFFF00", "00FFFF",
           "800080", "800000", "008080", "0000FF", "00CCFF", "CCFFFF", "CCFFCC", "FFFF99", "99CCFF", "FF99CC", "CC99FF", "FFCC99",
           "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699", "969696", "003366", "339966", "003300", "333300",
           "993300", "993366", "333399", "333333"]


def hexrgb(h):
    return np.array([int(h[i:i + 2], 16) for i in (0, 2, 4)], float)


def tinted(h, tint):
    r, g, b = hexrgb(h) / 255
    hh, l, s = colorsys.rgb_to_hls(r, g, b)
    l = l * (1 + tint) if tint < 0 else l * (1 - tint) + tint
    return np.array(colorsys.hls_to_rgb(hh, l, s)) * 255


def expected_for(case):
    lab = case["label"]
    if case["feature"] == "color.theme":
        p = lab.split()
        th, tint = int(p[2]), float(p[4])
        exact = {0: 0, 0.8: 0.79998168889431442, 0.4: 0.39997558519241921, -0.25: -0.249977111117893, -0.5: -0.499984740745262}[tint]
        return tinted(THEME[th], exact)
    if case["feature"] == "color.indexed" and lab.startswith("fill indexed"):
        return hexrgb(INDEXED[int(lab.split()[-1])])
    table = {"fill rgb 7F7F7F with alpha 00": "7F7F7F", "fill rgb 6 digits FF9900": "FF9900", "font auto=1": "000000",
             "font indexed 64 (system fg)": "000000", "rgb C00000": "C00000", "rgb 00B050": "00B050", "theme 4 (accent1)": "4472C4",
             "indexed 10 (red)": "FF0000", "indexed 12 (blue)": "0000FF", "[Red] negative colour": "FF0000",
             "solid with only bgColor (Excel ignores bg)": "000000", "patternFill no type, fgColor (none)": "FFFFFF"}
    if lab == "theme 5 tint -0.5":
        return tinted("ED7D31", -0.499984740745262)
    return hexrgb(table[lab]) if lab in table else None


# Where LibreOffice itself differs from Excel, the case is scored against Excel's documented result.
EXCEL_TEXT = {"General@1234567890123": "1.23457E+12", "[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy": "Sunday, December 31, 2023",
              "[$-F400]h:mm:ss\\ AM/PM": "12:00:00 PM"}
BORDER_COLOR = {"thin red": "FF0000", "medium theme 4": "4472C4", "thick indexed 17": "008000"}
EXCEL_POS = {"general boolean (center)": "center", "readingOrder 2": "right"}
# Excel border pixels at 100 % (thickness rows, line groups, solid?, dash kind): ECMA-376 Part 1, 18.18.3 ST_BorderStyle
BORDER_SPEC = {"thin": (1, 1, True, None), "medium": (2, 1, True, None), "thick": (3, 1, True, None), "double": (2, 2, True, None),
               "hair": (1, 1, False, "dot"), "dotted": (1, 1, False, "dot"), "dashed": (1, 1, False, "dash"),
               "dashDot": (1, 1, False, "dashdot"), "dashDotDot": (1, 1, False, "dashdotdot"), "mediumDashed": (2, 1, False, "dash"),
               "mediumDashDot": (2, 1, False, "dashdot"), "mediumDashDotDot": (2, 1, False, "dashdotdot"), "slantDashDot": (2, 1, False, "dashdot")}
PT = 96 / 72


def excel_colpx(w, mdw=7):
    # ECMA-376 Part 1, 18.3.1.13 (col@width): pixels = Truncate(((256 * width + Truncate(128 / mdw)) / 256) * mdw)
    return math.floor(((256 * w + math.floor(128 / mdw)) / 256) * mdw)


def dash_kind(line):
    on = []
    run = 0
    for v in list(line) + [False]:
        if v:
            run += 1
        elif run:
            on.append(run)
            run = 0
    on = on[1:-1] if len(on) > 3 else on
    if not on:
        return None
    if max(on) <= 2:
        return "dot"
    if min(on) >= 3:
        return "dash"
    longs = sum(1 for x in on if x >= 3)
    shorts = len(on) - longs
    return "dashdot" if shorts / max(longs, 1) < 1.5 else "dashdotdot"


# ---- pixel helpers ----------------------------------------------------------------------------
class Render:
    def __init__(self, img, cells, kind, origin=(0, 0)):
        self.a = np.asarray(Image.open(img).convert("RGB")).astype(int)
        self.kind = kind
        self.cells = {c["ref"]: c for c in cells}
        self.ox, self.oy = origin

    def rect(self, ref):
        c = self.cells.get(ref)
        if not c:
            return None
        if self.kind == "v":
            r = c["rect"]
            return None if not r else (r["x"], r["y"], r["width"], r["height"])
        if not c["vis"]:
            return (c["x"] * K, c["y"] * K, 0, 0)
        return (c["x"] * K, c["y"] * K, c["w"] * K, c["h"] * K)

    def crop(self, rect, inset=0):
        x, y, w, h = rect
        x0, y0, x1, y1 = int(round(x + inset)), int(round(y + inset)), int(round(x + w - inset)), int(round(y + h - inset))
        x0, y0 = max(x0, 0), max(y0, 0)
        return self.a[y0:max(y1, y0), x0:max(x1, x0)]


def mode_color(reg):
    if reg.size == 0:
        return None
    flat = reg.reshape(-1, 3)
    packed = flat[:, 0] * 65536 + flat[:, 1] * 256 + flat[:, 2]
    vals, counts = np.unique(packed, return_counts=True)
    m = vals[counts.argmax()]
    return np.array([m // 65536, (m // 256) % 256, m % 256], float)


def ink(reg, bg, thr=90):
    if reg.size == 0 or bg is None:
        return None
    d = np.abs(reg - bg).sum(2)
    mask = d > thr
    n = int(mask.sum())
    if n < 4:
        return {"n": n}
    ys, xs = mask.nonzero()
    strong = d >= np.percentile(d[mask], 75)
    col = reg[strong & mask].mean(0)
    return {"n": n, "x0": int(xs.min()), "x1": int(xs.max()), "y0": int(ys.min()), "y1": int(ys.max()), "color": col, "mask": mask}


def cdist(a, b):
    return float(np.abs(np.asarray(a, float) - np.asarray(b, float)).max())


def slant(mask):
    # the horizontal shear (dx per dy) that makes the column projection most peaked: about 0.2 for italic text
    ys, xs = mask.nonzero()
    if len(xs) < 20:
        return 0.0
    best, bs = -1, 0
    yc = ys.mean()
    for s in np.linspace(-0.45, 0.45, 37):
        xx = np.round(xs + s * (ys - yc)).astype(int)
        xx -= xx.min()
        p = np.bincount(xx)
        sc = float((p.astype(float) ** 2).sum())
        if sc > best:
            best, bs = sc, s
    return float(bs)


def hlines(mask, frac=0.85):
    # rows of the ink mask that run across most of the ink's width: underline / strike lines (centre rows)
    if mask is None:
        return []
    ys, xs = mask.nonzero()
    if len(xs) == 0:
        return []
    w = xs.max() - xs.min() + 1
    rows = [y for y in range(mask.shape[0]) if mask[y].sum() >= frac * w]
    groups = []
    for y in rows:
        if groups and y - groups[-1][-1] <= 1:
            groups[-1].append(y)
        else:
            groups.append([y])
    return [(g[0] + g[-1]) / 2 - ys.min() for g in groups], ys.max() - ys.min()


def text_lines(mask):
    if mask is None:
        return 0
    rows = mask.any(1)
    n, prev, gap = 0, False, 99
    for v in rows:
        if v and not prev and gap >= 2:
            n += 1
        gap = 0 if v else gap + 1
        prev = v
    return n


def edge_profile(R, rect, edge):
    """Thickness, coverage and dash runs of the line along one cell edge (dark pixels, not gridline grey)."""
    x, y, w, h = rect
    a = R.a
    if edge in ("top", "bottom"):
        yy = y if edge == "top" else y + h
        y0, y1 = int(round(yy)) - 4, int(round(yy)) + 4
        x0, x1 = int(round(x + 5)), int(round(x + w - 5))
        strip = a[max(y0, 0):y1, x0:x1]
    else:
        xx = x if edge == "left" else x + w
        x0, x1 = int(round(xx)) - 4, int(round(xx)) + 4
        y0, y1 = int(round(y + 5)), int(round(y + h - 5))
        strip = a[y0:y1, max(x0, 0):x1].transpose(1, 0, 2)
    if strip.size == 0:
        return None
    dark = np.abs(strip - 255).sum(2) > 150   # gridlines (#d4d4d4 and lighter) stay below this
    cov = dark.mean(1)
    rows = [i for i, c in enumerate(cov) if c > 0.15]
    if not rows:
        return {"t": 0}
    groups = []
    for i in rows:
        if groups and i - groups[-1][-1] <= 1:
            groups[-1].append(i)
        else:
            groups.append([i])
    best = max(rows, key=lambda i: cov[i])
    line = dark[best]
    runs = int(((line[1:].astype(int) - line[:-1].astype(int)) == 1).sum() + (1 if line[0] else 0))
    col = strip[dark].mean(0)
    return {"t": len(rows), "groups": len(groups), "cov": float(cov[best]), "runs": runs, "color": col, "kind": dash_kind(line)}


def edge_spec(p, spec):
    t, g, solid, kind = spec
    if p is None or p["t"] == 0:
        return False, "no line"
    ok = p["t"] == t and p["groups"] == g and (p["cov"] > 0.93) == solid and (solid or p["kind"] == kind)
    return ok, f"t {p['t']}/{t} g {p['groups']}/{g} cov {p['cov']:.2f} kind {p['kind']}/{kind}"


def edge_match(pv, pl):
    if pv is None or pl is None:
        return False, "no strip"
    if pl["t"] == 0 or pv["t"] == 0:
        return pl["t"] == pv["t"], f"t {pv['t']} vs {pl['t']}"
    ok = (abs(pv["t"] - pl["t"]) <= 0 if pl["t"] <= 3 else abs(pv["t"] - pl["t"]) <= 1)
    ok = ok and pv["groups"] == pl["groups"]
    solid_v, solid_l = pv["cov"] > 0.93, pl["cov"] > 0.93
    ok = ok and solid_v == solid_l
    if not solid_l:
        ok = ok and abs(pv["runs"] - pl["runs"]) <= max(2, 0.35 * pl["runs"]) and abs(pv["cov"] - pl["cov"]) <= 0.2
    ok = ok and cdist(pv["color"], pl["color"]) <= 60
    return ok, f"t {pv['t']}/{pl['t']} g {pv['groups']}/{pl['groups']} cov {pv['cov']:.2f}/{pl['cov']:.2f} runs {pv['runs']}/{pl['runs']}"


# ---- probes -------------------------------------------------------------------------------------
def load(d, base):
    v = json.load(open(f"{d}/{base}.viewer.json"))
    l = json.load(open(f"{d}/{base}.lo.json"))
    return v, l


def probe(d, cases_path, out=None):
    cases = json.load(open(cases_path))
    v, l = load(d, "probes")
    rs = {}
    results = []
    for cs in cases:
        s = cs["sheet"]
        if s not in rs:
            vs, ls = v["sheets"][s], l["sheets"][s]
            rs[s] = (Render(vs["png"], vs["cells"], "v"), Render(ls["png"], ls["cells"], "l"), vs, ls)
        V, L, vs, ls = rs[s]
        ok, why = check(cs, V, L, vs, ls)
        lo_ok = None
        exp = expected_for(cs)
        if exp is not None and cs["check"] in ("bg", "inkcolor"):
            lo_ok = lo_vs_expected(cs, L, exp)
        results.append({**cs, "ok": bool(ok), "why": why, "lo_vs_excel": lo_ok})
    by = {}
    for r in results:
        b = by.setdefault(r["feature"], [0, 0])
        b[0] += r["ok"]
        b[1] += 1
    if out:
        json.dump({"cases": results, "by_feature": by}, open(out, "w"), indent=1)
    for f, (p, n) in by.items():
        print(f"{f:22s} {p:3d}/{n:<3d}")
    tot = sum(p for p, n in by.values()), sum(n for p, n in by.values())
    print("total", tot)
    return results


def lo_vs_expected(cs, L, exp):
    ref = f"B{cs['row']}"
    r = L.rect(ref)
    reg = L.crop(r, 3)
    bg = mode_color(reg)
    if cs["check"] == "bg":
        return cdist(bg, exp) <= 8
    i = ink(reg, bg)
    return bool(i and i["n"] >= 4 and cdist(i["color"], exp) <= 45)


def check(cs, V, L, vs, ls):
    row = cs["row"]
    ref = f"B{row}"
    rv, rl = V.rect(ref), L.rect(ref)
    if rv is None or rl is None:
        return False, "no rect"
    kind = cs["check"]
    exp = expected_for(cs)
    if kind in ("ink", "italic", "lines", "inkcolor", "pos", "lines_n", "shape"):
        regv, regl = V.crop(rv, 1), L.crop(rl, 1)
        bgv, bgl = mode_color(regv), mode_color(regl)
        iv, il = ink(regv, bgv), ink(regl, bgl)
        if not iv or not il or iv["n"] < 4 or il["n"] < 4:
            return (iv or {}).get("n", 0) < 4 and (il or {}).get("n", 0) < 4, "no ink in one"
        wv, wl = iv["x1"] - iv["x0"] + 1, il["x1"] - il["x0"] + 1
        hv, hl = iv["y1"] - iv["y0"] + 1, il["y1"] - il["y0"] + 1
        base_ok = abs(wv - wl) <= max(3, 0.12 * wl) and abs(hv - hl) <= max(2, 0.15 * hl) and 0.7 <= iv["n"] / il["n"] <= 1.4
        info = f"w {wv}/{wl} h {hv}/{hl} n {iv['n']}/{il['n']}"
        if kind == "ink":
            return base_ok, info
        if kind == "italic":
            sv, sl = slant(iv["mask"]), slant(il["mask"])
            return base_ok and abs(sv - sl) <= 0.1, info + f" slant {sv:.2f}/{sl:.2f}"
        if kind == "lines":
            lv, hv2 = hlines(ink(regv, bgv, 40)["mask"])
            ll, hl2 = hlines(ink(regl, bgl, 40)["mask"])
            ok = len(lv) == len(ll) and all(abs(a / max(hv2, 1) - b / max(hl2, 1)) <= 0.12 for a, b in zip(lv, ll))
            return ok, f"lines v {[round(x) for x in lv]} of {hv2} / lo {[round(x) for x in ll]} of {hl2}"
        if kind == "inkcolor":
            target = exp if exp is not None else il["color"]
            return cdist(iv["color"], target) <= 45, f"ink {iv['color'].round()} vs {'excel' if exp is not None else 'lo'} {np.round(target)}"
        if kind == "pos" and cs["label"] in EXCEL_POS:
            want = EXCEL_POS[cs["label"]]
            W = regv.shape[1]
            cx = (iv["x0"] + iv["x1"]) / 2
            got = "center" if abs(cx - W / 2) <= 4 else ("right" if W - iv["x1"] <= 8 else ("left" if iv["x0"] <= 8 else "?"))
            return got == want, f"{got} vs excel {want}"
        if kind == "pos":
            cxv, cxl = (iv["x0"] + iv["x1"]) / 2 / regv.shape[1], (il["x0"] + il["x1"]) / 2 / regl.shape[1]
            cyv, cyl = (iv["y0"] + iv["y1"]) / 2 / regv.shape[0], (il["y0"] + il["y1"]) / 2 / regl.shape[0]
            dx, dy = abs(cxv - cxl) * regl.shape[1], abs(cyv - cyl) * regl.shape[0]
            return dx <= 4 and dy <= 4, f"dx {dx:.1f}px dy {dy:.1f}px (x {cxv:.2f}/{cxl:.2f} y {cyv:.2f}/{cyl:.2f})"
        if kind == "lines_n":
            nv, nl = text_lines(iv["mask"]), text_lines(il["mask"])
            return nv == nl, f"lines {nv}/{nl}"
        if kind == "shape":
            def ang(m):
                ys, xs = m.nonzero()
                c = np.cov(np.vstack([xs, -ys]))
                w_, vec = np.linalg.eigh(c)
                a = math.degrees(math.atan2(vec[1, -1], vec[0, -1])) % 180
                return a, float(w_[-1] / max(w_[0], 1e-6))
            av, ev = ang(iv["mask"])
            al, el = ang(il["mask"])
            da = min(abs(av - al), 180 - abs(av - al))
            return da <= 15 and abs(hv - hl) <= max(4, 0.25 * hl), f"angle {av:.0f}/{al:.0f} h {hv}/{hl}"
    if kind == "bg":
        bv, bl = mode_color(V.crop(rv, 3)), mode_color(L.crop(rl, 3))
        target = exp if exp is not None else bl
        return cdist(bv, target) <= 8, f"bg {bv} vs {'excel' if exp is not None else 'lo'} {np.round(target)} (lo {bl})"
    if kind == "pattern":
        regv, regl = V.crop(rv, 3), L.crop(rl, 3)
        mv, ml = regv.reshape(-1, 3).mean(0), regl.reshape(-1, 3).mean(0)
        fg, bgc = hexrgb("1F4E79"), hexrgb("FFFF00")
        flat = regv.reshape(-1, 3)
        has_fg = (np.abs(flat - fg).max(1) < 40).mean()
        has_bg = (np.abs(flat - bgc).max(1) < 40).mean()
        texture = cs["label"] == "solid" or (has_fg > 0.03 and has_bg > 0.03)
        return texture and cdist(mv, ml) <= 45, f"mean {mv.round()} vs lo mean {ml.round()} fg {has_fg:.2f} bg {has_bg:.2f}"
    if kind == "gradient":
        reg = V.crop(rv, 3)
        h, w = reg.shape[:2]
        pick = lambda fx, fy: reg[min(int(fy * h), h - 1), min(int(fx * w), w - 1)]
        R_, B_, W_, G_, BL = hexrgb("FF0000"), hexrgb("0000FF"), hexrgb("FFFFFF"), hexrgb("00B050"), hexrgb("0070C0")
        lab = cs["label"]
        pts = {"linear 0deg red->blue": [((0.02, .5), R_), ((.98, .5), B_)], "linear 90deg red->blue": [((.5, .03), R_), ((.5, .97), B_)],
               "linear 45deg white->green": [((.02, .03), W_), ((.98, .97), G_)],
               "path centre white->blue": [((.5, .5), W_), ((.02, .03), BL), ((.98, .97), BL)],
               "3 stops red-white-red 0deg": [((.02, .5), R_), ((.5, .5), W_), ((.98, .5), R_)]}[lab]
        ds = [cdist(pick(*p), c) for p, c in pts]
        return max(ds) <= 60, f"excel-point dist {[round(x) for x in ds]}"
    SIDES = {"thin red": "thin", "medium theme 4": "medium", "thick indexed 17": "thick",
             "bottom only medium": {"bottom": "medium"}, "left thick + right dotted": {"left": "thick", "right": "dotted"}}
    if kind == "border" and (cs["feature"] == "border.style" or cs["label"] in SIDES):
        st = SIDES.get(cs["label"], cs["label"])
        oks, infos = [], []
        for e in ("top", "bottom", "left", "right"):
            name = st if isinstance(st, str) else st.get(e)
            pv_ = edge_profile(V, rv, e)
            if name is None:
                o, i = (pv_ is not None and pv_["t"] == 0), "expected none"
            else:
                o, i = edge_spec(pv_, BORDER_SPEC[name])
                if o and cs["feature"] == "border.color":
                    want = hexrgb(BORDER_COLOR[cs["label"]])
                    o = cdist(pv_["color"], want) <= 60
                    i = f"colour {pv_['color'].round()} vs excel {want}"
            oks.append(o)
            if not o:
                infos.append(f"{e}: {i}")
        return all(oks), "; ".join(infos[:2])
    if kind == "border" and cs["feature"] == "cf.border":
        # Excel: the dxf's thin red box on the cells over 4 (F, G); none on B..D (top and bottom edges)
        oks, infos = [], []
        for i, colname in enumerate("BCDEFG"):
            for e in ("top", "bottom"):
                p_ = edge_profile(V, V.rect(f"{colname}{row}"), e)
                if i >= 4:
                    o = edge_spec(p_, BORDER_SPEC["thin"])[0] and p_["color"][0] > 180 and p_["color"][1] < 120
                else:
                    o = p_ is not None and p_["t"] == 0
                oks.append(o)
                if not o:
                    infos.append(f"{colname}.{e} t={None if p_ is None else p_['t']}")
        return all(oks), "; ".join(infos[:4])
    if kind == "border":
        cols = [ref] if cs.get("cols") is None else [f"{'BCDEFG'[i]}{row}" for i in range(cs["cols"])]
        oks, infos = [], []
        for rf in cols:
            a, b = V.rect(rf), L.rect(rf)
            for e in ("top", "bottom", "left", "right"):
                o, i = edge_match(edge_profile(V, a, e), edge_profile(L, b, e))
                oks.append(o)
                if not o:
                    infos.append(f"{rf}.{e}: {i}")
        return all(oks), "; ".join(infos[:4])
    if kind == "diagonal":
        def diag(R, r):
            reg = R.crop(r, 0)
            h, w = reg.shape[:2]
            dark = np.abs(reg - 255).sum(2) > 150
            res = {}
            for name, f in (("down", lambda t: (t, t)), ("up", lambda t: (t, 1 - t))):
                hits, cols = 0, []
                for t in np.linspace(0.15, 0.85, 30):
                    fx, fy = f(t)
                    cx, cy = int(fx * (w - 1)), int(fy * (h - 1))
                    win = dark[max(cy - 2, 0):cy + 3, max(cx - 2, 0):cx + 3]
                    if win.any():
                        hits += 1
                        cols.append(reg[max(cy - 2, 0):cy + 3, max(cx - 2, 0):cx + 3][win].mean(0))
                res[name] = (hits / 30, np.mean(cols, 0) if cols else None)
            return res
        dv, dl = diag(V, rv), diag(L, rl)
        ok = True
        info = []
        for k in ("down", "up"):
            pv_, pl_ = dv[k][0] > 0.4, dl[k][0] > 0.4
            ok = ok and pv_ == pl_ and (not pv_ or abs(dv[k][0] - dl[k][0]) <= 0.35)
            if pv_ and pl_:
                ok = ok and cdist(dv[k][1], dl[k][1]) <= 70
            info.append(f"{k} {dv[k][0]:.2f}/{dl[k][0]:.2f}")
        return ok, " ".join(info)
    if kind == "poswide":
        r2v, r2l = V.rect(f"C{row}"), L.rect(f"C{row}")
        uv = (rv[0], rv[1], rv[2] + r2v[2], rv[3])
        ul = (rl[0], rl[1], rl[2] + r2l[2], rl[3])
        regv, regl = V.crop(uv, 2), L.crop(ul, 2)
        iv, il = ink(regv, mode_color(regv)), ink(regl, mode_color(regl))
        if not iv or not il or iv["n"] < 4 or il["n"] < 4:
            return False, "no ink"
        cxv = (iv["x0"] + iv["x1"]) / 2
        return abs(cxv - regv.shape[1] / 2) <= 5, f"text centre {cxv:.0f} vs excel {regv.shape[1] / 2:.0f} (centre of B:C)"
    if kind == "geom":
        lab = cs["label"]
        if lab.startswith("row ") and lab.endswith("pt"):
            want = round(float(lab.split()[1][:-2]) * PT)
            return abs(rv[3] - want) <= 1, f"row h {rv[3]:.1f} vs excel {want} (lo {rl[3]:.1f})"
        if lab.startswith("default row"):
            return abs(rv[3] - 20) <= 1, f"row h {rv[3]:.1f} vs excel 20 (lo {rl[3]:.1f})"
        return abs(rv[3] - rl[3]) <= max(2, 0.08 * rl[3]), f"row h {rv[3]:.1f}/{rl[3]:.1f}"
    if kind == "geomcols":
        infos, ok = [], True
        widths = {"A": 30, "B": 2, "C": 8.43, "D": 20, "E": 50, "F": 0.5, "G": 12}
        for c in "ABCDEFG":
            a, b = V.rect(f"{c}{row}"), L.rect(f"{c}{row}")
            want = excel_colpx(widths[c] + (0 if c != "G" else 0))
            good = abs(a[2] - want) <= 1
            ok = ok and good
            infos.append(f"{c} {a[2]:.0f}/{want}(lo {b[2]:.0f})")
        return ok, " ".join(infos)
    if kind == "merge":
        lc = ls_cell(ls, ref)
        c0, r0, c1, r1 = lc["merge"] or [1, row - 1, 1, row - 1]
        last = V.rect("ABCDEFGH"[c1] + str(r1 + 1))
        rv = (rv[0], rv[1], last[0] + last[2] - rv[0], last[1] + last[3] - rv[1])
        good = True  # the merged area's size follows the column widths, scored under size.colwidth
        # no gridline inside the merged area (Excel paints it as one cell)
        inner = V.crop(rv, 4)
        if (c1 > c0):
            xm = int(V.rect("C" + str(row))[0] - rv[0] - 4)
            col = inner[:, max(xm - 1, 0):xm + 2].reshape(-1, 3)
            grid = ((np.abs(col - 255).sum(1) > 10) & (np.abs(col - 255).sum(1) < 120)).mean()
            good = good and grid < 0.5
        regv, regl = V.crop(rv, 3), L.crop(rl, 3)
        iv, il = ink(regv, mode_color(regv)), ink(regl, mode_color(regl))
        fx = lambda i, reg: ((i["x0"] + i["x1"]) / 2 / reg.shape[1], (i["y0"] + i["y1"]) / 2 / reg.shape[0])
        pos = iv and il and iv["n"] > 4 and il["n"] > 4 and abs(fx(iv, regv)[0] - fx(il, regl)[0]) <= 0.04 and abs(fx(iv, regv)[1] - fx(il, regl)[1]) <= 0.08
        return bool(good and pos), f"rect {rv[2]:.0f}x{rv[3]:.0f} vs {rl[2]:.0f}x{rl[3]:.0f}, ink pos {'ok' if pos else 'differs'}"
    if kind == "hidden":
        ok, info = True, []
        for c in "ABCD":
            a, b = V.rect(f"{c}{row}"), L.rect(f"{c}{row}")
            hv_ = a is None or a[2] < 1 or a[3] < 1
            hl_ = b[2] < 1 or b[3] < 1 or cs["label"] == "row with ht=0"
            ok = ok and hv_ == hl_
            info.append(f"{c}{row} {'hid' if hv_ else 'vis'}/{'hid' if hl_ else 'vis'}")
        nxt = row + 1
        a, b = V.rect(f"A{nxt}"), L.rect(f"A{nxt}")
        if cs["label"] == "next row hidden":
            hv_ = a is None or a[3] < 1
            hl_ = b[3] < 1
            ok = ok and hv_ == hl_
            info.append(f"row {nxt} {'hid' if hv_ else 'vis'}/{'hid' if hl_ else 'vis'}")
        return ok, " ".join(info)
    if kind == "grid":
        # Excel: showGridLines=0 draws no grid; colorId=10 with defaultGridColor=0 draws red gridlines
        r = V.rect(f"E{row+3}")
        strip = V.a[int(r[1]) - 1:int(r[1]) + 2, int(r[0]) + 3:int(r[0] + r[2]) - 3]
        cols = strip.reshape(-1, 3)
        nonwhite = cols[np.abs(cols - 255).sum(1) > 20]
        if cs["label"].startswith("showGridLines"):
            return len(nonwhite) == 0, f"{len(nonwhite)} gridline px"
        c = nonwhite.mean(0) if len(nonwhite) else None
        return c is not None and c[0] > 150 and c[1] < 120 and c[2] < 120, f"grid colour {None if c is None else c.round()}"
    if kind == "frozen":
        import os
        fp = os.path.join(os.path.dirname(vs["png"]), "frozen.json")
        if not os.path.exists(fp):
            return False, "no frozen-check.mjs result"
        fzj = json.load(open(fp))
        fz, a1, b30 = fzj["after"], fzj["before"]["A1"], fzj["before"]["B30"]
        b = fz.get("A1")
        moved = fz.get("B30") and b30 and abs(fz["B30"]["y"] - b30["y"]) > 50
        return bool(moved and b and abs(b["y"] - a1["y"]) < 1 and abs(b["x"] - a1["x"]) < 1), f"A1 after scroll {b} vs {a1}; B30 moved {bool(moved)}"
    if kind in ("bar", "icon"):
        n = cs.get("cols", 6)
        infos, ok = [], True
        for i in range(n):
            rf = f"{'BCDEFG'[i]}{row}"
            a, b = V.rect(rf), L.rect(rf)
            regv, regl = V.crop(a, 2), L.crop(b, 2)
            def colored(reg):
                f = reg.astype(float)
                sat = f.max(2) - f.min(2)
                return sat > 40
            mv, ml = colored(regv), colored(regl)
            if kind == "bar":
                fv = mv.any(0).mean()
                fl = ml.any(0).mean()
                good = abs(fv - fl) <= 0.12
                if cs["label"] == "databar negative values" and i == 0:
                    # Excel: a 2007 dataBar's lowest value still gets minLength (default 10 %, ECMA-376 18.3.1.28)
                    good = fv >= 0.05
                infos.append(f"{fv:.2f}/{fl:.2f}")
            else:
                pv_, pl_ = mv.sum() > 8, ml.sum() > 8
                good = pv_ == pl_
                if pv_ and pl_:
                    hue = lambda reg, m: colorsys.rgb_to_hsv(*(reg[m].mean(0) / 255))[0] * 360
                    hv_, hl_ = hue(regv, mv), hue(regl, ml)
                    good = good and min(abs(hv_ - hl_), 360 - abs(hv_ - hl_)) <= 40
                    infos.append(f"{hv_:.0f}/{hl_:.0f}")
                else:
                    infos.append(f"{pv_}/{pl_}")
            ok = ok and good
        return ok, " ".join(infos)
    if kind == "text":
        tv = (vs["texts"].get(ref) or {}).get("t", "")
        tl = ls_cell(ls, ref)["t"]
        key = cs["label"] + ("@" + str(cs.get("value")) if cs["label"] == "General" else "")
        src = "lo"
        if key in EXCEL_TEXT:
            tl, src = EXCEL_TEXT[key], "excel"
        norm = lambda s: "".join(s.split()).replace("\u2007", "")
        return norm(tv) == norm(tl), f"{tv!r} vs {src} {tl!r}"
    return False, f"unknown check {kind}"


def ls_cell(ls, ref):
    for c in ls["cells"]:
        if c["ref"] == ref:
            return c
    return None


# ---- real files ---------------------------------------------------------------------------------
def excel_sizes(xlsx):
    """Per sheet name: {col index: px} for <col customWidth> and {row index: px} for <row ht>, as Excel paints
    them at 100 % when the Normal font's max digit width is 7 px (Calibri 11, Arial 10); None otherwise."""
    import zipfile, re, posixpath
    try:
        z = zipfile.ZipFile(xlsx)
        names = {n.lower(): n for n in z.namelist()}
        rd = lambda n: z.read(names[n.lower()]).decode("utf8", "replace")
        st = rd("xl/styles.xml")
        f0 = re.search(r"<fonts[^>]*>\s*<font>(.*?)</font>", st, re.S)
        if not f0:
            return None
        nm = re.search(r'<name val="([^"]+)"', f0.group(1))
        sz = re.search(r'<sz val="([^"]+)"', f0.group(1))
        if not nm or not sz or (nm.group(1), float(sz.group(1))) not in (("Calibri", 11.0), ("Arial", 10.0)):
            return None
        wb = rd("xl/workbook.xml")
        rels = rd("xl/_rels/workbook.xml.rels")
        rmap = dict(re.findall(r'<Relationship [^>]*?Id="([^"]+)"[^>]*?Target="([^"]+)"', rels))
        rmap.update({a: b for b, a in re.findall(r'<Relationship [^>]*?Target="([^"]+)"[^>]*?Id="([^"]+)"', rels)})
        res = {}
        for name, rid in re.findall(r'<sheet [^>]*?name="([^"]+)"[^>]*?r:id="([^"]+)"', wb):
            tgt = rmap.get(rid)
            if not tgt:
                continue
            path = tgt.lstrip("/") if tgt.startswith("/") else posixpath.normpath("xl/" + tgt)
            if path.lower() not in names:
                continue
            x = rd(path)
            cols = {}
            for a in re.findall(r"<col ([^>]*)/?>", x):
                g = dict(re.findall(r'(\w+)="([^"]*)"', a))
                if g.get("customWidth") in ("1", "true") and "width" in g and g.get("hidden") not in ("1", "true"):
                    for c in range(int(g["min"]) - 1, min(int(g["max"]), 30)):
                        cols[c] = excel_colpx(float(g["width"]))
            rows = {}
            for a in re.findall(r"<row ([^>]*)>", x):
                g = dict(re.findall(r'(\w+)="([^"]*)"', a))
                if "ht" in g and "r" in g and g.get("hidden") not in ("1", "true"):
                    rows[int(g["r"]) - 1] = round(float(g["ht"]) * PT)
            res[name.replace("&amp;", "&")] = (cols, rows)
        return res
    except Exception:
        return None


def real(d, bases, out=None, srcdir=None):
    tot = {}
    per = {}
    for base in bases:
        try:
            v, l = load(d, base)
        except Exception as e:
            print("skip", base, e)
            continue
        fm = per.setdefault(base, {})
        # LibreOffice lists no chart sheets, so sheets pair by name, not by position
        sizes = excel_sizes(f"{srcdir}/{base}.xlsx") if srcdir else None
        for vs in v["sheets"]:
            if sizes and vs["name"] in sizes:
                cols, rows = sizes[vs["name"]]
                for c_ in vs["cells"]:
                    r_ = c_["rect"]
                    if not r_:
                        continue
                    for key, want, got in ((("col", c_["c"]), cols.get(c_["c"]), r_["width"]) if c_["r"] == 0 else (None, None, None),
                                           (("row", c_["r"]), rows.get(c_["r"]), r_["height"]) if c_["c"] == 0 else (None, None, None)):
                        if want is None:
                            continue
                        t = tot.setdefault("Excel column/row px", [0, 0]); ok = abs(got - want) <= 1
                        t[0] += ok; t[1] += 1
                        m = fm.setdefault("Excel column/row px", [0, 0, []]); m[0] += ok; m[1] += 1
                        if not ok and len(m[2]) < 6:
                            m[2].append(f"{vs['name']} {key}: {got} vs excel {want}")
        lo_by_name = {x["name"]: x for x in l["sheets"]}
        pairs = [(vs, lo_by_name[vs["name"]]) for vs in v["sheets"] if vs["name"] in lo_by_name]
        for s, (vs, ls) in enumerate(pairs):
            V, L = Render(vs["png"], vs["cells"], "v"), Render(ls["png"], ls["cells"], "l")
            for c in ls["cells"]:
                ref = c["ref"]
                rv, rl = V.rect(ref), L.rect(ref)
                if rv is None:
                    continue
                if rl[2] < 1 or rl[3] < 1:
                    continue
                def add(metric, ok, why=""):
                    t = tot.setdefault(metric, [0, 0])
                    t[0] += bool(ok)
                    t[1] += 1
                    m = fm.setdefault(metric, [0, 0, []])
                    m[0] += bool(ok)
                    m[1] += 1
                    if not ok and len(m[2]) < 6:
                        m[2].append(f"s{s} {ref}: {why}")
                if c["merge"] and (c["merge"][0] != c["c"] or c["merge"][1] != c["r"]):
                    continue
                add("geometry", abs(rv[2] - rl[2]) <= max(2, 0.04 * rl[2]) and abs(rv[3] - rl[3]) <= max(2, 0.04 * rl[3]), f"{rv[2]:.0f}x{rv[3]:.0f} vs {rl[2]:.0f}x{rl[3]:.0f}")
                if rl[2] < 10 or rl[3] < 10:
                    continue
                if V.a.shape[0] < rv[1] + rv[3] or V.a.shape[1] < rv[0] + rv[2]:
                    continue
                regv, regl = V.crop(rv, 3), L.crop(rl, 3)
                bv, bl = mode_color(regv), mode_color(regl)
                if bv is None or bl is None:
                    continue
                if cdist(bl, [255, 255, 255]) > 0 or cdist(bv, [255, 255, 255]) > 0:
                    add("fill colour", cdist(bv, bl) <= 10, f"{bv} vs {bl}")
                tv = (vs["texts"].get(ref) or {}).get("t", "")
                tl = c["t"]
                if tv or tl:
                    norm = lambda x: " ".join(x.replace("\u00a0", " ").replace("\u202f", " ").split())
                    add("displayed text", norm(tv) == norm(tl), f"{tv[:30]!r} vs {tl[:30]!r}")
                iv, il = ink(regv, bv), ink(regl, bl)
                if tl and iv and il and iv["n"] >= 15 and il["n"] >= 15 and len(tl) < 40:
                    add("text colour", cdist(iv["color"], il["color"]) <= 50, f"{iv['color'].round()} vs {il['color'].round()}")
                    # horizontal placement: only when the text stays inside the cell in LibreOffice
                    if il["x0"] > 0 and il["x1"] < regl.shape[1] - 1:
                        cxv = (iv["x0"] + iv["x1"]) / 2
                        cxl = (il["x0"] + il["x1"]) / 2
                        add("text placement", abs(cxv - cxl) <= max(5, 0.06 * regl.shape[1]), f"x {cxv:.0f} vs {cxl:.0f} of {regl.shape[1]}")
                        hv, hl = iv["y1"] - iv["y0"] + 1, il["y1"] - il["y0"] + 1
                        add("text size", abs(hv - hl) <= max(2, 0.2 * hl), f"h {hv} vs {hl}")
                for e in ("top", "left"):
                    pv, pl = edge_profile(V, rv, e), edge_profile(L, rl, e)
                    if pv is None or pl is None:
                        continue
                    if pv["t"] == 0 and pl["t"] == 0:
                        continue
                    # present in both, in about the same colour (LibreOffice's anti-aliasing widens its lines,
                    # so thickness and dash are scored on the probes against Excel's pixels instead)
                    o = pv["t"] > 0 and pl["t"] > 0 and cdist(pv["color"], pl["color"]) <= 90
                    add("borders", o, f"{e} t {pv['t']}/{pl['t']}")
    for k, (p, n) in tot.items():
        print(f"{k:16s} {p:6d}/{n:<6d} {100*p/max(n,1):5.1f}%")
    if out:
        json.dump({"total": tot, "per_file": per}, open(out, "w"), indent=1)


if __name__ == "__main__":
    if sys.argv[1] == "probes":
        probe(sys.argv[2], sys.argv[3], sys.argv[4] if len(sys.argv) > 4 else None)
    else:
        args = sys.argv[3:]
        out = None
        if "--out" in args:
            out = args[args.index("--out") + 1]
            args = args[:args.index("--out")]
        src = None
        if "--src" in args:
            src = args[args.index("--src") + 1]
            args = args[:args.index("--src")] + args[args.index("--src") + 2:]
        real(sys.argv[2], args, out, src)
