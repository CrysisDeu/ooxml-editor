# Render sheets with LibreOffice (UNO) as 96-dpi PNGs whose origin is A1, and save each cell's position, size,
# formatted string and merge area. Run with LibreOffice's own python:
#   /opt/libreoffice26.8/program/python capture-lo.py <worker-id> <outdir> <file.xlsx>...
import uno, sys, os, time, subprocess, json, shutil
from com.sun.star.beans import PropertyValue
from com.sun.star.table import CellRangeAddress
def pv(n, v):
    p = PropertyValue(); p.Name = n; p.Value = v; return p
wid, out, files = sys.argv[1], sys.argv[2], sys.argv[3:]
MAXR, MAXC, SHEETS = int(os.environ.get("MAXR", 60)), int(os.environ.get("MAXC", 20)), int(os.environ.get("SHEETS", 3))
os.makedirs(out, exist_ok=True)
prof = f"/tmp/xlsx-style/lo/prof{wid}"
pipe = f"xlsxstyle{wid}"
def start():
    p = subprocess.Popen(["/opt/libreoffice26.8/program/soffice.bin", "--headless", "--invisible", "--norestore", "--nologo",
                          f"-env:UserInstallation=file://{prof}", f"--accept=pipe,name={pipe};urp;"])
    local = uno.getComponentContext()
    res = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
    for i in range(240):
        try:
            ctx = res.resolve(f"uno:pipe,name={pipe};urp;StarOffice.ComponentContext")
            return p, ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
        except Exception:
            time.sleep(0.5)
    p.kill(); raise SystemExit("no connection")
proc, desk = start()
def col(c):
    s = ""; c += 1
    while c: s = chr(65 + (c - 1) % 26) + s; c = (c - 1) // 26
    return s
for f in files:
    base = os.path.basename(f).rsplit(".", 1)[0]
    meta = {"file": f, "sheets": []}
    try:
        doc = desk.loadComponentFromURL(uno.systemPathToFileUrl(os.path.abspath(f)), "_blank", 0, (pv("Hidden", True),))
        n = doc.Sheets.Count
        for s in range(min(n, SHEETS)):
            sh = doc.Sheets.getByIndex(s)
            ps = doc.StyleFamilies.getByName("PageStyles").getByName(sh.PageStyle)
            for k in ("LeftMargin", "TopMargin", "RightMargin", "BottomMargin"): setattr(ps, k, 0)
            ps.HeaderIsOn = False; ps.FooterIsOn = False; ps.ScaleToPages = 0; ps.ScaleToPagesX = 0; ps.ScaleToPagesY = 0; ps.PageScale = 100
            ps.IsLandscape = False; ps.Width = 60000; ps.Height = 160000
            ps.PrintGrid = False; ps.PrintHeaders = False; ps.CenterHorizontally = False; ps.CenterVertically = False
            a = CellRangeAddress(); a.Sheet = s; a.StartColumn = 0; a.StartRow = 0; a.EndColumn = MAXC - 1; a.EndRow = MAXR - 1
            sh.setPrintAreas((a,))
            sh.setTitleRows(CellRangeAddress()) if False else None
            cells = []
            for r in range(MAXR):
                rowv = sh.Rows.getByIndex(r).IsVisible
                for c in range(MAXC):
                    cell = sh.getCellByPosition(c, r)
                    cur = sh.createCursorByRange(cell); cur.collapseToMergedArea()
                    ma = cur.RangeAddress
                    merged = (ma.EndColumn > ma.StartColumn or ma.EndRow > ma.StartRow)
                    w, h = cell.Size.Width, cell.Size.Height
                    if merged and ma.StartColumn == c and ma.StartRow == r:
                        w, h = cur.Size.Width, cur.Size.Height
                    cells.append({"ref": col(c) + str(r + 1), "r": r, "c": c, "x": cell.Position.X, "y": cell.Position.Y, "w": w, "h": h,
                                  "t": cell.String, "vis": bool(rowv and sh.Columns.getByIndex(c).IsVisible),
                                  "merge": [ma.StartColumn, ma.StartRow, ma.EndColumn, ma.EndRow] if merged else None})
            png = os.path.abspath(os.path.join(out, f"{base}__s{s}.lo.png"))
            # Calc's PNG export paints the first sheet's first page: keep only this sheet (strings are read above)
            for name in [x for x in doc.Sheets.ElementNames if x != sh.Name]:
                doc.Sheets.removeByName(name)
            doc.storeToURL(uno.systemPathToFileUrl(png), (pv("FilterName", "calc_png_Export"),
                pv("FilterData", uno.Any("[]com.sun.star.beans.PropertyValue", (pv("PixelWidth", 2268), pv("PixelHeight", 6048))))))
            meta["sheets"].append({"name": sh.Name, "cells": cells, "png": png, "scale": 2268 / 60000})
            doc.close(True)
            doc = desk.loadComponentFromURL(uno.systemPathToFileUrl(os.path.abspath(f)), "_blank", 0, (pv("Hidden", True),))
        doc.close(True)
        print("ok", base, len(meta["sheets"]), flush=True)
    except Exception as e:
        print("fail", base, str(e)[:200], flush=True)
        try: proc.kill()
        except Exception: pass
        proc, desk = start()
    with open(os.path.join(out, f"{base}.lo.json"), "w") as fh: json.dump(meta, fh)
try: desk.terminate()
except Exception: pass
time.sleep(1); proc.kill()
