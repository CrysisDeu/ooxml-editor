# Build style-probe workbooks, one sheet per feature group. Every case is one row:
#   A = case id (plain), B = the styled target cell, C = a second target where a case needs two.
# Written as raw SpreadsheetML (ECMA-376 Part 1, 18) so each case exercises exactly one style feature.
# usage: python3 make-probes.py <outdir>   -> probes.xlsx (+ cases.json: sheet, row, feature, label, check)
import json, os, sys, zipfile
from xml.sax.saxutils import escape

OUT = sys.argv[1]
os.makedirs(OUT, exist_ok=True)

THEME = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme"><a:themeElements>
<a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1>
<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1>
<a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>
<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink>
<a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme>
<a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>
<a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
</a:fmtScheme></a:themeElements></a:theme>"""

SAMPLE = "Sample Ag 123"


class Styles:
    def __init__(self):
        self.fonts = ['<font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/><scheme val="minor"/></font>']
        self.fills = ['<fill><patternFill patternType="none"/></fill>', '<fill><patternFill patternType="gray125"/></fill>']
        self.borders = ['<border><left/><right/><top/><bottom/><diagonal/></border>']
        self.numfmts = []
        self.xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>']
        self.dxfs = []

    def _idx(self, lst, xml):
        if xml not in lst:
            lst.append(xml)
        return lst.index(xml)

    def xf(self, font=None, fill=None, border=None, align=None, numfmt=0):
        f = self._idx(self.fonts, font) if font else 0
        fi = self._idx(self.fills, fill) if fill else 0
        b = self._idx(self.borders, border) if border else 0
        if isinstance(numfmt, str):
            nid = None
            for i, (k, c) in enumerate(self.numfmts):
                if c == numfmt:
                    nid = k
            if nid is None:
                nid = 164 + len(self.numfmts)
                self.numfmts.append((nid, numfmt))
            numfmt = nid
        a = f'<alignment {align}/>' if align else ''
        flags = ''.join(' %s="1"' % k for k, on in (("applyNumberFormat", numfmt), ("applyFont", font), ("applyFill", fill),
                                                    ("applyBorder", border), ("applyAlignment", align)) if on)
        x = f'<xf numFmtId="{numfmt}" fontId="{f}" fillId="{fi}" borderId="{b}" xfId="0"{flags}>{a}</xf>'
        return self._idx(self.xfs, x)

    def dxf(self, xml):
        self.dxfs.append(f'<dxf>{xml}</dxf>')
        return len(self.dxfs) - 1

    def xml(self):
        nf = ''.join(f'<numFmt numFmtId="{k}" formatCode="{escape(c, {chr(34): "&quot;"})}"/>' for k, c in self.numfmts)
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                + (f'<numFmts count="{len(self.numfmts)}">{nf}</numFmts>' if self.numfmts else '')
                + f'<fonts count="{len(self.fonts)}">{"".join(self.fonts)}</fonts>'
                + f'<fills count="{len(self.fills)}">{"".join(self.fills)}</fills>'
                + f'<borders count="{len(self.borders)}">{"".join(self.borders)}</borders>'
                + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
                + f'<cellXfs count="{len(self.xfs)}">{"".join(self.xfs)}</cellXfs>'
                + '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
                + f'<dxfs count="{len(self.dxfs)}">{"".join(self.dxfs)}</dxfs>'
                + '</styleSheet>')


S = Styles()


def font(sz=11, name="Calibri", b=False, i=False, u=None, strike=False, color='theme="1"', vert=None):
    return ('<font>' + ('<b/>' if b else '') + ('<i/>' if i else '') + ('<strike/>' if strike else '')
            + (f'<u val="{u}"/>' if u and u != "single" else ('<u/>' if u == "single" else ''))
            + (f'<vertAlign val="{vert}"/>' if vert else '')
            + f'<sz val="{sz}"/><color {color}/><name val="{name}"/><family val="2"/></font>')


def solid(color):
    return f'<fill><patternFill patternType="solid"><fgColor {color}/><bgColor indexed="64"/></patternFill></fill>'


def pattern(p, fg='rgb="FF1F4E79"', bg='rgb="FFFFFF00"'):
    return f'<fill><patternFill patternType="{p}"><fgColor {fg}/><bgColor {bg}/></patternFill></fill>'


def side(tag, style, color='rgb="FF000000"'):
    return f'<{tag} style="{style}"><color {color}/></{tag}>' if style else f'<{tag}/>'


def box(style, color='rgb="FF000000"'):
    return '<border>' + ''.join(side(t, style, color) for t in ("left", "right", "top", "bottom")) + '<diagonal/></border>'


sheets = []   # (name, rows xml builder data)
cases = []


class Sheet:
    def __init__(self, name, colw=(30, 24, 24, 12), rowh=36, extra=""):
        self.name, self.colw, self.rowh, self.extra = name, colw, rowh, extra
        self.rows = {}       # r -> list of (col, xml)
        self.rowattr = {}
        self.cols_extra = None
        self.merges = []
        self.cf = []
        self.view = ""
        self.fmtpr = ""
        self.n = 1
        self.gap = 0
        sheets.append(self)

    def cell(self, r, c, v=None, s=0, f=None):
        ref = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"[c] + str(r)
        sa = f' s="{s}"' if s else ''
        if v is None and f is None:
            x = f'<c r="{ref}"{sa}/>'
        elif f is not None:
            x = f'<c r="{ref}"{sa}><f>{escape(f)}</f></c>'
        elif isinstance(v, str):
            x = f'<c r="{ref}"{sa} t="inlineStr"><is><t xml:space="preserve">{escape(v)}</t></is></c>'
        elif isinstance(v, bool):
            x = f'<c r="{ref}"{sa} t="b"><v>{int(v)}</v></c>'
        else:
            x = f'<c r="{ref}"{sa}><v>{v}</v></c>'
        self.rows.setdefault(r, []).append((c, x))

    def case(self, feature, label, s=0, v=SAMPLE, check="ink", s2=None, v2=None, rowattr=None, expect=None):
        self.n += 1 + self.gap
        r = self.n
        self.cell(r, 0, f"{feature}: {label}")
        self.cell(r, 1, v, s)
        if v2 == "BLANK":
            self.cell(r, 2, None, s2 or 0)
        elif s2 is not None or v2 is not None:
            self.cell(r, 2, v2 if v2 is not None else v, s2 or 0)
        if rowattr:
            self.rowattr[r] = rowattr
        cases.append({"sheet": len(sheets) - 1, "sheetName": self.name, "row": r, "feature": feature, "label": label, "check": check, "value": v if isinstance(v, (int, float)) and not isinstance(v, bool) else None, **({"expect": expect} if expect is not None else {})})
        return r

    def xml(self):
        cols = self.cols_extra or ''.join(f'<col min="{i+1}" max="{i+1}" width="{w}" customWidth="1"/>' for i, w in enumerate(self.colw))
        rows = []
        for r in sorted(self.rows):
            attr = self.rowattr.get(r, f'ht="{self.rowh}" customHeight="1"' if self.rowh else '')
            rows.append(f'<row r="{r}" {attr}>' + ''.join(x for _, x in sorted(self.rows[r])) + '</row>')
        merges = (f'<mergeCells count="{len(self.merges)}">' + ''.join(f'<mergeCell ref="{m}"/>' for m in self.merges) + '</mergeCells>') if self.merges else ''
        return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
                'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" '
                'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
                'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
                + (self.view or '<sheetViews><sheetView workbookViewId="0"/></sheetViews>')
                + (self.fmtpr or '<sheetFormatPr defaultRowHeight="15"/>')
                + f'<cols>{cols}</cols><sheetData>{"".join(rows)}</sheetData>{merges}{"".join(self.cf)}'
                + '<pageMargins left="0" right="0" top="0" bottom="0" header="0" footer="0"/>' + self.extra
                + '</worksheet>')


# ---------------- fonts ----------------
sh = Sheet("fonts")
sh.case("font.plain", "Calibri 11 (reference)", 0)
for name in ("Arial", "Times New Roman", "Courier New", "Cambria", "Verdana", "Georgia"):
    sh.case("font.family", name, S.xf(font=font(name=name)), check="ink")
for sz in (8, 14, 20, 28):
    sh.case("font.size", f"{sz}pt", S.xf(font=font(sz=sz)), check="ink")
sh.case("font.bold", "bold", S.xf(font=font(b=True)), check="ink")
sh.case("font.italic", "italic", S.xf(font=font(i=True)), check="italic")
sh.case("font.bold", "bold italic", S.xf(font=font(b=True, i=True)), check="italic")
for u in ("single", "double", "singleAccounting", "doubleAccounting"):
    sh.case("font.underline", u, S.xf(font=font(u=u)), check="lines")
sh.case("font.strike", "strike", S.xf(font=font(strike=True)), check="lines")
sh.case("font.color", "rgb C00000", S.xf(font=font(color='rgb="FFC00000"')), check="inkcolor")
sh.case("font.color", "rgb 00B050", S.xf(font=font(color='rgb="FF00B050"')), check="inkcolor")
sh.case("font.color", "theme 4 (accent1)", S.xf(font=font(color='theme="4"')), check="inkcolor")
sh.case("font.color", "theme 5 tint -0.5", S.xf(font=font(color='theme="5" tint="-0.499984740745262"')), check="inkcolor")
sh.case("font.color", "indexed 10 (red)", S.xf(font=font(color='indexed="10"')), check="inkcolor")
sh.case("font.color", "indexed 12 (blue)", S.xf(font=font(color='indexed="12"')), check="inkcolor")
sh.case("font.size", "superscript 14", S.xf(font=font(sz=14, vert="superscript")), check="ink")
sh.case("font.family", "theme major (Calibri Light) 16", S.xf(font='<font><sz val="16"/><color theme="1"/><name val="Calibri Light"/><family val="2"/><scheme val="major"/></font>'), check="ink")

# ---------------- colours ----------------
sh = Sheet("colors")
for th in range(10):
    for tint in (0, 0.79998168889431442, 0.39997558519241921, -0.249977111117893, -0.499984740745262):
        t = f' tint="{tint}"' if tint else ''
        sh.case("color.theme", f"fill theme {th} tint {round(tint, 2)}", S.xf(fill=solid(f'theme="{th}"{t}')), v="", check="bg")
for ix in (2, 3, 4, 5, 6, 7, 8, 9, 13, 17, 22, 23, 29, 40, 44, 46, 51, 55, 63):
    sh.case("color.indexed", f"fill indexed {ix}", S.xf(fill=solid(f'indexed="{ix}"')), v="", check="bg")
sh.case("color.rgb", "fill rgb 7F7F7F with alpha 00", S.xf(fill=solid('rgb="007F7F7F"')), v="", check="bg")
sh.case("color.rgb", "fill rgb 6 digits FF9900", S.xf(fill=solid('rgb="FF9900"')), v="", check="bg")
sh.case("color.auto", "font auto=1", S.xf(font=font(color='auto="1"')), check="inkcolor")
sh.case("color.indexed", "font indexed 64 (system fg)", S.xf(font=font(color='indexed="64"')), check="inkcolor")

# ---------------- fills ----------------
sh = Sheet("fills")
for p in ("solid", "darkGray", "mediumGray", "lightGray", "gray125", "gray0625", "darkHorizontal", "darkVertical", "darkDown",
          "darkUp", "darkGrid", "darkTrellis", "lightHorizontal", "lightVertical", "lightDown", "lightUp", "lightGrid", "lightTrellis"):
    sh.case("fill.pattern", p, S.xf(fill=pattern(p)), v="", check="pattern")
sh.case("fill.pattern", "solid with only bgColor (Excel ignores bg)", S.xf(fill='<fill><patternFill patternType="solid"><bgColor rgb="FF00FF00"/></patternFill></fill>'), v="", check="bg")
sh.case("fill.pattern", "patternFill no type, fgColor (none)", S.xf(fill='<fill><patternFill><fgColor rgb="FFFF0000"/></patternFill></fill>'), v="", check="bg")
grad = lambda attrs, s1, s2: f'<fill><gradientFill {attrs}><stop position="0"><color rgb="{s1}"/></stop><stop position="1"><color rgb="{s2}"/></stop></gradientFill></fill>'
sh.case("fill.gradient", "linear 0deg red->blue", S.xf(fill=grad('degree="0"', "FFFF0000", "FF0000FF")), v="", check="gradient")
sh.case("fill.gradient", "linear 90deg red->blue", S.xf(fill=grad('degree="90"', "FFFF0000", "FF0000FF")), v="", check="gradient")
sh.case("fill.gradient", "linear 45deg white->green", S.xf(fill=grad('degree="45"', "FFFFFFFF", "FF00B050")), v="", check="gradient")
sh.case("fill.gradient", "path centre white->blue", S.xf(fill=grad('type="path" left="0.5" right="0.5" top="0.5" bottom="0.5"', "FFFFFFFF", "FF0070C0")), v="", check="gradient")
sh.case("fill.gradient", "3 stops red-white-red 0deg", S.xf(fill='<fill><gradientFill degree="0"><stop position="0"><color rgb="FFFF0000"/></stop><stop position="0.5"><color rgb="FFFFFFFF"/></stop><stop position="1"><color rgb="FFFF0000"/></stop></gradientFill></fill>'), v="", check="gradient")

# ---------------- borders ----------------
sh = Sheet("borders", colw=(44, 24, 4, 24), rowh=36)
sh.gap = 1
for st in ("thin", "medium", "thick", "dashed", "dotted", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot",
           "dashDotDot", "mediumDashDotDot", "slantDashDot"):
    sh.case("border.style", st, S.xf(border=box(st)), v="", check="border")
sh.case("border.color", "thin red", S.xf(border=box("thin", 'rgb="FFFF0000"')), v="", check="border")
sh.case("border.color", "medium theme 4", S.xf(border=box("medium", 'theme="4"')), v="", check="border")
sh.case("border.color", "thick indexed 17", S.xf(border=box("thick", 'indexed="17"')), v="", check="border")
sh.case("border.side", "bottom only medium", S.xf(border='<border><left/><right/><top/><bottom style="medium"><color auto="1"/></bottom><diagonal/></border>'), v="", check="border")
sh.case("border.side", "left thick + right dotted", S.xf(border='<border><left style="thick"><color rgb="FF000000"/></left><right style="dotted"><color rgb="FF000000"/></right><top/><bottom/><diagonal/></border>'), v="", check="border")
sh.case("border.diagonal", "diagonal down thin", S.xf(border='<border diagonalDown="1"><left/><right/><top/><bottom/><diagonal style="thin"><color rgb="FF000000"/></diagonal></border>'), v="", check="diagonal")
sh.case("border.diagonal", "diagonal up medium", S.xf(border='<border diagonalUp="1"><left/><right/><top/><bottom/><diagonal style="medium"><color rgb="FFFF0000"/></diagonal></border>'), v="", check="diagonal")
sh.case("border.diagonal", "both diagonals dashed", S.xf(border='<border diagonalUp="1" diagonalDown="1"><left/><right/><top/><bottom/><diagonal style="dashed"><color rgb="FF000000"/></diagonal></border>'), v="", check="diagonal")
sh.case("border.diagonal", "diagonal double", S.xf(border='<border diagonalDown="1"><left/><right/><top/><bottom/><diagonal style="double"><color rgb="FF000000"/></diagonal></border>'), v="", check="diagonal")

# ---------------- alignment ----------------
sh = Sheet("align", colw=(30, 24, 24, 12), rowh=48)
for h in ("left", "center", "right"):
    sh.case("align.horizontal", f"text {h}", S.xf(align=f'horizontal="{h}"'), v="Ag", check="pos")
sh.case("align.horizontal", "general text (left)", 0, v="Ag", check="pos")
sh.case("align.horizontal", "general number (right)", 0, v=123, check="pos")
sh.case("align.horizontal", "general boolean (center)", 0, v=True, check="pos")
sh.case("align.horizontal", "fill (repeat)", S.xf(align='horizontal="fill"'), v="ab", check="ink")
sh.case("align.horizontal", "justify long", S.xf(align='horizontal="justify"'), v="justify this rather long sentence across lines", check="ink")
sh.case("align.horizontal", "distributed", S.xf(align='horizontal="distributed"'), v="Ag Bh", check="ink")
r = sh.case("align.horizontal", "centerContinuous B:C", S.xf(align='horizontal="centerContinuous"'), v="Across", s2=S.xf(align='horizontal="centerContinuous"'), v2="BLANK", check="poswide")
for v in ("top", "center", "bottom"):
    sh.case("align.vertical", f"vertical {v}", S.xf(align=f'vertical="{v}"'), v="Ag", check="pos")
sh.case("align.vertical", "vertical default (bottom)", 0, v="Ag", check="pos")
sh.case("align.wrap", "wrapText", S.xf(align='wrapText="1" vertical="top"'), v="this text should wrap onto more than one line", check="lines_n")
sh.case("align.wrap", "no wrap (overflows)", S.xf(align='vertical="top"'), v="this text should not wrap onto more lines", check="lines_n")
for i in (1, 3):
    sh.case("align.indent", f"indent {i} left", S.xf(align=f'horizontal="left" indent="{i}"'), v="Ag", check="pos")
sh.case("align.indent", "indent 2 right", S.xf(align='horizontal="right" indent="2"'), v="Ag", check="pos")
for rot in (45, 90, 135, 180, 255):
    sh.case("align.rotation", f"textRotation {rot}", S.xf(align=f'textRotation="{rot}" horizontal="center" vertical="center"'), v="Rot ABC", check="shape", rowattr='ht="72" customHeight="1"')
sh.case("align.shrink", "shrinkToFit", S.xf(align='shrinkToFit="1"'), v="This long text must shrink to fit", check="ink")
sh.case("align.rtl", "readingOrder 2", S.xf(align='readingOrder="2"'), v="Ag", check="pos")

# ---------------- number formats ----------------
sh = Sheet("numfmt", colw=(34, 24, 24, 12), rowh=22)
for nid in (1, 2, 3, 4, 9, 10, 11, 12, 13, 14, 15, 16, 17, 18, 19, 20, 21, 22, 37, 38, 39, 40, 45, 46, 47, 48, 49):
    v = 45291.5678 if nid in (14, 15, 16, 17, 18, 19, 20, 21, 22, 45, 46, 47) else (-1234.5678 if nid in (37, 38, 39, 40) else 0.123456 if nid in (9, 10, 13, 12) else 1234567.891)
    sh.case("numfmt.builtin", f"id {nid}", S.xf(numfmt=nid), v=v, check="text")
for code, v in (("yyyy-mm-dd hh:mm:ss", 45291.5678), ("dddd, mmmm d, yyyy", 45291), ("mmm-yy", 45291), ("[h]:mm:ss", 1.75),
                ("h:mm AM/PM", 0.75), ("mm:ss.0", 0.000123), ('"$"#,##0.00', 1234.5), ("[$€-407] #,##0.00", 1234.5),
                ("#,##0.00 [$€-1]", -1234.5), ("[$¥-411]#,##0", 98765), ("_($* #,##0.00_);_($* (#,##0.00);_($* \"-\"??_);_(@_)", 0),
                ("0.00%", 0.4567), ("0%", 1.5), ("0.00E+00", 123456), ("# ?/?", 1.375), ("# ??/??", 3.14159), ("00000", 42),
                ("#,##0;[Red]-#,##0", -500), ("[Blue][>100]0;[Red][<=100]0", 50), ("[Blue][>100]0;[Red][<=100]0", 150),
                ('0.0,," M"', 12345678), ("@", 123), ('"Text: "@', "abc"), ("[$-409]mmmm d, yyyy;@", 45291), ("[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy", 45291),
                ("[$-F400]h:mm:ss\\ AM/PM", 0.5), ("yyyy\\年m\\月d\\日", 45291), ("#,##0.00_);[Red](#,##0.00)", -12.5), ("0.000", 2.0004),
                ("General", 1234567890123), ("General", 0.000001234), ('#,##0 "kg"', 2500), ("[>=1000000]0.0,,\"M\";[>=1000]0.0,\"K\";0", 54321)):
    sh.case("numfmt.custom", code, S.xf(numfmt=code), v=v, check="text")
sh.case("numfmt.color", "[Red] negative colour", S.xf(numfmt="0;[Red]-0"), v=-7, check="inkcolor")

# ---------------- sizes ----------------
sh = Sheet("sizes", colw=(30, 2, 8.43, 20, 50, 0.5), rowh=0)
sh.fmtpr = '<sheetFormatPr defaultRowHeight="15" defaultColWidth="12"/>'
sh.cols_extra = ('<col min="1" max="1" width="30" customWidth="1"/><col min="2" max="2" width="2" customWidth="1"/>'
                 '<col min="3" max="3" width="8.43" customWidth="1"/><col min="4" max="4" width="20" customWidth="1"/>'
                 '<col min="5" max="5" width="50" customWidth="1"/><col min="6" max="6" width="0.5" customWidth="1"/>')
for ht in (6, 15, 30, 60, 100):
    sh.case("size.rowheight", f"row {ht}pt", 0, v="x", check="geom", rowattr=f'ht="{ht}" customHeight="1"')
sh.case("size.rowheight", "default row (no ht)", 0, v="x", check="geom", rowattr='')
sh.case("size.rowheight", "auto row with 28pt font", S.xf(font=font(sz=28)), v="Big", check="geom", rowattr='')
sh.case("size.colwidth", "widths 2/8.43/20/50/0.5 + default 12", 0, v="x", check="geomcols", rowattr='ht="20" customHeight="1"')

# ---------------- merged ----------------
sh = Sheet("merged", colw=(30, 12, 12, 12, 12), rowh=30)
sh.gap = 1
r = sh.case("merge.across", "B:D centre", S.xf(align='horizontal="center" vertical="center"'), v="Merged", check="merge")
sh.merges.append(f"B{r}:D{r}")
r = sh.case("merge.block", "B:C x 2 rows, fill + border", S.xf(fill=solid('rgb="FFFFE699"'), border=box("medium"), align='horizontal="center" vertical="center"'), v="Block", check="merge")
sh.merges.append(f"B{r}:C{r+1}")
for c in (1, 2):
    sh.cell(r + 1, c, None, S.xf(fill=solid('rgb="FFFFE699"'), border=box("medium"), align='horizontal="center" vertical="center"'))
sh.cell(r, 2, None, S.xf(fill=solid('rgb="FFFFE699"'), border=box("medium"), align='horizontal="center" vertical="center"'))
sh.n += 1
r = sh.case("merge.hidden", "merged area hides inner value", 0, v="Shown", check="merge")
sh.cell(r, 2, "HIDDEN")
sh.merges.append(f"B{r}:C{r}")
r = sh.case("merge.wrap", "merged wrap text", S.xf(align='wrapText="1" vertical="top"'), v="a long text that wraps inside a merged cell area", check="merge")
sh.merges.append(f"B{r}:E{r+1}")
sh.n += 1

# ---------------- conditional formatting ----------------
sh = Sheet("cf", colw=(30, 14, 14, 14, 14, 14, 14), rowh=24)
d_red = S.dxf('<font><b/><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill>')
d_green = S.dxf('<fill><patternFill><bgColor rgb="FFC6EFCE"/></patternFill></fill>')
d_border = S.dxf('<border><left style="thin"><color rgb="FFFF0000"/></left><right style="thin"><color rgb="FFFF0000"/></right><top style="thin"><color rgb="FFFF0000"/></top><bottom style="thin"><color rgb="FFFF0000"/></bottom></border>')
prio = [0]


def rule(sqref, body):
    prio[0] += 1
    sh.cf.append(f'<conditionalFormatting sqref="{sqref}">{body.replace("PRIO", str(prio[0]))}</conditionalFormatting>')


def cfrow(feature, label, vals, body, check="bg"):
    sh.n += 1
    r = sh.n
    sh.cell(r, 0, f"{feature}: {label}")
    for i, v in enumerate(vals):
        sh.cell(r, 1 + i, v)
    cases.append({"sheet": len(sheets) - 1, "sheetName": sh.name, "row": r, "feature": feature, "label": label, "check": check, "cols": len(vals)})
    rule(f"B{r}:{'BCDEFG'[len(vals)-1]}{r}", body)


vals = [1, 2, 3, 4, 5, 6]
cfrow("cf.colorscale", "2-colour white->red", vals, '<cfRule type="colorScale" priority="PRIO"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFFFFFFF"/><color rgb="FFF8696B"/></colorScale></cfRule>')
cfrow("cf.colorscale", "3-colour red-yellow-green", vals, '<cfRule type="colorScale" priority="PRIO"><colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/><color rgb="FFF8696B"/><color rgb="FFFFEB84"/><color rgb="FF63BE7B"/></colorScale></cfRule>')
cfrow("cf.colorscale", "3-colour theme colours", vals, '<cfRule type="colorScale" priority="PRIO"><colorScale><cfvo type="min"/><cfvo type="percentile" val="50"/><cfvo type="max"/><color theme="4"/><color theme="0"/><color theme="5"/></colorScale></cfRule>')
cfrow("cf.databar", "databar blue (2007)", vals, '<cfRule type="dataBar" priority="PRIO"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF638EC6"/></dataBar></cfRule>', check="bar")
cfrow("cf.databar", "databar num 0..10 red", vals, '<cfRule type="dataBar" priority="PRIO"><dataBar><cfvo type="num" val="0"/><cfvo type="num" val="10"/><color rgb="FFFF0000"/></dataBar></cfRule>', check="bar")
cfrow("cf.databar", "databar negative values", [-3, -1, 0, 1, 2, 3], '<cfRule type="dataBar" priority="PRIO"><dataBar><cfvo type="min"/><cfvo type="max"/><color rgb="FF63BE7B"/></dataBar></cfRule>', check="bar")
for iset in ("3Arrows", "3TrafficLights1", "3Symbols", "4Rating", "5Arrows", "5Quarters"):
    cfrow("cf.iconset", iset, vals, f'<cfRule type="iconSet" priority="PRIO"><iconSet iconSet="{iset}"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/>' + ('<cfvo type="percent" val="80"/>' if iset[0] in "45" else '') + ('<cfvo type="percent" val="90"/>' if iset[0] == "5" else '') + '</iconSet></cfRule>', check="icon")
cfrow("cf.iconset", "3Arrows showValue=0", vals, '<cfRule type="iconSet" priority="PRIO"><iconSet iconSet="3Arrows" showValue="0"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule>', check="icon")
cfrow("cf.cellis", "cellIs > 3 red", vals, f'<cfRule type="cellIs" dxfId="{d_red}" priority="PRIO" operator="greaterThan"><formula>3</formula></cfRule>')
cfrow("cf.cellis", "cellIs between 2 and 4 green", vals, f'<cfRule type="cellIs" dxfId="{d_green}" priority="PRIO" operator="between"><formula>2</formula><formula>4</formula></cfRule>')
cfrow("cf.expression", "expression MOD(B,2)=0", vals, f'<cfRule type="expression" dxfId="{d_green}" priority="PRIO"><formula>MOD(B{sh.n+1},2)=0</formula></cfRule>')
cfrow("cf.top10", "top 2", vals, f'<cfRule type="top10" dxfId="{d_red}" priority="PRIO" rank="2"/>')
cfrow("cf.aboveaverage", "above average", vals, f'<cfRule type="aboveAverage" dxfId="{d_green}" priority="PRIO"/>')
cfrow("cf.duplicate", "duplicate values", [1, 2, 2, 3, 3, 4], f'<cfRule type="duplicateValues" dxfId="{d_red}" priority="PRIO"/>')
cfrow("cf.text", "containsText 'a'", ["apple", "kiwi", "pear", "fig", "plum", "lime"], f'<cfRule type="containsText" dxfId="{d_green}" priority="PRIO" operator="containsText" text="a"><formula>NOT(ISERROR(SEARCH("a",B{sh.n+1})))</formula></cfRule>')
cfrow("cf.border", "dxf border when >4", vals, f'<cfRule type="cellIs" dxfId="{d_border}" priority="PRIO" operator="greaterThan"><formula>4</formula></cfRule>', check="border")
# fix expression rule's reference: it must name the first cell of the row it lives on
for i, x in enumerate(sh.cf):
    if "MOD(" in x:
        rr = [c for c in cases if c["label"] == "expression MOD(B,2)=0"][0]["row"]
        sh.cf[i] = x.replace("MOD(B" + x.split("MOD(B")[1].split(",")[0], f"MOD(B{rr}")

# ---------------- hidden rows / columns ----------------
sh = Sheet("hidden", colw=(30, 14, 14, 14), rowh=24)
sh.cols_extra = '<col min="1" max="1" width="30" customWidth="1"/><col min="2" max="2" width="14" customWidth="1"/><col min="3" max="3" width="14" hidden="1" customWidth="1"/><col min="4" max="4" width="14" customWidth="1"/>'
r = sh.case("hidden.col", "column C hidden", 0, v="B-visible", check="hidden")
sh.cell(r, 2, "C-hidden")
sh.cell(r, 3, "D-visible")
r = sh.case("hidden.row", "next row hidden", 0, v="above", check="hidden")
sh.cell(r + 1, 0, "hidden.row: HIDDEN ROW")
sh.cell(r + 1, 1, "hidden")
sh.rowattr[r + 1] = 'hidden="1"'
sh.n += 1
sh.case("hidden.row", "after hidden row", 0, v="below", check="hidden")
sh.case("hidden.zero", "row with ht=0", 0, v="zero", check="hidden", rowattr='ht="0" customHeight="1"')

# ---------------- gridlines off ----------------
sh = Sheet("nogrid", colw=(30, 14), rowh=24)
sh.view = '<sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews>'
sh.case("gridlines.off", "showGridLines=0", 0, v="no grid", check="grid")

# ---------------- grid colour ----------------
sh = Sheet("gridcolor", colw=(30, 14), rowh=24)
sh.view = '<sheetViews><sheetView defaultGridColor="0" colorId="10" workbookViewId="0"/></sheetViews>'
sh.case("gridlines.color", "gridline colour indexed 10 (red)", 0, v="red grid", check="grid")

# ---------------- frozen panes ----------------
sh = Sheet("frozen", colw=(30, 14, 14), rowh=24)
sh.view = '<sheetViews><sheetView workbookViewId="0"><pane xSplit="1" ySplit="2" topLeftCell="B3" activePane="bottomRight" state="frozen"/><selection pane="bottomRight" activeCell="B3" sqref="B3"/></sheetView></sheetViews>'
sh.case("frozen.panes", "frozen A + rows 1-2", 0, v="frozen", check="frozen")
for i in range(250):
    sh.cell(4 + i, 1, f"row {4+i}")

# ---------------- write ----------------
ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
wb = (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook {ns}><bookViews><workbookView/></bookViews><sheets>'
      + ''.join(f'<sheet name="{s.name}" sheetId="{i+1}" r:id="rId{i+1}"/>' for i, s in enumerate(sheets)) + '</sheets></workbook>')
rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + ''.join(f'<Relationship Id="rId{i+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i+1}.xml"/>' for i in range(len(sheets)))
        + f'<Relationship Id="rId{len(sheets)+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        + f'<Relationship Id="rId{len(sheets)+2}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>')
ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
      '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
      + ''.join(f'<Override PartName="/xl/worksheets/sheet{i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>' for i in range(len(sheets)))
      + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
      '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>')
root = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
with zipfile.ZipFile(os.path.join(OUT, "probes.xlsx"), "w", zipfile.ZIP_DEFLATED) as z:
    z.writestr("[Content_Types].xml", ct)
    z.writestr("_rels/.rels", root)
    z.writestr("xl/workbook.xml", wb)
    z.writestr("xl/_rels/workbook.xml.rels", rels)
    z.writestr("xl/styles.xml", S.xml())
    z.writestr("xl/theme/theme1.xml", THEME)
    for i, s in enumerate(sheets):
        z.writestr(f"xl/worksheets/sheet{i+1}.xml", s.xml())
json.dump(cases, open(os.path.join(OUT, "cases.json"), "w"), indent=0)
print(len(sheets), "sheets", len(cases), "cases")
