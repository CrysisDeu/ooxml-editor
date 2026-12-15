#!/usr/bin/env node
// Runs on `npm install` / `npm ci` (root "postinstall"). Small fixes in the pinned viewer @silurus/ooxml 0.91.2,
// each written so it can go upstream as a pull request (the source-level diff and its PR text are in the
// xlsx-style handover). The first is p-pptx's; the rest are xlsx-style's Excel style rendering fixes.
//
// patch-package was tried: the files are minified to one line, so its patch is 1.9 MB. Each fix here is a
// regular expression over the minified build that must match a known number of sites (the main-thread copy
// and the render workers), is idempotent (a fix already applied is counted, not applied twice), and refuses to
// guess when the package changed: any other count throws.
// shortcut: string patch of a minified build; drop each fix when upstream ships it (re-check on any version bump).
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const PINNED = "0.91.2";
const Q = "[\"`]"; // the build quotes strings with " on the main thread and ` in the workers
const here = path.dirname(fileURLToPath(import.meta.url));
const ICON_FN = fs.readFileSync(path.join(here, "ooxml-patches/cf-icon.js"), "utf8").replace(/^\s*\/\/.*$/gm, "");

/** name, how many sites 0.91.2 has, the pattern of the unpatched code, its replacement, and the patched form. */
const FIXES = [
  {
    // p-pptx: a chart picture fill tiled with no `dpi` (ECMA-376 Part 1, 20.1.8.14) defaults to 96.
    name: "chart tile dpi default",
    sites: 4,
    from: new RegExp(`s=t\\.flip\\?\\?(${Q})none\\1,c=e\\.dpi;`, "g"),
    to: "s=t.flip??$1none$1,c=e.dpi??96;",
    done: new RegExp(`s=t\\.flip\\?\\?${Q}none${Q},c=e\\.dpi\\?\\?96;`, "g"),
  },
  {
    // xlsx-style 1: underline 1 px in the text colour, just below the baseline (it was a 0.5 px rule under the
    // descenders, painted grey and under the cell's bottom gridline); a double underline is two 1 px rules.
    // Rich-text runs: the decoration y per text baseline.
    name: "rich-text underline and strike position",
    sites: 2,
    from: /\{underline:(\w)\+Math\.round\((\w)\*\.55\),strike:\1\}:(\w)===(["`])bottom\4\?\{underline:\1\+1,strike:\1-Math\.round\(\2\*\.35\)\}:\{underline:\1\+\2\+1,/g,
    to: "{underline:$1+Math.round($2*.35),strike:$1}:$3===$4bottom$4?{underline:$1-Math.round($2*.15),strike:$1-Math.round($2*.5)}:{underline:$1+Math.round($2*.85),",
    done: /\{underline:\w\+Math\.round\(\w\*\.35\),strike:\w\}:\w===["`]bottom["`]\?\{underline:\w-Math\.round\(\w\*\.15\)/g,
  },
  {
    name: "plain-cell underline position",
    sites: 2,
    from: new RegExp(`(\\w)===(${Q})top\\2\\?(\\w)\\+2\\+(\\w)\\+1:\\1===\\2center\\2\\?\\3\\+(\\w)\\/2\\+Math\\.round\\(\\4\\*\\.55\\):\\3\\+\\5-2\\+1\\)`, "g"),
    to: "$1===$2top$2?$3+2+$4-Math.round($4*.15):$1===$2center$2?$3+$5/2+Math.round($4*.35):$3+$5-2-Math.round($4*.15))",
    done: new RegExp(`\\w===${Q}top${Q}\\?\\w\\+2\\+(\\w)-Math\\.round\\(\\1\\*\\.15\\):`, "g"),
  },
  {
    name: "decoration line 1 px",
    sites: 2,
    from: /e\.lineWidth=\.5,e\.beginPath\(\),a\)\{let i=r-1,a=r\+1,(\w)=i\+(\w+)\(i,\.5,o\),(\w)=a\+\2\(a,\.5,o\);([^}]*)\}else\{let i=r\+\2\(r,\.5,o\);/g,
    to: "e.lineWidth=1,e.beginPath(),a){let i=r-1,a=r+1,$1=i+$2(i,1,o),$3=a+$2(a,1,o);$4}else{let i=r+$2(r,1,o);",
    done: /e\.lineWidth=1,e\.beginPath\(\),a\)\{let i=r-1,a=r\+1,\w=i\+\w+\(i,1,o\)/g,
  },
  {
    // xlsx-style 2: a strike sits through the middle of the lower-case letters; bottom-aligned cells drew it at
    // 0.35 of the size above the em box's bottom, i.e. on the baseline, where it reads as an underline.
    name: "plain-cell strike position and width",
    sites: 2,
    from: /-2-Math\.round\((\w)\*\.35\)\)\+(\w),(\w)=(\w)\+(\w+)\(\4,\.5,(\w)\);e\.save\(\),e\.strokeStyle=([^;]{0,60}?),e\.lineWidth=\.5,/g,
    to: "-2-Math.round($1*.5))+$2,$3=$4+$5($4,1,$6);e.save(),e.strokeStyle=$7,e.lineWidth=1,",
    done: /-2-Math\.round\(\w\*\.5\)\)\+\w,\w=\w\+\w+\(\w,1,\w\);e\.save\(\),e\.strokeStyle=[^;]{0,60}?,e\.lineWidth=1,/g,
  },
  {
    name: "rich-text strike width",
    sites: 2,
    from: /let (\w)=(\w)\.strike\+(\w),(\w)=\1\+(\w+)\(\1,\.5,(\w)\);e\.save\(\),e\.strokeStyle=([^;]{0,60}?),e\.lineWidth=\.5,/g,
    to: "let $1=$2.strike+$3,$4=$1+$5($1,1,$6);e.save(),e.strokeStyle=$7,e.lineWidth=1,",
    done: /let (\w)=\w\.strike\+\w,\w=\1\+\w+\(\1,1,\w\);e\.save\(\),e\.strokeStyle=[^;]{0,60}?,e\.lineWidth=1,/g,
  },
  {
    // xlsx-style 3: a double border is two 1 px lines with a 1 px gap (ECMA-376 Part 1, 18.18.3). Stroked on
    // whole-pixel coordinates each 1 px line covered two device rows at half strength: one 4 px grey bar.
    // The lines now sit on pixel centres (as the viewer's crisp-line helper places every other border).
    name: "double border on pixel centres",
    sites: 4,
    perFile: 2, // the horizontal and the vertical edge
    from: /let o=(\w)===(\w),s=o\?\2-1:\2\+(\w)\+1,c=o\?\2\+1:\2\+\3-1,/g,
    to: "let o_=$1===$2,s=(o_?$2-1:$2+$3+1)+(Math.round(o)%2?.5/o:0),c=(o_?$2+1:$2+$3-1)+(Math.round(o)%2?.5/o:0),",
    done: /let o_=\w===\w,s=\(o_\?\w-1:\w\+\w\+1\)\+\(Math\.round\(o\)%2\?\.5\/o:0\)/g,
  },
  {
    // xlsx-style 7: horizontal="justify" wraps the text inside the cell, as Excel does (it sets no wrapText);
    // the viewer drew one line running past the cell. The wrapped lines are left-aligned: the last line of a
    // justified paragraph is, and the inner lines are not stretched (a known limit of this fix).
    name: "justify wraps",
    sites: 2,
    from: new RegExp(`function ([\\w$]+)\\(e,t\\)\\{let n=([\\w$]+)\\(e,t\\)\\?\\?\\{fontId:0,fillId:0,borderId:0,numFmtId:0,alignH:null,alignV:null,wrapText:!1\\};(?!n\\.alignH===)`, "g"),
    to: (m) => m.replace(/;$/, ";n.alignH===\"justify\"&&!n.wrapText&&(n={...n,wrapText:!0});"),
    done: /n\.alignH==="justify"&&!n\.wrapText&&\(n=\{\.\.\.n,wrapText:!0\}\);/g,
  },
  {
    // xlsx-style 4: Excel's icon set shapes (arrows, flags, traffic lights, signs, symbols, ratings, quarters,
    // stars, triangles, boxes) instead of one generic triangle / circle per set.
    name: "conditional-format icon set shapes",
    sites: 2,
    from: new RegExp(`function (\\w+)\\(e,t,n,r,i,a\\)\\{if\\(t===(${Q})NoIcons\\2\\)return;`, "g"),
    to: (_m, fn, q) => `${ICON_FN}function ${fn}(e,t,n,r,i,a){if(__oxeCfIcon(e,t,n,r,i,a))return;if(t===${q}NoIcons${q})return;`,
    done: /if\(__oxeCfIcon\(e,t,n,r,i,a\)\)return;/g,
  },
  {
    // xlsx-style 5: built-in number formats 12 and 13 are the fractions `# ?/?` and `# ??/??` (ECMA-376
    // Part 1, 18.8.30); the viewer had no entry and painted the raw number.
    name: "built-in fraction formats 12 and 13",
    sites: 2,
    from: new RegExp(`11:(${Q})0\\.00E\\+00\\1,37:`, "g"),
    to: "11:$10.00E+00$1,12:$1# ?/?$1,13:$1# ??/??$1,37:",
    done: new RegExp(`11:${Q}0\\.00E\\+00${Q},12:`, "g"),
  },
  {
    // xlsx-style 6: an elapsed-time format with no fraction of a second (`[h]:mm:ss`, built-in 46) shows the
    // duration rounded to the second, as Excel does; the viewer truncated it.
    name: "elapsed time rounds to the second",
    sites: 4,
    from: new RegExp(`if\\(!Number\\.isFinite\\(e\\)\\|\\|!Number\\.isFinite\\(e\\*864e5\\)\\|\\|!(\\w)&&!\\w\\)return(${Q})#\\2;let (\\w)=10\\*\\*\\(3-\\((\\w)\\|\\|3\\)\\)`, "g"),
    to: (m, el, _q, l, s) => m.replace(`10**(3-(${s}||3))`, `10**(3-(${s}||(${el}?0:3)))`),
    done: /let \w=10\*\*\(3-\(\w\|\|\(\w\?0:3\)\)\)/g,
  },
];

let dir;
try {
  // The package exports no package.json; its dist sits next to it (as roundtrip-harness viewer.ts finds it).
  dir = path.dirname(path.dirname(fileURLToPath(import.meta.resolve("@silurus/ooxml/pptx"))));
} catch {
  console.log("patch-ooxml: @silurus/ooxml not installed, nothing to patch");
  process.exit(0);
}
const version = JSON.parse(fs.readFileSync(path.join(dir, "package.json"), "utf8")).version;
if (version !== PINNED) {
  console.warn(`patch-ooxml: @silurus/ooxml is ${version}, the patches are for ${PINNED}; not applied (re-check each: HANDOVER of xlsx-style, p-pptx)`);
  process.exit(0);
}
const dist = path.join(dir, "dist");
const files = [...fs.readdirSync(dist).map((f) => path.join(dist, f)), ...fs.readdirSync(path.join(dist, "assets")).map((f) => path.join(dist, "assets", f))]
  .filter((f) => f.endsWith(".js"));
const count = (s, re) => (s.match(re) ?? []).length;
const tally = FIXES.map(() => ({ patched: 0, already: 0 }));
for (const f of files) {
  let s = fs.readFileSync(f, "utf8");
  const before = s;
  FIXES.forEach((fix, k) => {
    tally[k].already += count(s, fix.done);
    const n = count(s, fix.from);
    const per = fix.perFile ?? 1;
    if (n > 0 && n !== per) throw new Error(`patch-ooxml: "${fix.name}" matches ${n} times in ${f}, expected ${per}`);
    if (n > 0) {
      const had = count(s, fix.done);
      s = s.replace(fix.from, fix.to);
      if (count(s, fix.done) !== had + n) throw new Error(`patch-ooxml: "${fix.name}" did not produce its patched form in ${f}`);
      tally[k].patched += n;
    }
  });
  if (s !== before) fs.writeFileSync(f, s);
}
FIXES.forEach((fix, k) => {
  const { patched, already } = tally[k];
  if (patched + already !== fix.sites) throw new Error(`patch-ooxml: "${fix.name}": expected ${fix.sites} sites in @silurus/ooxml ${PINNED}, found ${patched + already}`);
  console.log(`patch-ooxml: ${fix.name}, ${patched} patched, ${already} already patched`);
});
