// Conditional-format icon sets drawn as Excel draws them (ECMA-376 Part 1, 18.18.42 ST_IconSetType, plus the
// x14 sets 3Stars, 3Triangles and 5Boxes of the MS-XLSX iconSet extension). Index 0 is the lowest icon of the set,
// after `reverse` (the caller resolves it). Returns false for a set it does not know, so the viewer's own
// drawing runs. Injected into @silurus/ooxml 0.91.2 by scripts/patch-ooxml.mjs; upstream PR text: HANDOVER.md.
function __oxeCfIcon(ctx, name, index, x, y, sz) {
  const n = parseInt(name, 10) || 3;
  const i = Math.max(0, Math.min(index, n - 1));
  const RED = "#E02B20", YEL = "#F6C000", GRN = "#29A745", GRY = "#808080", BLK = "#262626", BLU = "#2F75D6", PINK = "#F4A7A3";
  const c = sz / 2, cx = x + c, cy = y + c;
  const fill = (col) => { ctx.fillStyle = col; ctx.fill(); };
  const circle = (r, col) => { ctx.beginPath(); ctx.arc(cx, cy, r, 0, Math.PI * 2); fill(col); };
  // An arrow pointing up, rotated by `deg` clockwise (0 up, 90 right, 180 down), Excel's block arrow shape.
  const arrow = (deg, col) => {
    ctx.save();
    ctx.translate(cx, cy);
    ctx.rotate((deg * Math.PI) / 180);
    const h = sz * 0.46, w = sz * 0.44, s = sz * 0.17;
    ctx.beginPath();
    ctx.moveTo(0, -h); ctx.lineTo(w, -h + w); ctx.lineTo(s, -h + w); ctx.lineTo(s, h); ctx.lineTo(-s, h);
    ctx.lineTo(-s, -h + w); ctx.lineTo(-w, -h + w); ctx.closePath();
    fill(col);
    ctx.restore();
  };
  const mark = (kind, col, ringed) => {
    if (ringed) circle(c * 0.95, col);
    ctx.save();
    ctx.strokeStyle = ringed ? "#FFFFFF" : col;
    ctx.fillStyle = ringed ? "#FFFFFF" : col;
    ctx.lineWidth = Math.max(1.5, sz * (ringed ? 0.14 : 0.2));
    ctx.lineCap = "round";
    ctx.lineJoin = "round";
    const k = ringed ? 0.42 : 0.6;
    ctx.beginPath();
    if (kind === "x") {
      ctx.moveTo(cx - c * k * 0.8, cy - c * k * 0.8); ctx.lineTo(cx + c * k * 0.8, cy + c * k * 0.8);
      ctx.moveTo(cx + c * k * 0.8, cy - c * k * 0.8); ctx.lineTo(cx - c * k * 0.8, cy + c * k * 0.8);
      ctx.stroke();
    } else if (kind === "!") {
      ctx.moveTo(cx, cy - c * k); ctx.lineTo(cx, cy + c * k * 0.25); ctx.stroke();
      ctx.beginPath(); ctx.arc(cx, cy + c * k * 0.8, ctx.lineWidth * 0.6, 0, Math.PI * 2); ctx.fill();
    } else {
      ctx.moveTo(cx - c * k, cy); ctx.lineTo(cx - c * k * 0.2, cy + c * k * 0.75); ctx.lineTo(cx + c * k, cy - c * k * 0.7); ctx.stroke();
    }
    ctx.restore();
  };
  const flag = (col) => {
    ctx.fillStyle = BLK;
    ctx.fillRect(x + sz * 0.18, y + sz * 0.08, Math.max(1, sz * 0.09), sz * 0.86);
    ctx.beginPath();
    ctx.moveTo(x + sz * 0.27, y + sz * 0.08); ctx.lineTo(x + sz * 0.9, y + sz * 0.3); ctx.lineTo(x + sz * 0.27, y + sz * 0.55); ctx.closePath();
    fill(col);
  };
  const bars = (on) => {
    // four bars rising left to right; `on` of them in the rating colour
    const bw = sz * 0.17, gap = sz * 0.07;
    for (let b = 0; b < 4; b++) {
      const bh = sz * (0.25 + 0.25 * b) * 0.95;
      ctx.fillStyle = b < on ? BLU : "#C8C8C8";
      ctx.fillRect(x + sz * 0.06 + b * (bw + gap), y + sz * 0.97 - bh, bw, bh);
    }
  };
  const quarters = (q) => {
    ctx.save();
    ctx.beginPath(); ctx.arc(cx, cy, c * 0.85, 0, Math.PI * 2);
    ctx.fillStyle = "#FFFFFF"; ctx.fill();
    ctx.lineWidth = Math.max(1, sz * 0.08); ctx.strokeStyle = BLK; ctx.stroke();
    if (q > 0) {
      ctx.beginPath(); ctx.moveTo(cx, cy);
      ctx.arc(cx, cy, c * 0.85, -Math.PI / 2, -Math.PI / 2 + (Math.PI * 2 * q) / 4);
      ctx.closePath(); ctx.fillStyle = BLK; ctx.fill();
    }
    ctx.restore();
  };
  const star = (part) => {
    const pts = [];
    for (let k = 0; k < 10; k++) {
      const r = k % 2 ? c * 0.42 : c * 0.98, a = -Math.PI / 2 + (k * Math.PI) / 5;
      pts.push([cx + r * Math.cos(a), cy + r * Math.sin(a)]);
    }
    const path = () => { ctx.beginPath(); pts.forEach(([px, py], k) => (k ? ctx.lineTo(px, py) : ctx.moveTo(px, py))); ctx.closePath(); };
    ctx.save();
    path(); ctx.fillStyle = "#FFFFFF"; ctx.fill();
    if (part > 0) {
      ctx.save(); path(); ctx.clip();
      ctx.fillStyle = YEL; ctx.fillRect(x, y, part === 1 ? c : sz, sz);
      ctx.restore();
    }
    path(); ctx.lineWidth = Math.max(1, sz * 0.06); ctx.strokeStyle = "#C99A00"; ctx.stroke();
    ctx.restore();
  };
  const boxes = (on) => {
    const b = sz * 0.42, g = sz * 0.08;
    for (let k = 0; k < 4; k++) {
      ctx.fillStyle = k < on ? BLU : "#C8C8C8";
      ctx.fillRect(x + sz * 0.04 + (k % 2) * (b + g), y + sz * 0.04 + (k < 2 ? 1 : 0) * (b + g), b, b);
    }
  };
  ctx.save();
  let ok = true;
  switch (name) {
    case "3Arrows": arrow([180, 90, 0][i], [RED, YEL, GRN][i]); break;
    case "3ArrowsGray": arrow([180, 90, 0][i], GRY); break;
    case "4Arrows": arrow([180, 135, 45, 0][i], [RED, YEL, YEL, GRN][i]); break;
    case "4ArrowsGray": arrow([180, 135, 45, 0][i], GRY); break;
    case "5Arrows": arrow([180, 135, 90, 45, 0][i], [RED, YEL, YEL, YEL, GRN][i]); break;
    case "5ArrowsGray": arrow([180, 135, 90, 45, 0][i], GRY); break;
    case "3Flags": flag([RED, YEL, GRN][i]); break;
    case "3TrafficLights1": circle(c * 0.9, [RED, YEL, GRN][i]); break;
    case "3TrafficLights2": {
      // the lamp in its black housing
      ctx.fillStyle = BLK;
      ctx.beginPath();
      if (ctx.roundRect) ctx.roundRect(x + sz * 0.02, y + sz * 0.02, sz * 0.96, sz * 0.96, sz * 0.22);
      else ctx.rect(x + sz * 0.02, y + sz * 0.02, sz * 0.96, sz * 0.96);
      ctx.fill();
      circle(c * 0.7, [RED, YEL, GRN][i]);
      break;
    }
    case "4TrafficLights": circle(c * 0.9, [BLK, RED, YEL, GRN][i]); break;
    case "4RedToBlack": circle(c * 0.9, [BLK, GRY, PINK, RED][i]); break;
    case "3Signs":
      ctx.beginPath();
      if (i === 0) { ctx.moveTo(cx, y); ctx.lineTo(x + sz, cy); ctx.lineTo(cx, y + sz); ctx.lineTo(x, cy); }
      else if (i === 1) { ctx.moveTo(cx, y + sz * 0.05); ctx.lineTo(x + sz, y + sz * 0.92); ctx.lineTo(x, y + sz * 0.92); }
      else ctx.arc(cx, cy, c * 0.9, 0, Math.PI * 2);
      ctx.closePath(); fill([RED, YEL, GRN][i]);
      break;
    case "3Symbols": mark(["x", "!", "v"][i], [RED, YEL, GRN][i], true); break;
    case "3Symbols2": mark(["x", "!", "v"][i], [RED, YEL, GRN][i], false); break;
    case "4Rating": bars(i + 1); break;
    case "5Rating": bars(i); break;
    case "5Quarters": quarters(i); break;
    case "3Stars": star(i); break;
    case "5Boxes": boxes(i); break;
    case "3Triangles":
      ctx.beginPath();
      if (i === 0) { ctx.moveTo(x + sz * 0.1, y + sz * 0.25); ctx.lineTo(x + sz * 0.9, y + sz * 0.25); ctx.lineTo(cx, y + sz * 0.85); ctx.closePath(); fill(RED); }
      else if (i === 2) { ctx.moveTo(cx, y + sz * 0.15); ctx.lineTo(x + sz * 0.9, y + sz * 0.75); ctx.lineTo(x + sz * 0.1, y + sz * 0.75); ctx.closePath(); fill(GRN); }
      else { ctx.fillStyle = YEL; ctx.fillRect(x + sz * 0.15, cy - sz * 0.1, sz * 0.7, sz * 0.2); }
      break;
    default: ok = false;
  }
  ctx.restore();
  return ok;
}
