// Office Script: FichasPDF
// Builds one page (Letter, landscape) per set in the first worksheet of a copy of Plantilla.xlsx.
// Each QR is drawn with cells (value 1 + one conditional format = black), so it survives the PDF conversion.
// Input datosJson: {"n":"name","s":[{"set","field","crop","hex","season","gh","rank","vcr","ins","act":[{"l","d","w","s"}],"ex":[{"k","v"}]}]}

function main(workbook: ExcelScript.Workbook, datosJson: string): string {
  type Act = { l: string; d: string; w: string; s: string };
  type Ex = { k: string; v: string };
  type Ficha = { set: string; field: string; crop: string; hex: string; season: string; gh: string; rank: string; vcr: string; ins: string; act: Act[]; ex: Ex[] };
  const data = JSON.parse(datosJson) as { n: string; s: Ficha[] };
  const ws = workbook.getWorksheets()[0];
  ws.setName("Sheets");
  ws.getRange().clear();
  ws.setShowGridlines(false);

  // ---------- grid ----------
  const QN = 29;                 // QR columns/rows (21 + quiet zone; version 2 still fits)
  const M = 5.5;                 // module size (points)
  const C_BAND = 0, C_Q0 = 1, C_GAP = C_Q0 + QN, C_R = C_GAP + 1;   // A | B..AD | AE | AF..AI
  const RW = [170, 140, 90, 160];
  const colW = (c: number, w: number) => ws.getRangeByIndexes(0, c, 1, 1).getFormat().setColumnWidth(w);
  colW(C_BAND, 10);
  ws.getRangeByIndexes(0, C_Q0, 1, QN).getFormat().setColumnWidth(M);
  colW(C_GAP, 16);
  RW.forEach((w, i) => colW(C_R + i, w));

  const HEAD = [24, 50, 8, 8];   // SET label, SET number, rule, gap
  const BODY = 74;               // module rows under the header
  const BLOCK = HEAD.length + BODY + 4;

  const rng = (r: number, c: number, rc: number, cc: number) => ws.getRangeByIndexes(r, c, rc, cc);
  const put = (r: number, c: number, rc: number, cc: number, v: string, size: number, bold: boolean,
    color: string = "#111111", hal: ExcelScript.HorizontalAlignment = ExcelScript.HorizontalAlignment.left,
    val: ExcelScript.VerticalAlignment = ExcelScript.VerticalAlignment.center, wrap: boolean = false) => {
    const g = rng(r, c, rc, cc);
    if (rc > 1 || cc > 1) g.merge(false);
    g.setNumberFormat("@");
    g.setValue(v);
    const f = g.getFormat();
    f.setHorizontalAlignment(hal); f.setVerticalAlignment(val); f.setWrapText(wrap);
    f.getFont().setName("Segoe UI"); f.getFont().setSize(size); f.getFont().setBold(bold); f.getFont().setColor(color);
    return g;
  };
  const edge = (g: ExcelScript.Range, side: ExcelScript.BorderIndex, w: ExcelScript.BorderWeight, color: string = "#111111") => {
    const b = g.getFormat().getRangeBorder(side);
    b.setStyle(ExcelScript.BorderLineStyle.continuous); b.setWeight(w); b.setColor(color);
  };
  const boxed = (g: ExcelScript.Range, w: ExcelScript.BorderWeight) => {
    [ExcelScript.BorderIndex.edgeTop, ExcelScript.BorderIndex.edgeBottom, ExcelScript.BorderIndex.edgeLeft, ExcelScript.BorderIndex.edgeRight]
      .forEach(s => edge(g, s, w));
  };
  const drawQR = (r: number, text: string) => {
    const m = qr(text);
    const off = Math.floor((QN - m.length) / 2);
    const vals: (string | number)[][] = [];
    for (let y = 0; y < QN; y++) {
      const row: (string | number)[] = [];
      for (let x = 0; x < QN; x++) {
        const my = y - off, mx = x - off;
        row.push(my >= 0 && mx >= 0 && my < m.length && mx < m.length && m[my][mx] ? 1 : "");
      }
      vals.push(row);
    }
    const g = rng(r, C_Q0, QN, QN);
    g.setValues(vals);
    boxed(g, ExcelScript.BorderWeight.medium);
  };

  const sets = data.s;
  for (let i = 0; i < sets.length; i++) {
    const s = sets[i];
    const r0 = i * BLOCK;
    const hex = /^#[0-9a-fA-F]{6}$/.test(s.hex || "") ? s.hex : "#6b7a6f";
    // row heights
    HEAD.forEach((h, k) => rng(r0 + k, 0, 1, 1).getFormat().setRowHeight(h));
    rng(r0 + HEAD.length, 0, BODY + 4, 1).getFormat().setRowHeight(M);
    if (i > 0) ws.addHorizontalPageBreak(rng(r0, 0, 1, 1));
    // crop band
    rng(r0, C_BAND, HEAD.length + BODY, 1).getFormat().getFill().setColor(hex);

    // ----- header -----
    put(r0, C_Q0, 1, QN, "SET", 12, true, "#555555", ExcelScript.HorizontalAlignment.left, ExcelScript.VerticalAlignment.bottom);
    put(r0 + 1, C_Q0, 1, QN, s.set, 36, true);
    const tags = [s.crop, s.season, "Greenhouse " + (s.gh || "—"), "Rank " + (s.rank || "—")].join("     ·     ");
    put(r0, C_R, 2, 4, tags, 16, true, "#111111", ExcelScript.HorizontalAlignment.right, ExcelScript.VerticalAlignment.bottom);
    edge(rng(r0 + 2, C_Q0, 1, QN + 1 + 4), ExcelScript.BorderIndex.edgeBottom, ExcelScript.BorderWeight.thick);

    const b0 = r0 + HEAD.length;          // first module row
    // ----- left: SET QR, FIELD + QR, CROP / SEASON / VCR -----
    drawQR(b0, s.set);
    put(b0 + 29, C_Q0, 4, QN, "FIELD   " + (s.field || "—"), 13, true, "#111111", ExcelScript.HorizontalAlignment.center);
    drawQR(b0 + 33, s.field || "-");
    const kv: [string, string][] = [["CROP", s.crop], ["SEASON", s.season], ["VCR", s.vcr || "—"]];
    kv.forEach((p, k) => {
      const g = put(b0 + 63 + k * 4, C_Q0, 4, QN, p[0] + "   " + p[1], 11, true);
      edge(g, ExcelScript.BorderIndex.edgeBottom, ExcelScript.BorderWeight.thin, "#bbbbbb");
    });

    // ----- right: key dates -----
    const hd = ["ACTIVITY", "DATE", "WEEK", "STATUS"];
    hd.forEach((t, k) => {
      const g = put(b0, C_R + k, 4, 1, t, 10, true, "#ffffff", k === 0 ? ExcelScript.HorizontalAlignment.left : ExcelScript.HorizontalAlignment.center);
      g.getFormat().getFill().setColor("#111111");
    });
    const acts = (s.act || []).slice(0, 7);
    acts.forEach((a, k) => {
      const r = b0 + 4 + k * 5;
      put(r, C_R, 5, 1, a.l, 13, true);
      put(r, C_R + 1, 5, 1, a.d || "—", 16, true, "#111111", ExcelScript.HorizontalAlignment.center);
      put(r, C_R + 2, 5, 1, a.w ? "WK " + a.w : "", 11, false, "#555555", ExcelScript.HorizontalAlignment.center);
      const st = (a.s || "").toUpperCase();
      const stc = st === "REAL" ? "#0a7a0a" : st === "LATE" ? "#b52b2b" : "#4a5568";
      put(r, C_R + 3, 5, 1, st, 10, true, stc, ExcelScript.HorizontalAlignment.center);
      edge(rng(r, C_R, 5, 4), ExcelScript.BorderIndex.edgeBottom, ExcelScript.BorderWeight.thin, "#cccccc");
    });
    boxed(rng(b0, C_R, 4 + acts.length * 5, 4), ExcelScript.BorderWeight.medium);

    // ----- instructions / observations -----
    const t0 = b0 + 41;
    put(t0, C_R, 3, 2, "INSTRUCTIONS", 9, true, "#444444");
    put(t0 + 3, C_R, 18, 2, s.ins || "", 13, true, "#111111", ExcelScript.HorizontalAlignment.left, ExcelScript.VerticalAlignment.top, true);
    boxed(rng(t0, C_R, 21, 2), ExcelScript.BorderWeight.medium);
    put(t0, C_R + 2, 3, 2, "OBSERVATIONS", 9, true, "#444444");
    for (let k = 0; k < 4; k++) {
      const g = rng(t0 + 3 + k * 4, C_R + 2, 4, 2);
      g.merge(false);
      if (k < 3) edge(g, ExcelScript.BorderIndex.edgeBottom, ExcelScript.BorderWeight.thin, "#bbbbbb");
    }
    rng(t0 + 19, C_R + 2, 2, 2).merge(false);
    boxed(rng(t0, C_R + 2, 21, 2), ExcelScript.BorderWeight.medium);

    // ----- optional fields (up to 4) -----
    (s.ex || []).slice(0, 4).forEach((e, k) => {
      const r = b0 + 64;
      put(r, C_R + k, 3, 1, (e.k || "").toUpperCase(), 8, true, "#666666");
      put(r + 3, C_R + k, 6, 1, e.v || "—", 13, true);
      boxed(rng(r, C_R + k, 9, 1), ExcelScript.BorderWeight.thin);
    });
  }

  // QR modules: value 1 -> black
  const last = Math.max(1, sets.length * BLOCK);
  const qrArea = rng(0, C_Q0, last, QN);
  const cf = qrArea.addConditionalFormat(ExcelScript.ConditionalFormatType.cellValue).getCellValue();
  cf.getFormat().getFill().setColor("#000000");
  cf.getFormat().getFont().setColor("#000000");
  cf.setRule({ formula1: "=1", operator: ExcelScript.ConditionalCellValueOperator.equalTo });

  // page setup: Letter landscape, one block per page
  const pl = ws.getPageLayout();
  pl.setOrientation(ExcelScript.PageOrientation.landscape);
  pl.setPaperSize(ExcelScript.PaperType.letter);
  pl.setLeftMargin(20); pl.setRightMargin(20); pl.setTopMargin(22); pl.setBottomMargin(18);
  pl.setHeaderMargin(0); pl.setFooterMargin(0);
  pl.setCenterHorizontally(true);
  pl.setZoom({ scale: 100 });
  pl.setPrintArea(rng(0, 0, last, C_R + 4));
  return String(sets.length);
}

// ---------------- QR Code (byte mode, error correction M, versions 1-10) ----------------
function qr(text: string): boolean[][] {
  const bytes: number[] = [];
  const enc = unescape(encodeURIComponent(text));
  for (let i = 0; i < enc.length; i++) bytes.push(enc.charCodeAt(i));
  const ECC = [0, 10, 16, 26, 18, 24, 16, 18, 22, 22, 26];
  const BLK = [0, 1, 1, 1, 2, 2, 4, 4, 4, 5, 5];
  const rawModules = (v: number): number => {
    let r = (16 * v + 128) * v + 64;
    if (v >= 2) { const na = Math.floor(v / 7) + 2; r -= (25 * na - 10) * na - 55; if (v >= 7) r -= 36; }
    return r;
  };
  const dataCw = (v: number): number => Math.floor(rawModules(v) / 8) - ECC[v] * BLK[v];
  let ver = 1;
  for (; ver <= 10; ver++) {
    const cc = ver < 10 ? 8 : 16;
    if (4 + cc + bytes.length * 8 <= dataCw(ver) * 8) break;
  }
  if (ver > 10) ver = 10;
  // bit stream
  const bits: number[] = [];
  const app = (val: number, len: number) => { for (let i = len - 1; i >= 0; i--) bits.push((val >>> i) & 1); };
  app(4, 4); app(bytes.length, ver < 10 ? 8 : 16); bytes.forEach(b => app(b, 8));
  const cap = dataCw(ver) * 8;
  app(0, Math.min(4, cap - bits.length));
  app(0, (8 - bits.length % 8) % 8);
  for (let p = 0xEC; bits.length < cap; p ^= 0xEC ^ 0x11) app(p, 8);
  const data: number[] = [];
  for (let i = 0; i < bits.length; i += 8) { let b = 0; for (let j = 0; j < 8; j++) b = (b << 1) | bits[i + j]; data.push(b); }
  // Reed-Solomon
  const mul = (x: number, y: number): number => { let z = 0; for (let i = 7; i >= 0; i--) { z = (z << 1) ^ ((z >>> 7) * 0x11D); z ^= ((y >>> i) & 1) * x; } return z & 0xFF; };
  const degree = ECC[ver];
  const gen: number[] = []; for (let i = 0; i < degree - 1; i++) gen.push(0); gen.push(1);
  let root = 1;
  for (let i = 0; i < degree; i++) {
    for (let j = 0; j < gen.length; j++) { gen[j] = mul(gen[j], root); if (j + 1 < gen.length) gen[j] ^= gen[j + 1]; }
    root = mul(root, 0x02);
  }
  const rsRem = (d: number[]): number[] => {
    const res: number[] = gen.map(() => 0);
    d.forEach(b => { const f = b ^ (res.shift() as number); res.push(0); gen.forEach((c, i) => res[i] ^= mul(c, f)); });
    return res;
  };
  const nb = BLK[ver], raw = Math.floor(rawModules(ver) / 8), nShort = nb - raw % nb, shortLen = Math.floor(raw / nb);
  const blocks: number[][] = [];
  for (let i = 0, k = 0; i < nb; i++) {
    const dat = data.slice(k, k + shortLen - degree + (i < nShort ? 0 : 1)); k += dat.length;
    const ecc = rsRem(dat);
    if (i < nShort) dat.push(0);
    blocks.push(dat.concat(ecc));
  }
  const all: number[] = [];
  for (let i = 0; i < blocks[0].length; i++) blocks.forEach((b, j) => { if (i !== shortLen - degree || j >= nShort) all.push(b[i]); });
  // matrix
  const size = ver * 4 + 17;
  const mod: boolean[][] = [], fn: boolean[][] = [];
  for (let y = 0; y < size; y++) { mod.push(new Array(size).fill(false)); fn.push(new Array(size).fill(false)); }
  const set = (x: number, y: number, d: boolean) => { mod[y][x] = d; fn[y][x] = true; };
  for (let i = 0; i < size; i++) { set(6, i, i % 2 === 0); set(i, 6, i % 2 === 0); }
  const finder = (cx: number, cy: number) => {
    for (let dy = -4; dy <= 4; dy++) for (let dx = -4; dx <= 4; dx++) {
      const d = Math.max(Math.abs(dx), Math.abs(dy)), x = cx + dx, y = cy + dy;
      if (x >= 0 && x < size && y >= 0 && y < size) set(x, y, d !== 2 && d !== 4);
    }
  };
  finder(3, 3); finder(size - 4, 3); finder(3, size - 4);
  const align: number[] = [];
  if (ver > 1) {
    const n = Math.floor(ver / 7) + 2, step = Math.ceil((ver * 4 + 4) / (n * 2 - 2)) * 2;
    align.push(6); for (let p = size - 7; align.length < n; p -= step) align.splice(1, 0, p);
  }
  align.forEach((ax, i) => align.forEach((ay, j) => {
    if ((i === 0 && j === 0) || (i === 0 && j === align.length - 1) || (i === align.length - 1 && j === 0)) return;
    for (let dy = -2; dy <= 2; dy++) for (let dx = -2; dx <= 2; dx++) set(ax + dx, ay + dy, Math.max(Math.abs(dx), Math.abs(dy)) !== 1);
  }));
  const drawFormat = (mask: number) => {
    const d = (0 << 3) | mask;            // ECL M = 00
    let r = d; for (let i = 0; i < 10; i++) r = (r << 1) ^ ((r >>> 9) * 0x537);
    const b = ((d << 10) | r) ^ 0x5412;
    const bit = (i: number) => ((b >>> i) & 1) !== 0;
    for (let i = 0; i <= 5; i++) set(8, i, bit(i));
    set(8, 7, bit(6)); set(8, 8, bit(7)); set(7, 8, bit(8));
    for (let i = 9; i < 15; i++) set(14 - i, 8, bit(i));
    for (let i = 0; i < 8; i++) set(size - 1 - i, 8, bit(i));
    for (let i = 8; i < 15; i++) set(8, size - 15 + i, bit(i));
    set(8, size - 8, true);
  };
  drawFormat(0);
  if (ver >= 7) {
    let r = ver; for (let i = 0; i < 12; i++) r = (r << 1) ^ ((r >>> 11) * 0x1F25);
    const b = (ver << 12) | r;
    for (let i = 0; i < 18; i++) { const bt = ((b >>> i) & 1) !== 0, a = size - 11 + i % 3, c = Math.floor(i / 3); set(a, c, bt); set(c, a, bt); }
  }
  // data placement
  let k = 0;
  for (let right = size - 1; right >= 1; right -= 2) {
    if (right === 6) right = 5;
    for (let vert = 0; vert < size; vert++) for (let j = 0; j < 2; j++) {
      const x = right - j, up = ((right + 1) & 2) === 0, y = up ? size - 1 - vert : vert;
      if (!fn[y][x] && k < all.length * 8) { mod[y][x] = ((all[k >>> 3] >>> (7 - (k & 7))) & 1) !== 0; k++; }
    }
  }
  const applyMask = (m: number) => {
    for (let y = 0; y < size; y++) for (let x = 0; x < size; x++) {
      let inv = false;
      switch (m) {
        case 0: inv = (x + y) % 2 === 0; break; case 1: inv = y % 2 === 0; break; case 2: inv = x % 3 === 0; break;
        case 3: inv = (x + y) % 3 === 0; break; case 4: inv = (Math.floor(x / 3) + Math.floor(y / 2)) % 2 === 0; break;
        case 5: inv = x * y % 2 + x * y % 3 === 0; break; case 6: inv = (x * y % 2 + x * y % 3) % 2 === 0; break;
        default: inv = ((x + y) % 2 + x * y % 3) % 2 === 0;
      }
      if (!fn[y][x] && inv) mod[y][x] = !mod[y][x];
    }
  };
  const penalty = (): number => {
    let p = 0;
    const line = (get: (i: number) => boolean) => {
      let run = 1;
      for (let i = 1; i < size; i++) { if (get(i) === get(i - 1)) { run++; if (run === 5) p += 3; else if (run > 5) p++; } else run = 1; }
      for (let i = 0; i + 10 < size + 0; i++) {
        const pat = [true, false, true, true, true, false, true];
        let ok = true; for (let t = 0; t < 7; t++) if (get(i + t + (i + 10 < size ? 0 : 0)) !== pat[t]) { ok = false; break; }
        if (ok) {
          let a = true, b = true;
          for (let t = 7; t < 11 && i + t < size; t++) if (get(i + t)) a = false;
          for (let t = 1; t <= 4; t++) if (i - t >= 0 && get(i - t)) b = false;
          if ((a && i + 10 < size) || (b && i - 4 >= 0)) p += 40;
        }
      }
    };
    for (let y = 0; y < size; y++) line(i => mod[y][i]);
    for (let x = 0; x < size; x++) line(i => mod[i][x]);
    for (let y = 0; y < size - 1; y++) for (let x = 0; x < size - 1; x++) {
      const c = mod[y][x]; if (c === mod[y][x + 1] && c === mod[y + 1][x] && c === mod[y + 1][x + 1]) p += 3;
    }
    let dark = 0; mod.forEach(r => r.forEach(c => { if (c) dark++; }));
    p += Math.floor(Math.abs(dark * 20 - size * size * 10) / (size * size)) * 10;
    return p;
  };
  let best = 0, bestP = Infinity;
  for (let m = 0; m < 8; m++) { applyMask(m); drawFormat(m); const p = penalty(); if (p < bestP) { bestP = p; best = m; } applyMask(m); }
  applyMask(best); drawFormat(best);
  return mod;
}
