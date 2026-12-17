/* 사진대지 검토 — 엑셀·PDF 대조 로직 (브라우저와 Node 공용) */
(function (root) {
  "use strict";
  const REPLACED = ["교체", "부분교체"];
  const STATUS_NAMES = ["교체", "부분교체", "기교체", "부재", "거부"];
  const NEAR_DUP_BITS = 12;

  const norm = (s) => String(s == null ? "" : s).replace(/\s+/g, "");
  const isNum = (v) => typeof v === "number" || (typeof v === "string" && /^\d+$/.test(v.trim()));
  const num = (v) => (typeof v === "number" ? v : parseInt(v, 10));

  const CATS = [["샹들리에", "거실등"], ["거실", "거실등"], ["안방", "안방등"], ["침실", "침실등"], ["주방", "주방등"],
    ["식탁", "식탁등"], ["복도", "복도등"], ["욕실", "욕실등"], ["현관", "현관등"], ["드레스", "발코니"],
    ["발코니", "발코니"], ["비상", "비상등"], ["스위치", "스위치"]];
  function category(name) {
    const n = norm(name);
    for (const [k, c] of CATS) if (n.includes(k)) return c;
    return n.replace(/\d+$/, "");
  }
  function watt(t) {
    if (t == null) return null;
    const s = String(t);
    const m = s.match(/(\d+)\s*[Ww]/) || s.match(/(\d+)/);
    return m ? +m[1] : null;
  }
  const variant = (t) => (t && String(t).includes("벽부") ? "벽부" : "");
  const keyOf = (cat, w, v) => `${cat}|${w == null ? "?" : w}|${v}`;
  function fmtKey(k) {
    const [cat, w, v] = k.split("|");
    return cat === "스위치" ? `${cat} ${w}구` : `${cat} ${w}W${v ? "(" + v + ")" : ""}`;
  }

  /* ───────────── 엑셀 ───────────── */
  function parseSheet(XLSX, name, ws) {
    if (!ws || !ws["!ref"]) return null;
    const rng = XLSX.utils.decode_range(ws["!ref"]);
    const maxR = rng.e.r + 1, maxC = rng.e.c + 1;
    const cell = (r, c) => {
      const x = ws[XLSX.utils.encode_cell({ r: r - 1, c: c - 1 })];
      return x ? (x.v === undefined ? null : x.v) : null;
    };
    const tots = [];
    for (let c = 1; c <= maxC; c++) if (norm(cell(3, c)) === "계") tots.push(c);
    if (!tots.length) return null;
    // 첫 '계' 뒤에 품목 묶음(예: 스위치)과 또 하나의 '계'가 바로 이어지면 함께 센다
    const totList = [tots[0]];
    for (let i = 1; i < tots.length; i++) {
      const gap = [];
      for (let c = totList[totList.length - 1] + 1; c < tots[i]; c++) gap.push(c);
      const isItems = gap.length && gap.length <= 10 && gap.every((c) => !STATUS_NAMES.includes(norm(cell(4, c))) && norm(cell(3, c)) !== "비고");
      if (isItems) totList.push(tots[i]); else break;
    }
    const tot = totList[totList.length - 1];
    let first = null;
    for (let r = 4; r < 30; r++) if (isNum(cell(r, 2)) && isNum(cell(r, 3))) { first = r; break; }
    if (!first) return null;
    const cols = {};
    let nm = null;
    for (let c = 5; c < tot; c++) {
      if (totList.includes(c)) { nm = null; continue; }
      nm = cell(3, c) || nm;
      const subs = [];
      for (let r = 4; r < first; r++) {
        if (isNum(cell(r, 2))) break;                         // 동 번호가 있는 행부터는 데이터
        const v = cell(r, c);
        if (v != null && String(v).trim() !== "") subs.push(v);
      }
      let w = null;
      for (let i = subs.length - 1; i >= 0; i--) {
        const m = String(subs[i]).match(/(\d+)\s*[Ww]/);
        if (m) { w = +m[1]; break; }
      }
      if (w == null && subs.length) w = watt(subs[subs.length - 1]);
      const label = subs.map((s) => String(s).replace(/\n/g, " ")).join(" ");
      cols[c] = { cat: category(nm), w, v: variant(label) };
    }
    const hasWall = Object.values(cols).some((x) => x.v);
    const statusCols = {}, noteCols = [];
    for (let c = tot + 1; c <= Math.min(maxC, tot + 20); c++) {
      for (let r = 3; r < first; r++) {
        const v = norm(cell(r, c));
        if (STATUS_NAMES.includes(v) && !(c in statusCols)) statusCols[c] = v;
        else if (v === "비고" && !noteCols.includes(c)) noteCols.push(c);
      }
    }
    const units = new Map();
    for (let r = first; r <= maxR; r++) {
      const d = cell(r, 2), h = cell(r, 3);
      if (!(isNum(d) && isNum(h))) continue;
      const cnt = {};
      for (const c in cols) {
        const v = cell(r, +c);
        if (typeof v === "number" && v) {
          const k = keyOf(cols[c].cat, cols[c].w, hasWall ? cols[c].v : "");
          cnt[k] = (cnt[k] || 0) + v;
        }
      }
      let total = 0, anyTot = false;
      for (const c of totList) { const v = cell(r, c); if (typeof v === "number") { total += v; anyTot = true; } }
      const st = Object.keys(statusCols).filter((c) => { const v = cell(r, +c); return v != null && v !== "" && v !== 0; })
        .map((c) => statusCols[c]);
      units.set(`${num(d)}-${num(h)}`, {
        type: cell(r, 4), cnt, total: anyTot ? total : cell(r, totList[0]), status: st[0] || "",
        note: noteCols.map((c) => cell(r, c)).filter((x) => x != null && x !== "").join(" "),
      });
    }
    return { name, danji: String(cell(2, 3) || ""), isCopy: /\(\d+\)\s*$/.test(name), hasWall, units };
  }
  function parseWorkbook(XLSX, data) {
    const wb = XLSX.read(data, { type: "array", cellFormula: false, cellHTML: false, cellStyles: false });
    const sheets = {}, hidden = new Set();
    const meta = (wb.Workbook && wb.Workbook.Sheets) || [];
    wb.SheetNames.forEach((n, i) => { if (meta[i] && meta[i].Hidden) hidden.add(n); });
    for (const n of wb.SheetNames) {
      if (hidden.has(n)) continue;   // 숨긴 시트(예전 사본·부재세대 리스트 등)는 대조에 쓰지 않음
      try { const s = parseSheet(XLSX, n, wb.Sheets[n]); if (s && s.units.size) sheets[n] = s; } catch (e) { /* 집계표 등 */ }
    }
    return sheets;
  }

  function resolveSite(sheets, fname, pageText, unitKey) {
    const f = norm(fname.replace(/\.pdf$/i, "")), t = norm(pageText);
    const cand = [];
    for (const sh of Object.values(sheets)) {
      let score = 0;
      const dj = norm(sh.danji), sn = norm(sh.name);
      if (dj && (t.includes(dj) || f.includes(dj))) score = Math.max(score, dj.length);
      if (sn && f.includes(sn)) score = Math.max(score, 1000 + sn.length);   // 파일명에 시트 이름이 있으면 가장 확실
      else if (sn && t.includes(sn)) score = Math.max(score, sn.length);
      if (score) cand.push([score, sh]);
    }
    const pool = cand.sort((a, b) => b[0] - a[0]).map((x) => x[1]);
    let have = pool.filter((sh) => sh.units.has(unitKey));
    if (!have.length && !pool.length) have = Object.values(sheets).filter((sh) => sh.units.has(unitKey));
    if (!have.length) return pool.length === 1 ? pool[0].name : null;
    const orig = have.filter((sh) => !sh.isCopy);
    return (orig.length ? orig : have)[0].name;
  }

  /* ───────────── PDF 쪽 분석 ───────────── */
  async function pageRows(page, vp) {
    const tc = await page.getTextContent();
    const it = [];
    for (const i of tc.items) {
      if (!i.str || !i.str.trim()) continue;
      const [x, y] = vp.convertToViewportPoint(i.transform[4], i.transform[5]);
      const h = Math.hypot(i.transform[2], i.transform[3]) || i.height || 8;
      it.push({ s: i.str, x0: x, x1: x + (i.width || 0), y: y - h * 0.35 });
    }
    it.sort((a, b) => a.y - b.y || a.x0 - b.x0);
    const rows = [];
    for (const w of it) {
      const last = rows[rows.length - 1];
      if (last && Math.abs(last.y - w.y) <= 5) last.items.push(w);
      else rows.push({ y: w.y, items: [w] });
    }
    for (const r of rows) {
      r.items.sort((a, b) => a.x0 - b.x0);
      let s = "", px = null;
      for (const w of r.items) { if (px != null && w.x0 - px > 1.5) s += " "; s += w.s; px = w.x1; }
      r.tokens = s.split(/\s+/).filter(Boolean);
      r.text = r.tokens.join(" ");
    }
    return rows;
  }

  function dhashFromImage(img, ImageKind) {
    const W = img.width, H = img.height, d = img.data;
    if (!d || !W || !H) return null;
    let bpp;
    if (img.kind === ImageKind.RGBA_32BPP) bpp = 4;
    else if (img.kind === ImageKind.RGB_24BPP) bpp = 3;
    else return null;
    const g = new Float32Array(17 * 16);
    const sx = W / 17, sy = H / 16;
    for (let cy = 0; cy < 16; cy++) for (let cx = 0; cx < 17; cx++) {
      let sum = 0, n = 0;
      for (let a = 0; a < 4; a++) for (let b = 0; b < 4; b++) {
        const x = Math.min(W - 1, Math.floor((cx + (b + 0.5) / 4) * sx));
        const y = Math.min(H - 1, Math.floor((cy + (a + 0.5) / 4) * sy));
        const o = (y * W + x) * bpp;
        sum += 0.299 * d[o] + 0.587 * d[o + 1] + 0.114 * d[o + 2]; n++;
      }
      g[cy * 17 + cx] = sum / n;
    }
    const bits = new Uint32Array(8);
    let k = 0;
    for (let y = 0; y < 16; y++) for (let x = 0; x < 16; x++, k++)
      if (g[y * 17 + x + 1] > g[y * 17 + x]) bits[k >> 5] |= 1 << (k & 31);
    return bits;
  }
  function popcnt(v) { v = v - ((v >>> 1) & 0x55555555); v = (v & 0x33333333) + ((v >>> 2) & 0x33333333); return (((v + (v >>> 4)) & 0xF0F0F0F) * 0x1010101) >>> 24; }
  function hdist(a, b) { let s = 0; for (let i = 0; i < 8; i++) s += popcnt(a[i] ^ b[i]); return s; }

  async function imagePlacements(pdfjsLib, page, vp) {
    const ops = await page.getOperatorList();
    const O = pdfjsLib.OPS, U = pdfjsLib.Util;
    let ctm = [1, 0, 0, 1, 0, 0];
    const stack = [], out = [];
    for (let i = 0; i < ops.fnArray.length; i++) {
      const fn = ops.fnArray[i], a = ops.argsArray[i];
      if (fn === O.save) stack.push(ctm.slice());
      else if (fn === O.restore) ctm = stack.pop() || ctm;
      else if (fn === O.transform) ctm = U.transform(ctm, a);
      else if (fn === O.paintFormXObjectBegin) { stack.push(ctm.slice()); if (a && a[0]) ctm = U.transform(ctm, a[0]); }
      else if (fn === O.paintFormXObjectEnd) ctm = stack.pop() || ctm;
      else if (fn === O.paintImageXObject || fn === O.paintImageXObjectRepeat || fn === O.paintInlineImageXObject) {
        const pts = [[0, 0], [1, 0], [0, 1], [1, 1]].map(([x, y]) =>
          vp.convertToViewportPoint(ctm[0] * x + ctm[2] * y + ctm[4], ctm[1] * x + ctm[3] * y + ctm[5]));
        const xs = pts.map((p) => p[0]), ys = pts.map((p) => p[1]);
        const bbox = [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
        if (bbox[2] - bbox[0] < 20 || bbox[3] - bbox[1] < 20) continue;
        out.push({ ref: fn === O.paintInlineImageXObject ? a[0] : a[0], inline: fn === O.paintInlineImageXObject, bbox });
      }
    }
    return out;
  }
  function getImgObj(page, im) {
    if (im.inline) return Promise.resolve(im.ref);
    const store = String(im.ref).startsWith("g_") ? page.commonObjs : page.objs;
    return new Promise((res) => {
      let done = false;
      const t = setTimeout(() => { if (!done) { done = true; res(null); } }, 15000);
      const fin = (v) => { if (!done) { done = true; clearTimeout(t); res(v); } };
      try { store.get(im.ref, fin); } catch (e) { fin(null); }
    });
  }

  /**
   * opts.photos: true → 실제 사진 위치·해시로 판정, false → 사진 칸 글자(거실전/거실후)로 판정
   * opts.thumb(imgObj) → 호수판 썸네일 URL (선택)
   */
  async function analyzePage(pdfjsLib, page, opts) {
    const vp = page.getViewport({ scale: 1 });
    const rows = await pageRows(page, vp);
    let unit = null, siteText = "", headerY = null;
    rows.forEach((r, i) => {
      const m = r.text.match(/(\d{2,4})\s*동\s*(\d{2,4})\s*호/);
      if (m && !unit) {
        unit = [+m[1], +m[2]];
        const before = r.text.slice(0, m.index).trim();
        siteText = before || (i ? rows[i - 1].text : "");
      }
      if (headerY == null && norm(r.text).startsWith("번호")) headerY = r.y;
    });
    if (!unit) return null;
    const pageText = rows.filter((r) => headerY == null || r.y <= headerY).map((r) => r.text).join(" ");
    const items = [];
    rows.forEach((r) => {
      const t = r.tokens;
      if (headerY == null || r.y <= headerY || t.length < 2 || !/^\d+$/.test(t[0])) return;
      if (/^\d+$/.test(t[1]) || /^LED/i.test(t[1])) return;
      let name = t[1], rest = t.slice(2);
      if (rest.length && /^\d+$/.test(rest[0])) { name += " " + rest[0]; rest = rest.slice(1); }
      const lb = rest.filter((x) => x.length > 1 && /[전후]\d*$/.test(x));
      items.push({ no: +t[0], name, own: rest.filter((x) => !lb.includes(x)), y: r.y,
        labelBefore: lb.some((x) => /전\d*$/.test(x)), labelAfter: lb.some((x) => /후\d*$/.test(x)),
        photos: [], mode: opts.photos ? "photo" : "label" });
    });
    // 규격: 품목 행과 바로 위·아래 줄(±22pt)에 걸친 글자를 모은다 (예: "LED 10W" / "(벽부)", "LED 50W", "1구")
    const itemYs = new Set(items.map((i) => i.y));
    items.forEach((it, k) => {
      const nxt = k + 1 < items.length ? items[k + 1].y : 1e9, prv = k ? items[k - 1].y : -1e9;
      const lo = Math.max((prv + it.y) / 2, it.y - 22), hi = Math.min((it.y + nxt) / 2, it.y + 22);
      const parts = [];
      for (const r of rows) {
        if (r.y <= headerY || r.y < lo || r.y > hi) continue;
        if (r.y === it.y) { parts.push(...it.own); continue; }
        if (itemYs.has(r.y) || /사진대지|호수판/.test(r.text)) continue;
        parts.push(...r.tokens.filter((x) => !(x.length > 1 && /[전후]\d*$/.test(x))));
      }
      it.spec = parts.join(" ").trim() || null;
      delete it.own;
    });
    const res = { unit, siteText, pageText, items, plate: [], body: [], mode: opts.photos ? "photo" : "label" };
    if (!opts.photos) return res;

    const imgs = await imagePlacements(pdfjsLib, page, vp);
    for (const im of imgs) {
      im.yc = (im.bbox[1] + im.bbox[3]) / 2; im.xc = (im.bbox[0] + im.bbox[2]) / 2;
      if (headerY != null && im.bbox[3] <= headerY + 2) res.plate.push(im); else res.body.push(im);
    }
    if (items.length && res.body.length) {
      const xs = res.body.map((i) => i.xc);
      const mid = (Math.min(...xs) + Math.max(...xs)) / 2;
      for (const im of res.body) {
        let best = items[0];
        for (const it of items) if (Math.abs(it.y - im.yc) < Math.abs(best.y - im.yc)) best = it;
        if (im.bbox[1] - 5 <= best.y && best.y <= im.bbox[3] + 5) {
          im.side = im.xc < mid ? "전" : "후"; im.item = best; best.photos.push(im);
        }
      }
    }
    for (const im of [...res.plate, ...res.body]) {
      const obj = await getImgObj(page, im);
      im.hash = obj ? dhashFromImage(obj, pdfjsLib.ImageKind) : null;
      if (obj && im === res.plate[0] && opts.thumb) {
        try { im.thumb = await opts.thumb(obj, unit); } catch (e) { /* 썸네일 실패는 무시 */ }
      }
      delete im.ref;
    }
    return res;
  }

  /* ───────────── 대조 ───────────── */
  function compare(sheets, pages) {
    const issues = [], summary = [], units = new Map(), covered = {};
    for (const p of pages) {
      if (!p.site) {
        issues.push(["(현장 미확인)", p.unit[0], p.unit[1], "현장 확인 불가",
          `${p.file} ${p.pno}쪽: 단지명 '${p.siteText}'·동호수와 맞는 엑셀 시트를 찾지 못함`]);
        continue;
      }
      const k = `${p.site}\u0000${p.unit[0]}-${p.unit[1]}`;
      if (!units.has(k)) units.set(k, { site: p.site, unit: p.unit, items: [], pages: [] });
      const u = units.get(k);
      u.items.push(...p.items); u.pages.push(`${p.file} ${p.pno}쪽`);
      (covered[p.site] = covered[p.site] || new Set()).add(p.unit[0]);
    }
    for (const u of units.values()) {
      const sh = sheets[u.site], [d, h] = u.unit, x = sh.units.get(`${d}-${h}`);
      if (!x) { issues.push([u.site, d, h, "엑셀 행 없음", "사진대지에는 있는데 엑셀에 이 세대가 없음"]); continue; }
      if (!REPLACED.includes(x.status))
        issues.push([u.site, d, h, "상태 표기", `엑셀 상태가 '${x.status || "(없음)"}'인데 사진대지가 있음`]);
      const pc = {}, notDone = [], half = [];
      for (const it of u.items) {
        let b, a;
        if (it.mode === "photo") {
          const s = new Set(it.photos.map((p) => p.side)); b = s.has("전"); a = s.has("후");
        } else { b = it.labelBefore; a = it.labelAfter; }
        const label = `${it.no}.${it.name}${it.spec ? " " + it.spec : ""}`;
        if (b && a) {
          const cat = category(it.name);
          const w = it.spec ? watt(it.spec) : (cat === "현관등" ? 10 : null);
          const k = keyOf(cat, w, sh.hasWall ? variant(it.spec) : "");
          pc[k] = (pc[k] || 0) + 1;
        } else if (b || a) half.push(`${label} (시공${b ? "후" : "전"} 사진 없음)`);
        else notDone.push(label);
      }
      const nos = u.items.map((i) => i.no);
      if (nos.some((n, i) => n !== i + 1)) issues.push([u.site, d, h, "번호 순서", `품목 번호가 이어지지 않음: ${nos.join(", ")}`]);
      for (const m of half) issues.push([u.site, d, h, "사진 누락", m]);
      const keys = [...new Set([...Object.keys(pc), ...Object.keys(x.cnt)])].sort();
      const diff = keys.filter((k) => (pc[k] || 0) !== (x.cnt[k] || 0))
        .map((k) => `${fmtKey(k)} 엑셀 ${x.cnt[k] || 0} / 사진대지 ${pc[k] || 0}`);
      if (diff.length) issues.push([u.site, d, h, "수량 불일치", diff.join(", ")]);
      const tp = Object.values(pc).reduce((s, v) => s + v, 0);
      if (x.total !== tp) issues.push([u.site, d, h, "합계 불일치", `엑셀 계 ${x.total} / 사진대지 ${tp}`]);
      if (x.status === "교체" && notDone.length)
        issues.push([u.site, d, h, "상태 표기", `엑셀 상태가 '교체'인데 미교체 품목이 있음(${notDone.join(", ")}) → '부분교체'인지 확인`]);
      if (x.status === "부분교체" && !notDone.length && !half.length)
        issues.push([u.site, d, h, "상태 표기", "엑셀 상태가 '부분교체'인데 모든 품목 사진이 있음"]);
      summary.push({ site: u.site, dong: d, ho: h, type: x.type, status: x.status, xl: x.total, pdf: tp,
        notDone: notDone.join(", "), note: x.note, pages: u.pages.join(", ") });
    }
    for (const site in covered) {
      for (const [k, x] of sheets[site].units) {
        const [d, h] = k.split("-").map(Number);
        if (covered[site].has(d) && REPLACED.includes(x.status) && !units.has(`${site}\u0000${k}`))
          issues.push([site, d, h, "사진대지 누락", `엑셀 상태 '${x.status}', 계 ${x.total}인데 사진대지에 이 세대가 없음`]);
      }
    }
    summary.sort((a, b) => a.site.localeCompare(b.site) || a.dong - b.dong || a.ho - b.ho);
    return { issues, summary, covered };
  }

  /* 같은 사진·비슷한 사진: 16비트씩 16구간으로 나눠, 한 구간이라도 같은 것만 비교 */
  function photoIssues(pages) {
    const issues = [], refs = [];
    for (const p of pages) {
      if (!p.site) continue;
      const where = `${p.file} ${p.pno}쪽`;
      for (const im of p.plate) if (im.hash) refs.push({ p, im, plate: true, where, label: "호수판" });
      // 품목 칸에 들어가지 않은 사진(엑셀 쪽나눔 때 셀 뒤에 가려진 사본 등)은 인쇄에 보이지 않으므로 비교하지 않음
      for (const im of p.body) if (im.hash && im.item) refs.push({ p, im, plate: false, where,
        label: im.item ? `${im.item.no}.${im.item.name} ${im.side || ""}`.trim() : "사진" });
    }
    // 사진마다 후보만 따로 모아 비교한다(전체 쌍 목록을 들고 있지 않음 → 사진 수가 많아도 메모리 한도에 걸리지 않음).
    // 흰 천장·어두운 사진처럼 비슷한 값이 아주 많은 구간(BUCKET_CAP 초과)은 후보 찾기에서 건너뛴다.
    const BUCKET_CAP = 3000, MAX_HITS = 6;
    const buckets = new Map(), cand = new Set();
    refs.forEach((r, idx) => {
      const h = r.im.hash, keys = [];
      cand.clear();
      for (let b = 0; b < 16; b++) {
        const key = b * 65536 + ((h[b >> 1] >>> ((b & 1) * 16)) & 0xffff);
        keys.push(key);
        const arr = buckets.get(key);
        if (arr && arr.length <= BUCKET_CAP) for (const j of arr) cand.add(j);
      }
      const hits = [];
      for (const j of cand) {
        const a = refs[j], dist = hdist(a.im.hash, h);
        const sameUnit = a.p.site === r.p.site && a.p.unit[0] === r.p.unit[0] && a.p.unit[1] === r.p.unit[1];
        if (a.plate || r.plate) {
          if (!(a.plate && r.plate) || sameUnit || dist > 0) continue;   // 호수판은 다른 세대와 완전히 같을 때만
        } else if (dist > NEAR_DUP_BITS) continue;
        hits.push([a, dist, sameUnit]);
        if (hits.length > MAX_HITS) break;
      }
      // 한 사진이 다른 사진 여러 장과 다 비슷하면(흰 천장·까만 화면 등 특징 없는 사진) 재사용으로 보기 어려워 건너뜀
      if (hits.length <= MAX_HITS) for (const [a, dist, sameUnit] of hits) {
        const kind = dist === 0 ? "사진 중복" : "유사 사진";
        const desc = `${a.p.unit[1]}호 ${a.label} (${a.where}) ↔ ${r.p.unit[1]}호 ${r.label} (${r.where})`;
        const msg = (dist === 0 ? "같은 사진이 여러 칸에 사용됨: " : "거의 같은 사진: ") + desc;
        issues.push([a.p.site, a.p.unit[0], a.p.unit[1], kind, msg]);
        if (!sameUnit) issues.push([r.p.site, r.p.unit[0], r.p.unit[1], kind, msg]);
      }
      for (const key of keys) {
        let arr = buckets.get(key);
        if (!arr) buckets.set(key, (arr = []));
        arr.push(idx);
      }
    });
    return issues;
  }

  const ORDER = { "사진대지 누락": 0, "수량 불일치": 1, "합계 불일치": 2, "사진 누락": 3, "사진 중복": 4, "유사 사진": 5,
    "상태 표기": 6, "엑셀 행 없음": 7, "번호 순서": 8, "현장 확인 불가": 9 };
  function groupIssues(issues) {
    const g = new Map();
    for (const [site, d, h, kind, msg] of issues) {
      const k = [site, d, kind, msg].join("\u0000");
      if (!g.has(k)) g.set(k, { site, dong: d, kind, msg, hos: new Set() });
      g.get(k).hos.add(h);
    }
    return [...g.values()].map((x) => ({ ...x, hos: [...x.hos].sort((a, b) => a - b) }))
      .sort((a, b) => a.site.localeCompare(b.site) || a.dong - b.dong || (ORDER[a.kind] ?? 99) - (ORDER[b.kind] ?? 99) || a.hos[0] - b.hos[0]);
  }

  const api = { parseWorkbook, resolveSite, analyzePage, compare, photoIssues, groupIssues, norm };
  if (typeof module !== "undefined" && module.exports) module.exports = api; else root.Review = api;
})(typeof self !== "undefined" ? self : this);
