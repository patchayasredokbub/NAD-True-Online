/* Turns the three Excel files into small packs. Used by worker.js in the page (and by Node when seeding). */
const Model = (() => {
  const X = typeof XlsxStream !== "undefined" ? XlsxStream : require("./xlsx-stream.js");
  const num = v => { const n = Number(String(v ?? "").replace(/,/g, "")); return isFinite(n) ? n : 0; };
  const r2 = n => Math.round(n * 100) / 100;
  /* any Excel date → whole days since 1970-01-01, or 0 */
  function day(v) {
    v = String(v ?? "").trim(); if (!v) return 0; let m;
    if ((m = v.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/))) return Date.UTC(+m[3], m[2] - 1, +m[1]) / 864e5;
    if ((m = v.match(/^(\d{4})-(\d{2})-(\d{2})/))) return Date.UTC(+m[1], m[2] - 1, +m[3]) / 864e5;
    const n = Number(v); if (!isFinite(n)) return 0;
    if (n > 19000101 && n < 21001231) return Date.UTC(Math.floor(n / 1e4), Math.floor(n / 100) % 100 - 1, n % 100) / 864e5;
    return n > 30000 && n < 80000 ? Math.floor(n) - 25569 : 0;
  }
  const id = v => { v = String(v ?? "").trim(); return /^\d+(\.\d+)?e\+?\d+$/i.test(v) ? String(Number(v)) : v.replace(/\.0$/, ""); };
  const dict = () => { const l = [], m = new Map(); return { l, i: v => { let k = m.get(v); if (k === undefined) { k = l.length; l.push(v); m.set(v, k); } return k; } }; };
  const need = (h, cols, what) => { const s = new Set(h), miss = cols.filter(c => !s.has(c)); if (miss.length) throw new Error("ไฟล์ " + what + " ขาดคอลัมน์: " + miss.join(", ")); return cols; };
  const has = (cells, ...k) => { const s = new Set(cells.map(c => String(c ?? "").trim())); return k.every(x => s.has(x)); };

  async function unpaid(blob, name, onProgress) {
    const cols = ["TDS Province Partner", "Group Channel", "TDS Special Channel", "Partner Code", "Partner Name", "SCAB Province", "Act_Mth", "Act_Day", "ACCOUNT_ID", "Asset Num", "DueDate_B1", "Status B1", "BillAmt_bill1", "DueDate_B2", "Status B2", "BillAmt_bill2"];
    const pv = dict(), ch = dict(), pt = dict(), sp = dict(), seen = new Set(); let asof = 0;
    const o = { a: [], c: [], v: [], h: [], p: [], s: [], m: [], g: [], d1: [], s1: [], b1: [], d2: [], s2: [], b2: [] };
    await X.rows(blob, {
      pick: l => l.find(s => /data\s*bill/i.test(s.name)) || l[0], isHeader: c => has(c, "Asset Num", "DueDate_B1"), onProgress,
      pre: c => { const m = c.join(" ").match(/as\s*of\s*:?\s*(\d{1,2}\/\d{1,2}\/\d{4})/i); if (m) asof = day(m[1]); },
      onHeader: h => need(h, cols, "Unpaid Data"),
      onRow: g => {
        const a = id(g("Asset Num")); if (!a || seen.has(a)) return; seen.add(a);
        o.a.push(a); o.c.push(id(g("ACCOUNT_ID"))); o.v.push(pv.i(g("TDS Province Partner").trim()));
        o.h.push(ch.i(g("TDS Special Channel").trim() + "|" + g("Group Channel").trim()));
        o.p.push(pt.i(id(g("Partner Code")) + "|" + g("Partner Name").trim())); o.s.push(sp.i(g("SCAB Province").trim()));
        o.m.push(+id(g("Act_Mth")) || 0); o.g.push(day(g("Act_Day")));
        for (const b of [1, 2]) { o["d" + b].push(day(g("DueDate_B" + b))); o["s" + b].push(g("Status B" + b).trim() === "O" ? 1 : g("Status B" + b).trim() === "C" ? 0 : 2); o["b" + b].push(r2(num(g("BillAmt_bill" + b)))); }
      }
    });
    if (!o.a.length) throw new Error("ไม่พบข้อมูล Circuit ในไฟล์นี้");
    return { meta: { kind: "unpaid", file: name, asof, rows: o.a.length }, parts: { main: { asof, pv: pv.l, ch: ch.l, pt: pt.l, sp: sp.l, ...o } } };
  }

  async function sales(blob, name, onProgress) {
    const cols = ["SOURCES", "SUBS_STATUS", "ACTIVATION_DAY", "ASSET_NUM", "PARTNER_CODE", "PARTNER_NAME", "TDS_PROVINCE_PARTNER", "TDS_SPECIAL_CHANNEL", "GROUP_CHANNEL", "TDS_REGION_PARTNER", "TDS_REGION_CUST", "TEAM_CODE_CUST", "ORG_LEVEL_AA_NAME_CUST", "PROMOTION_CODE", "PROMOTION_DESC", "RC_PRICE"];
    const tm = dict(), ch = dict(), pr = dict(), desc = {}, agg = new Map(), pool = {}, staff = new Map(), a = [], at = [], months = {}, seen = new Set(); let max = 0, rows = 0;
    await X.rows(blob, {
      pick: l => l.find(s => s.name.trim().toLowerCase() === "data"), isHeader: c => has(c, "SOURCES", "ASSET_NUM"), onProgress,
      onHeader: h => need(h, cols, "true_online_new_sales"),
      onRow: g => {
        /* rule: only rows with SOURCES = TOL-CONNECT and SUBS_STATUS = Connect, for pool, location and promotion */
        if (g("SOURCES").trim() !== "TOL-CONNECT" || g("SUBS_STATUS").trim() !== "Connect") return;
        const asset = id(g("ASSET_NUM")); if (!asset || seen.has(asset)) return; seen.add(asset); rows++;
        const d = day(g("ACTIVATION_DAY")); if (d) { const t = new Date(d * 864e5), ym = t.getUTCFullYear() * 100 + t.getUTCMonth() + 1; months[ym] = (months[ym] || 0) + 1; if (d > max) max = d; }
        let team = g("TEAM_CODE_CUST").trim(); if (!team || team === "ไม่ระบุ") team = "~" + g("ORG_LEVEL_AA_NAME_CUST").trim();
        const t = tm.i(team), south = g("TDS_REGION_PARTNER").trim() === "South" || g("TDS_REGION_CUST").trim() === "South", grp = g("GROUP_CHANNEL").trim(), code = id(g("PARTNER_CODE"));
        if (south || grp === "Direct Sales") pool[code] = (pool[code] || 0) + 1;
        const sc = g("TDS_SPECIAL_CHANNEL").trim();
        if (sc === "Direct Sales Van" || sc === "Sale Social Officer") { const k = code + "|" + sc + "|" + g("TDS_PROVINCE_PARTNER").trim(); let e = staff.get(k); if (!e) staff.set(k, e = [code, g("PARTNER_NAME").trim(), g("TDS_PROVINCE_PARTNER").trim(), sc, 0]); e[4]++; }
        if (south) { a.push(asset); at.push(t); }
        const pc = g("PROMOTION_CODE").trim() || "ไม่ระบุ", p = pr.i(pc); desc[p] = desc[p] || g("PROMOTION_DESC").trim();
        const k = t + "," + ch.i(g("TDS_SPECIAL_CHANNEL").trim() + "|" + grp) + "," + p, rc = num(g("RC_PRICE")); let e = agg.get(k); if (!e) agg.set(k, e = [0, 0, 0]);
        e[0]++; if (rc > 0) { e[1] += rc; e[2]++; }
      }
    });
    if (!rows) throw new Error("ไม่พบแถว TOL-CONNECT ที่ SUBS_STATUS = Connect");
    const ym = +Object.entries(months).sort((x, y) => y[1] - x[1])[0]?.[0] || +(name.match(/20\d{4}/) || [0])[0];
    const last = Date.UTC(Math.floor(ym / 100), ym % 100, 0) / 864e5, G = { t: [], c: [], p: [], n: [], s: [], z: [] };
    for (const [k, e] of agg) { const q = k.split(","); G.t.push(+q[0]); G.c.push(+q[1]); G.p.push(+q[2]); G.n.push(e[0]); G.s.push(r2(e[1])); G.z.push(e[2]); }
    return { meta: { kind: "sales", ym, file: name, rows, last: max, full: max >= last }, parts: { pool: { n: pool, s: [...staff.values()] }, map: { tm: tm.l, ch: ch.l, pr: pr.l.map((c, i) => [c, desc[i]]), g: G, a, at } } };
  }

  async function master(blob, name, onProgress) {
    const cols = ["CCAATT", "PROVINCE_TH", "DISTRICT_TH", "SUB_DISTRICT_TH", "PROVINCE_EN", "TEAM_CODE", "TDS_RGM_CODE"], team = {}, area = {}, prov = {}, reg = {};
    await X.rows(blob, {
      pick: l => l.find(s => s.name.trim().toLowerCase() === "master"), isHeader: c => has(c, "TEAM_CODE", "CCAATT"), onProgress,
      onHeader: h => need(h, cols, "Master_MOOC"),
      onRow: g => {
        const t = g("TEAM_CODE").trim(), c = id(g("CCAATT")); if (!t || t === "ไม่ระบุ" || c.length !== 6) return;
        if (!team[t]) team[t] = c; if (!area[c]) area[c] = [g("DISTRICT_TH").trim(), g("SUB_DISTRICT_TH").trim()];
        const p = c.slice(0, 2); prov[p] = [g("PROVINCE_TH").trim(), g("PROVINCE_EN").trim()]; const r = g("TDS_RGM_CODE").trim().replace(/^BMA.*/, "BMA"); if (r) (reg[p] = reg[p] || {})[r] = (reg[p][r] || 0) + 1;
      }
    });
    const n = Object.keys(team).length; if (!n) throw new Error("ไม่พบ TEAM_CODE ในแท็บ Master");
    for (const p in prov) prov[p].push(Object.entries(reg[p] || { "": 1 }).sort((a, b) => b[1] - a[1])[0][0]);
    return { meta: { kind: "master", file: name, rows: n }, parts: { main: { team, area, prov } } };
  }

  async function pack(obj) {
    const z = new Uint8Array(await new Response(new Blob([JSON.stringify(obj)]).stream().pipeThrough(new CompressionStream("gzip"))).arrayBuffer());
    const out = []; for (let i = 0; i < z.length; i += 150000) { let s = ""; const c = z.subarray(i, i + 150000); for (let j = 0; j < c.length; j += 8192) s += String.fromCharCode(...c.subarray(j, j + 8192)); out.push(btoa(s)); }
    return out;
  }
  async function unpack(chunks) {
    const b = chunks.map(c => Uint8Array.from(atob(c), x => x.charCodeAt(0)));
    return JSON.parse(await new Response(new Blob(b).stream().pipeThrough(new DecompressionStream("gzip"))).text());
  }
  async function run(kind, blob, name, onProgress) {
    const r = await { unpaid, sales, master }[kind](blob, name, onProgress), chunks = {}; r.meta.parts = {};
    for (const k in r.parts) { chunks[k] = await pack(r.parts[k]); r.meta.parts[k] = chunks[k].length; }
    return { meta: r.meta, chunks };
  }
  return { run, unpack, day };
})();
if (typeof module !== "undefined") module.exports = Model;
