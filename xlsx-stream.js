/* Streaming .xlsx/.xlsm reader. Reads only the sheet and columns asked for, so a 260 MB workbook
   (670 MB sheet) can be read in a browser worker without loading it all in memory. */
const XlsxStream = (() => {
  const dec = new TextDecoder();
  async function buf(blob, a, b) { return new Uint8Array(await blob.slice(a, b).arrayBuffer()); }
  async function directory(blob) {
    const n = blob.size, tail = await buf(blob, Math.max(0, n - 65600), n), v = new DataView(tail.buffer);
    let p = tail.length - 22;
    while (p >= 0 && v.getUint32(p, true) !== 0x06054b50) p--;
    if (p < 0) throw new Error("ไฟล์นี้ไม่ใช่ Excel (.xlsx / .xlsm)");
    const size = v.getUint32(p + 12, true), off = v.getUint32(p + 16, true);
    const cd = await buf(blob, off, off + size), d = new DataView(cd.buffer), out = {};
    for (let i = 0; i + 46 <= cd.length && d.getUint32(i, true) === 0x02014b50;) {
      const nl = d.getUint16(i + 28, true), xl = d.getUint16(i + 30, true), cl = d.getUint16(i + 32, true);
      const name = dec.decode(cd.subarray(i + 46, i + 46 + nl));
      out[name] = { method: d.getUint16(i + 10, true), csize: d.getUint32(i + 20, true), size: d.getUint32(i + 24, true), off: d.getUint32(i + 42, true) };
      i += 46 + nl + xl + cl;
    }
    return out;
  }
  async function open(blob, e) {
    const h = await buf(blob, e.off, e.off + 30), d = new DataView(h.buffer);
    const s = e.off + 30 + d.getUint16(26, true) + d.getUint16(28, true);
    const raw = blob.slice(s, s + e.csize).stream();
    return e.method === 0 ? raw : raw.pipeThrough(new DecompressionStream("deflate-raw"));
  }
  async function text(blob, e) { return e ? await new Response(await open(blob, e)).text() : ""; }
  const ENT = { lt: "<", gt: ">", amp: "&", quot: '"', apos: "'" };
  const unesc = s => s.indexOf("&") < 0 ? s : s.replace(/&(#x?[0-9a-fA-F]+|\w+);/g, (m, k) => k[0] === "#" ? String.fromCodePoint(k[1] === "x" ? parseInt(k.slice(2), 16) : +k.slice(1)) : ENT[k] ?? m);
  const attr = (s, k) => { const m = s.match(new RegExp("(?:^|\\s)" + k + '="([^"]*)"')); return m ? unesc(m[1]) : ""; };
  const tTxt = s => { let o = ""; for (const m of s.replace(/<rPh[\s\S]*?<\/rPh>/g, "").matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)) o += m[1]; return unesc(o); };
  /* feed(tag) : call cb with each complete <tag>…</tag> */
  async function eachElement(stream, tag, cb, onBytes) {
    const td = new TextDecoder(), rd = stream.getReader(), close = "</" + tag + ">"; let carry = "", got = 0;
    const openRe = new RegExp("<" + tag + "[\\s>/]", "g");
    for (;;) {
      const { value, done } = await rd.read();
      if (value) { got += value.length; carry += td.decode(value, { stream: true }); onBytes && onBytes(got); }
      if (!done && carry.length < 262144) continue;
      let pos = 0;
      for (;;) {
        openRe.lastIndex = pos; const m = openRe.exec(carry); if (!m) { pos = Math.max(pos, carry.length - 20); break; }
        const gt = carry.indexOf(">", m.index); if (gt < 0) { pos = m.index; break; }
        if (carry[gt - 1] === "/") { pos = gt + 1; if (cb(carry.slice(m.index, gt + 1), "") === false) { rd.cancel(); return; } continue; }
        const end = carry.indexOf(close, gt); if (end < 0) { pos = m.index; break; }
        if (cb(carry.slice(m.index, gt + 1), carry.slice(gt + 1, end)) === false) { rd.cancel(); return; }
        pos = end + close.length;
      }
      carry = carry.slice(pos);
      if (done) return;
    }
  }
  const colNum = r => { let n = 0; for (let i = 0; i < r.length; i++) { const c = r.charCodeAt(i); if (c < 65) break; n = n * 26 + c - 64; } return n - 1; };
  async function sheets(blob, dir) {
    const wb = await text(blob, dir["xl/workbook.xml"]), rel = await text(blob, dir["xl/_rels/workbook.xml.rels"]), map = {};
    for (const m of rel.matchAll(/<Relationship\s[^>]*>/g)) map[attr(m[0], "Id")] = attr(m[0], "Target");
    return [...wb.matchAll(/<sheet\s[^>]*>/g)].map(m => { const t = map[attr(m[0], "r:id")] || ""; return { name: attr(m[0], "name"), path: t[0] === "/" ? t.slice(1) : "xl/" + t }; });
  }
  /* rows(blob,{pick,header,columns,onRow,onProgress})
     pick(name): choose the sheet · header(cells): true when a row is the header row
     onRow(get,rowNo): get("COLUMN NAME") → string · pre(cells,rowNo): rows above the header */
  async function rows(blob, { pick, isHeader, onHeader, onRow, pre, onProgress }) {
    const dir = await directory(blob), list = await sheets(blob, dir), sh = pick(list);
    if (!sh || !dir[sh.path]) throw new Error("ไม่พบแท็บที่ต้องใช้ในไฟล์นี้ (มี: " + list.map(s => s.name).join(", ") + ")");
    const ss = [];
    if (dir["xl/sharedStrings.xml"]) await eachElement(await open(blob, dir["xl/sharedStrings.xml"]), "si", (o, x) => { ss.push(tTxt(x)); });
    const cellRe = /<c\s([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g; let idx = null, n = 0; const total = dir[sh.path].size || 1;
    const val = (a, x) => {
      if (!x) return "";
      const t = a.indexOf(' t="s"') >= 0 || a.startsWith('t="s"') ? "s" : a.indexOf('t="inlineStr"') >= 0 ? "i" : "";
      if (t === "i") return tTxt(x);
      const p = x.indexOf("<v>"); if (p < 0) return "";
      const v = x.slice(p + 3, x.indexOf("</v>", p)); return t === "s" ? ss[+v] ?? "" : unesc(v);
    };
    await eachElement(await open(blob, dir[sh.path]), "row", (o, x) => {
      n++; const cells = []; let m, auto = 0; cellRe.lastIndex = 0;
      while ((m = cellRe.exec(x))) {
        const a = m[1], r = a.indexOf('r="'); const c = r >= 0 && (r === 0 || a[r - 1] === " ") ? colNum(a.slice(r + 3, r + 7)) : auto; auto = c + 1;
        if (idx && !idx.want[c]) continue;
        cells[c] = val(a, m[2]);
      }
      if (!idx) {
        if (isHeader(cells)) { const by = {}, want = []; cells.forEach((h, i) => { h = String(h || "").trim(); if (h && !(h in by)) by[h] = i; }); idx = { by, want }; const need = onHeader ? onHeader(Object.keys(by)) : Object.keys(by); need.forEach(h => { if (h in by) want[by[h]] = true; }); }
        else pre && pre(cells, n);
        return n < 60 || idx ? undefined : false;
      }
      return onRow(k => { const i = idx.by[k]; return i === undefined ? "" : (cells[i] ?? ""); }, n);
    }, b => onProgress && onProgress(Math.min(1, b / total)));
    if (!idx) throw new Error("ไฟล์นี้ไม่ตรงกับปุ่มที่เลือก (ไม่พบหัวคอลัมน์ที่ต้องใช้ในแท็บ " + sh.name + ")");
    return { sheet: sh.name, rows: n };
  }
  return { rows, directory, sheets };
})();
if (typeof module !== "undefined") module.exports = XlsxStream;
