{
const $ = i => document.getElementById(i), esc = s => String(s ?? "").replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);
const fmt = (n, d = 0) => Number(n || 0).toLocaleString("en-US", { minimumFractionDigits: d, maximumFractionDigits: d });
const TM = ["ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.", "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."];
const ymT = ym => TM[ym % 100 - 1] + " " + Math.floor(ym / 100), dT = d => d ? new Date(d * 864e5).toLocaleDateString("en-GB", { timeZone: "UTC" }) : "–";
const iso = d => new Date(d * 864e5).toISOString().slice(0, 10), addYm = (ym, k) => { const t = Math.floor(ym / 100) * 12 + ym % 100 - 1 + k; return Math.floor(t / 12) * 100 + t % 12 + 1; };
const today = () => { const n = new Date(); return Date.UTC(n.getFullYear(), n.getMonth(), n.getDate()) / 864e5; };
const FOCUS = ["Direct Sales Van", "Sale Social Officer"], ST = ["โทรแล้ว/นัดจ่าย", "ยังไม่โทร", "โทรแล้ว/ติดต่อไม่ได้", "แจ้งว่าจ่ายแล้ว"], STC = { "โทรแล้ว/นัดจ่าย": "a", "ยังไม่โทร": "", "โทรแล้ว/ติดต่อไม่ได้": "w", "แจ้งว่าจ่ายแล้ว": "v" };
let T = today(), store, packs = {}, U = null, fu = {}, rows = [], shown = 40, openA = null, draft = null, visMonths = "", unFu = [], loadErr = false;
const S = { prov: null, ch: "", staff: "", q: "", mo: [], bill: [], dpd: [], st: [], sort: "dpd", act: 0 };
try { const s = JSON.parse(localStorage.getItem("nad-filter") || "{}"); for (const k of ["prov", "ch", "staff", "sort"]) if (typeof s[k] === "string") S[k] = s[k]; } catch {}
const keep = () => { try { localStorage.setItem("nad-filter", JSON.stringify({ prov: S.prov, ch: S.ch, staff: S.staff, sort: S.sort })); } catch {} };
let tt; const toast = m => { $("toast").textContent = m; $("toast").hidden = false; const h = document.querySelector("dialog[open]") || document.body; h.append($("toast")); clearTimeout(tt); tt = setTimeout(() => { $("toast").hidden = true; }, 4500); };
const note = (h, err) => { $("note").hidden = !h; $("note").className = err ? "err" : ""; $("note").innerHTML = h || ""; };

/* ---------- storage: shared database when published, this browser otherwise ---------- */
const idb = new Promise((ok, no) => { try { const r = indexedDB.open("nad-dashboard", 1); r.onupgradeneeded = () => r.result.createObjectStore("kv"); r.onsuccess = () => ok(r.result); r.onerror = () => no(r.error); } catch (e) { no(e); } }); idb.catch(() => {});
const kv = async (mode, f) => { const d = await idb; return new Promise((ok, no) => { const t = d.transaction("kv", mode), r = f(t.objectStore("kv")); t.oncomplete = () => ok(r.result); t.onerror = () => no(t.error); }); };
function localStore() {
  const subs = [], all = async c => { const o = {}; await kv("readonly", s => { const r = s.openCursor(IDBKeyRange.bound(c + "/", c + "/\uffff")); r.onsuccess = () => { const k = r.result; if (k) { o[k.key.slice(c.length + 1)] = k.value; k.continue(); } }; return r; }); return o; };
  const fire = p => subs.forEach(s => p.startsWith(s.c + "/") && all(s.c).then(s.cb));
  return { shared: false, set: async (p, v) => { await kv("readwrite", s => s.put(v, p)); fire(p); }, del: async p => { await kv("readwrite", s => s.delete(p)); fire(p); }, get: p => kv("readonly", s => s.get(p)),
    watch: (c, m, cb) => { const s = { c, cb }; subs.push(s); all(c).then(cb, () => cb({})); return () => subs.splice(subs.indexOf(s), 1); } };
}
function sharedStore(db) {
  const again = async f => { for (let i = 0; ; i++) try { return await f(); } catch (e) { if (i > 4 || !["unavailable", "resource_exhausted"].includes(e.code)) throw e; await new Promise(r => setTimeout(r, 600 * 2 ** i + Math.random() * 400)); } };
  return { shared: true, set: (p, v) => again(() => db.doc(p).set(v)), del: p => again(() => db.doc(p).delete()), get: async p => { const s = await again(() => db.doc(p).get()); return s.exists ? s.data() : undefined; },
    watch: (c, m, cb, err) => { let q = db.collection(c); if (m) q = q.where("m", "==", m).limit(1000); return q.onSnapshot(s => { const o = {}; s.docs.forEach(d => { o[d.id] = d.data(); }); cb(o, s.metadata.fromCache); }, err); } };
}
/* Google Sheet through the Apps Script web app. The team code is checked by the script on every call. */
function sheetStore(url) {
  let pin = "", asking = null, writes = 0, timer = 0, busyPoll = null, last = null; const subs = []; try { pin = localStorage.getItem("nad-pin") || ""; } catch {}
  const ask = msg => asking ||= new Promise(ok => {
    $("pinE").textContent = msg || ""; $("pin").showModal(); $("pinI").value = ""; $("pinI").focus(); $("pin").oncancel = e => e.preventDefault();
    $("pinF").onsubmit = e => { e.preventDefault(); const v = $("pinI").value.trim(); if (!v) return; pin = v; try { localStorage.setItem("nad-pin", v); } catch {} $("pin").close(); asking = null; ok(); };
  });
  const call = async (fn, ...args) => {
    for (let net = 0; ;) {
      if (!pin || asking) await ask(""); const used = pin; let j;
      try { const r = await fetch(url, { method: "POST", body: JSON.stringify({ pin, fn, args }), credentials: "omit", redirect: "follow" }); j = await r.json(); }
      catch (e) { if (++net > 3) throw Object.assign(new Error("เชื่อมต่อ Google Sheet ไม่ได้"), { code: "network" }); await new Promise(r => setTimeout(r, 800 * 2 ** net)); continue; }
      if (j.ok) return j.data; if (j.code === "pin") { if (used === pin) await ask("รหัสทีมไม่ถูกต้อง ลองอีกครั้ง"); continue; }
      throw Object.assign(new Error(j.error || "บันทึกไม่สำเร็จ"), { code: j.code });
    }
  };
  const months = () => [...new Set(subs.filter(s => s.c === "fu").map(s => String(s.m)))], give = s => { if (last) s.c === "packs" ? s.cb(last.packs) : last.fu[s.m] && s.cb(last.fu[s.m]); };
  const poll = () => busyPoll ||= (async () => { clearTimeout(timer); const w = writes, ms = months();
    try { const d = await call("sync", ms); if (w === writes) { const old = last; last = d; subs.forEach(s => { const k = s.c === "packs" ? d.packs : d.fu[s.m], o = old && (s.c === "packs" ? old.packs : old.fu[s.m]); if (k && JSON.stringify(k) !== JSON.stringify(o)) give(s); }); } }
    catch (e) { if (!last) subs.forEach(s => s.err && s.err(e)); }
    busyPoll = null; clearTimeout(timer); timer = setTimeout(tick, months().join() !== ms.join() || w !== writes ? 50 : 60000); })();
  const tick = () => document.hidden ? 0 : poll(); addEventListener("visibilitychange", tick);
  const write = async (fn, a, apply) => { writes++; try { const r = await call(fn, ...a); if (last && apply) apply(r); return r; } finally { writes++; } };
  const cut = p => [p.slice(0, p.indexOf("/")), p.slice(p.indexOf("/") + 1)];
  return { shared: true, sheet: true,
    get: async p => { const d = await call("getChunk", cut(p)[1]); return d === null ? undefined : { d }; },
    set: async (p, v) => { const [c, k] = cut(p); if (c === "chunks") return call("putChunk", k, v.d); if (c === "packs") { await write("putPack", [k, v], () => { last = { ...last, packs: { ...last.packs, [k]: v } }; }); return subs.filter(s => s.c === "packs").forEach(give); } return write("saveFu", [k, v], () => { last = { ...last, fu: { ...last.fu, [v.m]: { ...last.fu[v.m], [k]: v } } }; }); },
    del: async p => { const [c, k] = cut(p); if (c === "chunks") return call("delChunk", k); if (c === "packs") { await write("delPack", [k], () => { const o = { ...last.packs }; delete o[k]; last = { ...last, packs: o }; }); return subs.filter(s => s.c === "packs").forEach(give); } return write("delFu", [k], () => { const f = {}; for (const m in last.fu) { f[m] = { ...last.fu[m] }; delete f[m][k]; } last = { ...last, fu: f }; }); },
    watch: (c, m, cb, err) => { const s = { c, m, cb, err }; subs.push(s); if (last) give(s); if (!last || (c === "fu" && !last.fu[m])) poll(); return () => subs.splice(subs.indexOf(s), 1); } };
}
async function pool(jobs, n = 4) { const out = []; let i = 0; await Promise.all(Array.from({ length: n }, async () => { while (i < jobs.length) { const k = i++; out[k] = await jobs[k](); } })); return out; }
const mem = {};
async function part(id, name) {
  const m = packs[id]; if (!m) return null; const key = id + "." + m.v + "." + name; if (mem[key]) return mem[key];
  return mem[key] = (async () => {
    let c; if (store.shared) try { c = await kv("readonly", s => s.get("cache/" + key)); } catch {}
    if (!c) { c = await pool(Array.from({ length: m.parts[name] }, (_, i) => async () => { const d = await store.get("chunks/" + key + "." + i); if (!d) throw new Error("ข้อมูลไม่ครบ กรุณาอัปโหลดไฟล์ใหม่"); return d.d; })); if (store.shared) kv("readwrite", s => s.put(c, "cache/" + key)).catch(() => {}); }
    return Model.unpack(c);
  })().catch(e => { delete mem[key]; throw e; });
}
async function dropChunks(id, m) { const l = []; for (const p in m.parts) for (let i = 0; i < m.parts[p]; i++) l.push(() => store.del("chunks/" + id + "." + m.v + "." + p + "." + i)); await pool(l, 3); }
async function savePack(id, r) {
  const old = packs[id], v = Date.now().toString(36), l = [];
  for (const p in r.chunks) r.chunks[p].forEach((d, i) => l.push(() => store.set("chunks/" + id + "." + v + "." + p + "." + i, { d })));
  await pool(l, 3); await store.set("packs/" + id, { ...r.meta, v, at: Date.now() }); if (old) dropChunks(id, old).catch(() => {});
}
async function delPack(id) { const m = packs[id]; await store.del("packs/" + id); dropChunks(id, m).catch(() => {}); }

/* ---------- uploads ---------- */
let upKind = "", busy = false;
const pick = (k, multi) => { if (busy) return toast("กำลังอ่านไฟล์ก่อนหน้าอยู่"); upKind = k; $("file").multiple = !!multi; $("file").value = ""; $("file").click(); };
$("file").onchange = () => { const f = [...$("file").files]; if (f.length) upload(upKind, f); };
const parse = (kind, file, cb) => new Promise((ok, no) => { const w = new Worker("worker.js?v=261224082312"); w.onmessage = e => { if (e.data.p !== undefined) return cb(e.data.p); w.terminate(); e.data.err ? no(new Error(e.data.err)) : ok(e.data.ok); }; w.onerror = e => { w.terminate(); no(new Error(e.message || "อ่านไฟล์ไม่สำเร็จ")); }; w.postMessage({ kind, file }); });
async function upload(k, files) {
  busy = true; const kind = k === "unpaid" || k === "master" ? k : "sales", msg = [], bad = [];
  for (const f of files) {
    try {
      note(`กำลังอ่าน ${esc(f.name)}<div class="pbar"><i id="pb"></i></div>`); document.querySelector("dialog[open]")?.close();
      const r = await parse(kind, f, p => { const b = $("pb"); if (b) b.style.width = Math.round(p * 92) + "%"; });
      let id = kind;
      if (kind === "sales") {
        const m = r.meta; if (k === "db" && !m.full) throw new Error(`มีข้อมูลถึง ${dT(m.last)} ยังไม่ครบเดือน ให้ใช้ปุ่ม new_sales ระหว่างเดือน`);
        id = m.full ? "sales-" + m.ym : "sales-current";
      }
      await savePack(id, r);
      if (id.startsWith("sales-2") && packs["sales-current"]?.ym <= r.meta.ym) await delPack("sales-current");
      msg.push(kind === "sales" ? `new_sales ${ymT(r.meta.ym)} ${r.meta.full ? "เก็บในฐานข้อมูลแล้ว" : "ถึง " + dT(r.meta.last)}` : kind === "unpaid" ? `Unpaid Data ณ ${dT(r.meta.asof)}` : "Master_MOOC");
    } catch (e) { bad.push(f.name + ": " + (e.code === "invalid_argument" ? "บัญชีนี้ไม่มีสิทธิ์แก้ไขข้อมูล" : e.code === "quota_exceeded" ? "พื้นที่เก็บข้อมูลเต็ม ลบเดือนเก่าก่อน" : e.message || e)); }
  }
  busy = false; bad.length ? note(bad.map(esc).join("<br>"), true) : note(""); if (msg.length) toast("อัปเดตแล้ว: " + msg.join(", "));
}
document.querySelectorAll(".up").forEach(b => {
  b.onclick = () => b.dataset.up ? pick(b.dataset.up) : manager(b.dataset.db);
  b.ondragover = e => { e.preventDefault(); b.classList.add("drag"); }; b.ondragleave = () => b.classList.remove("drag");
  b.ondrop = e => { e.preventDefault(); b.classList.remove("drag"); const f = [...e.dataTransfer.files]; if (f.length && !busy) upload(b.dataset.up || (b.dataset.db === "sales" ? "db" : "master"), b.dataset.db === "sales" ? f : f.slice(0, 1)); };
});
let mgr = "";
function manager(k) {
  mgr = k; const ids = Object.keys(packs).filter(i => k === "sales" ? i.startsWith("sales-2") : i === "master").sort().reverse();
  $("dlgT").textContent = k === "sales" ? "ฐานข้อมูล new_sales ครบเดือน" : "ฐานข้อมูล Master_MOOC";
  $("dlgB").innerHTML = (ids.map(i => { const m = packs[i]; return `<div class="row"><div><b>${k === "sales" ? ymT(m.ym) : "Master_MOOC"}</b><small>${esc(m.file)} · ${fmt(m.rows)} ${k === "sales" ? "Circuit Connect" : "TEAM_CODE"}</small></div><button class="btn del" data-del="${esc(i)}">ลบ</button></div>`; }).join("") || `<p>ยังไม่มีไฟล์</p>`) + `<button class="btn pri" id="add">${k === "sales" ? "เพิ่มไฟล์ (เลือกได้หลายเดือน)" : ids.length ? "เปลี่ยนไฟล์" : "เพิ่มไฟล์"}</button>`;
  $("add").onclick = () => pick(k === "sales" ? "db" : "master", k === "sales");
  $("dlgB").querySelectorAll("[data-del]").forEach(b => b.onclick = async () => { if (!b.dataset.ok) { b.dataset.ok = 1; b.textContent = "ยืนยันลบ"; return; } b.disabled = true; try { await delPack(b.dataset.del); toast("ลบแล้ว"); } catch { toast("ลบไม่สำเร็จ"); b.disabled = false; } });
  if (!$("dlg").open) $("dlg").showModal();
}
document.querySelectorAll("[data-close]").forEach(b => b.onclick = () => b.closest("dialog").close());
document.querySelectorAll("dialog:not(#pin)").forEach(d => { d.onclick = e => { if (e.target === d) d.close(); }; d.onclose = () => { mgr = ""; document.body.append($("toast")); }; });

$("tgl").onclick = () => $("tgl").setAttribute("aria-expanded", $("tools").classList.toggle("open"));

/* ---------- circuits ---------- */
function build() {
  rows = []; if (!U) return; const thisYm = +iso(T).slice(0, 7).replace("-", "");
  for (let i = 0; i < U.a.length; i++) {
    const [ch, grp] = U.ch[U.h[i]].split("|"); if (grp !== "Direct Sales" || !FOCUS.includes(ch)) continue;
    const [code, name] = U.pt[U.p[i]].split("|"), B = [1, 2].map(b => { const due = U["d" + b][i], st = U["s" + b][i], x = due ? T - due : null;
      return { due, st, dpd: x, amt: U["b" + b][i], live: st === 1 && !!due && x <= 30 && +iso(due).slice(0, 7).replace("-", "") <= thisYm, over: st === 1 && !!due && x >= 1 && x <= 30, lost: st === 1 && !!due && x > 30 }; });
    rows.push({ a: U.a[i], c: U.c[i], prov: U.pv[U.v[i]], ch, code, name, m: U.m[i], B, live: !B[1].lost && (B[0].live || B[1].live), over: !B[1].lost && (B[0].over || B[1].over), nad: B[1].lost });
  }
  names();
}
/* One person can have several partner codes (moved between VAN and SSO, or got a new code), so staff are grouped by name.
   The list holds only people with Connect sales in the new_sales files of the months that still matter. */
let STAFF = null, staffSig = "", noSales = [];
const pkey = n => String(n || "").replace(/^(คุณ|นางสาว|น\.ส\.|นาง|นาย)\s*/, "").replace(/\s+/g, " ").trim(), codeName = new Map();
function names() { const at = new Map(); for (const r of rows) if (r.m >= (at.get(r.code) || 0)) { at.set(r.code, r.m); if (!codeName.has(r.code) || !codeName.get(r.code).sales) codeName.set(r.code, { name: r.name }); } for (const r of rows) r.pk = pkey(codeName.get(r.code).name); }
const salesId = ym => packs["sales-" + ym] ? "sales-" + ym : packs["sales-current"]?.ym === ym ? "sales-current" : "";
async function loadStaff() {
  const ms = actMonths(), ids = ms.map(salesId), sig = uv + "|" + ids.map(i => i && i + packs[i].v).join(); if (sig === staffSig) return; staffSig = sig;
  let got; try { got = await Promise.all(ids.map(i => i ? part(i, "pool") : null)); } catch { if (staffSig === sig) staffSig = ""; return toast("โหลดรายชื่อพนักงานไม่สำเร็จ"); } if (sig !== staffSig) return;
  const P = new Map(); noSales = ms.filter((m, i) => !got[i]?.s); codeName.clear();
  got.forEach((g, i) => (g?.s || []).forEach(([code, name, prov, ch]) => { if (!codeName.has(code)) codeName.set(code, { name, sales: 1 }); const k = pkey(codeName.get(code).name); let e = P.get(k); if (!e) P.set(k, e = { key: k, name: codeName.get(code).name, codes: new Set(), prov: new Set(), ch: new Set(), ms: new Set() }); e.codes.add(code); e.prov.add(prov); e.ch.add(ch); e.ms.add(ms[i]); }));
  names(); for (const r of rows) if (ms.includes(r.m)) { let e = P.get(r.pk); if (!e && noSales.length === ms.length) P.set(r.pk, e = { key: r.pk, name: r.name, codes: new Set(), prov: new Set([r.prov]), ch: new Set(), ms: new Set() }); if (e) { e.ch.add(r.ch); e.codes.add(r.code); } }
  STAFF = P; filters(); summary(); list();
}
const bucket = x => x <= 0 ? 0 : x <= 10 ? 1 : x <= 20 ? 2 : 3, stOf = r => fu[r.a]?.st || "ยังไม่โทร";
const scope = r => (!S.prov || r.prov === S.prov) && (!S.ch || r.ch === S.ch) && (!S.staff || r.pk === S.staff);
const owed = r => r.B.reduce((s, b) => s + (b.over ? b.amt : 0), 0);
const limitDay = r => { const l = r.B.filter(b => b.live).map(b => b.due + 30); return l.length ? Math.min(...l) : 0; };
const label = e => [...e.codes].join(", ") + " - " + e.name;
function staffList() { if (!STAFF) return []; const n = new Map(); for (const r of rows) if (r.over && (!S.prov || r.prov === S.prov) && (!S.ch || r.ch === S.ch)) n.set(r.pk, (n.get(r.pk) || 0) + 1); return [...STAFF.values()].filter(e => (!S.prov || e.prov.has(S.prov)) && (!S.ch || e.ch.has(S.ch))).map(e => ({ ...e, n: n.get(e.key) || 0 })).sort((a, b) => b.n - a.n || a.name.localeCompare(b.name, "th")); }

function filters() {
  const pv = [...new Set(rows.map(r => r.prov))].sort(); if (S.prov === null || (S.prov && !pv.includes(S.prov))) S.prov = pv.includes("SONGKHLA") ? "SONGKHLA" : "";
  $("fProv").innerHTML = `<option value="">ทุกจังหวัด</option>` + pv.map(p => `<option>${esc(p)}</option>`).join(""); $("fProv").value = S.prov; $("fCh").value = S.ch; $("sort").value = S.sort;
  if (STAFF && S.staff && !staffList().some(s => s.key === S.staff)) S.staff = ""; staffBox();
  const am = actMonths(); S.mo = S.mo.filter(m => am.includes(+m)); $("cMo").innerHTML = am.map(m => `<button data-v="${m}">${ymT(m)}<small>เกรด ${ymT(addYm(m, 4))}${m === nextRound() ? " <b>(งวดถัดไป)</b>" : ""}</small></button>`).join("");
  document.querySelectorAll(".ch[data-g] button").forEach(b => b.setAttribute("aria-pressed", S[b.parentNode.dataset.g].includes(b.dataset.v)));
}
function staffBox() { const s = staffList().find(x => x.key === S.staff); if (document.activeElement !== $("fStaff")) $("fStaff").value = s ? label(s) : ""; $("staffX").hidden = !s; }
let hi = -1; const lst = $("staffList");
function drawStaff() { const q = $("fStaff").value.trim().toLowerCase(), cur = staffList().find(x => x.key === S.staff), all = !q || (cur && q === label(cur).toLowerCase()); const l = staffList().filter(s => all || label(s).toLowerCase().includes(q)); lst.innerHTML = l.map((s, i) => `<li role="option" data-c="${esc(s.key)}" class="${i === hi ? "hi" : ""}"><span>${esc(label(s))}</span><small>${s.n ? "ค้าง " + s.n : ""}</small></li>`).join("") || `<li><small>${STAFF ? "ไม่พบชื่อนี้" : "กำลังโหลดรายชื่อ…"}</small></li>`; if (STAFF && noSales.length) lst.innerHTML += `<li><small style="white-space:normal">ยังไม่มีไฟล์ new_sales ${noSales.map(ymT).join(", ")} รายชื่อเดือนนี้จึงยังไม่ครบ</small></li>`; lst.hidden = false; $("fStaff").setAttribute("aria-expanded", "true"); }
const shut = () => { lst.hidden = true; hi = -1; $("fStaff").setAttribute("aria-expanded", "false"); };
const setStaff = c => { S.staff = c; shut(); $("fStaff").blur(); staffBox(); changed(); };
$("fStaff").onfocus = () => { $("fStaff").select(); drawStaff(); }; $("fStaff").oninput = () => { hi = -1; drawStaff(); }; $("fStaff").onblur = () => setTimeout(() => { shut(); staffBox(); }, 160);
$("fStaff").onkeydown = e => { const n = lst.querySelectorAll("[data-c]"); if (e.key === "ArrowDown" || e.key === "ArrowUp") { e.preventDefault(); hi = Math.max(0, Math.min(n.length - 1, hi + (e.key === "ArrowDown" ? 1 : -1))); drawStaff(); lst.children[hi]?.scrollIntoView({ block: "nearest" }); } else if (e.key === "Enter" && n.length) setStaff(n[Math.max(0, hi)].dataset.c); else if (e.key === "Escape") $("fStaff").blur(); };
lst.onpointerdown = e => { const l = e.target.closest("[data-c]"); if (l) { e.preventDefault(); if (e.pointerType === "mouse") setStaff(l.dataset.c); } }; lst.onclick = e => { const l = e.target.closest("[data-c]"); if (l && !lst.hidden) setStaff(l.dataset.c); };
$("staffX").onclick = () => setStaff("");
const changed = () => { shown = 40; keep(); filters(); summary(); list(); };
$("fProv").onchange = e => { S.prov = e.target.value; changed(); }; $("fCh").onchange = e => { S.ch = e.target.value; changed(); };
let qt; $("fQ").oninput = e => { clearTimeout(qt); qt = setTimeout(() => { S.q = e.target.value.trim().toLowerCase(); shown = 40; list(); }, 160); };
$("sort").onchange = e => { S.sort = e.target.value; keep(); list(); };
document.querySelectorAll(".ch[data-g]").forEach(c => c.onclick = e => { const b = e.target.closest("button"); if (!b) return; const k = c.dataset.g, v = b.dataset.v, g = S[k], i = g.indexOf(v); i < 0 ? g.push(v) : g.splice(i, 1); if (k === "mo" && g.length === 1) S.act = +g[0]; changed(); c.querySelector(`[data-v="${v}"]`)?.focus(); });
$("clear").onclick = () => { S.mo = []; S.bill = []; S.dpd = []; S.st = []; S.q = $("fQ").value = ""; changed(); };
$("more").onclick = () => { shown += 40; list(); };

const actMonths = () => [...new Set(rows.filter(r => r.live).map(r => r.m))].filter(Boolean).sort((a, b) => b - a);
const gradeOf = p => p <= 5 ? ["A+", "gA"] : p <= 10 ? ["B", "gB"] : p <= 20 ? ["D", "gD"] : ["E", "gE"];
let gSeq = 0;
/* one box per install month still in play (from Unpaid); the next grade round comes first and stands out */
function months(ov) {
  const ms = actMonths().reverse(), nx = nextRound(); ms.sort((a, b) => (b === nx) - (a === nx) || a - b);
  $("kMo").innerHTML = ms.map(m => { const l = ov.filter(r => r.m === m), on = S.mo.length === 1 && S.mo[0] === String(m); return `<button class="k mb1${m === nx ? " nxt" : ""}" data-m="${m}" aria-pressed="${on}"><span><i>ค้างเดือนติดตั้ง ${ymT(m)}</i>${m === nx ? "<em>งวดถัดไป</em>" : ""}</span><b class="n">${fmt(l.length)} <small>Circuit</small></b><p class="n">เกรด ${ymT(addYm(m, 4))} · ${fmt(l.reduce((s, r) => s + owed(r), 0), 2)} บาท</p></button>`; }).join("") || `<div class="k"><span>ค้างจ่ายตามเดือนติดตั้ง</span><b>–</b></div>`;
}
$("kMo").onclick = e => { const b = e.target.closest("[data-m]"); if (!b) return; const m = b.dataset.m; if (S.mo.length === 1 && S.mo[0] === m) S.mo = []; else { S.mo = [m]; S.act = +m; } changed(); $("kMo").querySelector(`[data-m="${m}"]`)?.focus(); };
async function summary() {
  const R = rows.filter(scope), ov = R.filter(r => r.over), u = " <small>Circuit</small>";
  $("kAll").innerHTML = U ? fmt(ov.length) + u : "–"; months(ov); $("kAmt").innerHTML = U ? fmt(ov.reduce((s, r) => s + owed(r), 0), 2) + " <small>บาท</small>" : "–";
  const seq = ++gSeq, ms = actMonths(); if (!ms.includes(S.act)) S.act = ms[0] || 0; const ym = S.act;
  const sel = ms.length ? `<select id="gM" aria-label="เดือนเกรด">${ms.map(m => `<option value="${m}" ${m === ym ? "selected" : ""}>เกรด ${ymT(addYm(m, 4))} (ACT ${ymT(m)})</option>`).join("")}</select>` : "";
  const draw = (g, c, h) => { if (seq !== gSeq) return; $("kGr").innerHTML = `<div class="top"><span>คาดการณ์ Grading</span>${sel}</div><div class="g ${c}"><i>${g}</i><div>${h}</div></div>`; if ($("gM")) $("gM").onchange = e => { S.act = +e.target.value; summary(); }; };
  if (!S.staff) return draw("?", "", `<b style="font-size:1.1rem">เลือกชื่อพนักงานขาย</b><p>เพื่อคำนวณเกรดรายคน</p><button class="btn" style="margin-top:6px" onclick="document.getElementById('fStaff').focus()">เลือกชื่อ</button>`);
  if (!ym) return draw("–", "", "<p>ไม่มีเดือนติดตั้งที่บิลยังอยู่ใน 30 DPD</p>");
  const id = salesId(ym), who = STAFF?.get(S.staff); if (!who) return draw("–", "", "<p>กำลังโหลดรายชื่อ…</p>");
  if (!id) return draw("–", "", `<p>ยังไม่มีไฟล์ new_sales ของ ${ymT(ym)} ในฐานข้อมูล</p>`);
  let P; try { P = await part(id, "pool"); } catch { return draw("–", "", "<p>โหลดยอดติดตั้งไม่สำเร็จ ลองเปิดหน้านี้ใหม่</p>"); }
  const cnt = P.n || P, n = [...who.codes].reduce((t, c) => t + (cnt[c] || 0), 0), mine = rows.filter(r => r.pk === S.staff && r.m === ym), nad = mine.filter(r => r.nad).length, due = mine.filter(r => r.B[1].over).length;
  /* staff marked "แจ้งว่าจ่ายแล้ว": still unpaid in the file, but taken as collected in the forecast */
  const said = r => stOf(r) === "แจ้งว่าจ่ายแล้ว", paid = mine.filter(r => (r.nad || r.B[1].over) && said(r)).length, nadLeft = mine.filter(r => r.nad && !said(r)).length, left = nad + due - paid;
  if (!n) return draw("–", "", `<p>ไม่มียอด Connect ใน ${ymT(ym)}${[...who.ms].some(m => m < ym) ? "" : "<br>ถ้าเป็นพนักงานใหม่เดือนนี้ = เกรด C"}</p>`);
  /* NAD = Bill2 past 30 DPD. "now" counts NAD only; the second grade adds Bill2 that is 1-30 days overdue, less the circuits staff marked "แจ้งว่าจ่ายแล้ว" */
  const pN = nad / n * 100, cap = l => Math.floor(n * l / 100 + 1e-9); let next = "";
  for (const [lim, nm] of [[20, "D"], [10, "B"], [5, "A+"]]) if (left / n * 100 > lim && nadLeft <= cap(lim)) { next = `ตามเก็บ Bill2 อีก ${left - cap(lim)} Circuit ได้เกรด ${nm}`; break; }
  const cell = (t, p, k) => { const [g, c] = gradeOf(p); return `<div class="g ${c}"><i>${g}</i><div><span>${t}</span><b class="n">${fmt(p, 1)}%</b><p class="n">${k} / ${n}<em> Circuit</em></p></div></div>`; };
  if (seq !== gSeq) return; $("kGr").innerHTML = `<div class="top"><span>คาดการณ์ Grading<small>NAD = Bill2 เกิน 30 DPD</small></span>${sel}</div><div class="g2">${cell("ตอนนี้", pN, nad)}${cell("ถ้า Bill2 <u>ค้างไม่จ่าย</u>" + (paid ? ` <u class="ok">(ถ้าตามสำเร็จจริง ${paid} บิล)</u>` : ""), left / n * 100, left)}</div>${next ? `<div class="nx">${next}</div>` : ""}`; $("gM").onchange = e => { S.act = +e.target.value; summary(); };
}

function match(r) {
  if (!r.live || !scope(r) || (S.mo.length && !S.mo.includes(String(r.m)))) return false;
  if (S.bill.length || S.dpd.length) { if (!r.B.some((b, i) => b.live && (!S.bill.length || S.bill.includes(String(i + 1))) && (!S.dpd.length || S.dpd.includes(String(bucket(b.dpd)))))) return false; }
  if (S.st.length && !S.st.includes(stOf(r))) return false;
  if (S.q) { const f = fu[r.a] || {}; if (![r.a, r.c, r.code, r.name, f.nm, f.tel].some(x => x && String(x).toLowerCase().includes(S.q))) return false; }
  return true;
}
const flag = (b, i) => { const [c, t] = b.st === 0 ? ["ok", "Closed"] : b.st === 2 || !b.due ? ["", "ยังไม่มีบิล"] : b.dpd <= 0 ? ["a", "ยังไม่เกินกำหนด"] : [b.dpd > 20 ? "b" : "w", b.dpd + " DPD"]; return `<span class="t ${c}">Bill${i + 1} ${t}</span>`; };
const billBox = (b, i) => { const h = `<b>Status Bill${i + 1}</b>`; if (!b.due) return `<div class="bl">${h}ยังไม่มีบิล</div>`; const d = `วันที่นัดชำระ ${dT(b.due)}<br>`; if (b.st !== 1) return `<div class="bl">${h}${d}<span style="color:var(--ok);font-weight:600">จ่ายแล้ว</span></div>`;
  return `<div class="bl ${b.dpd > 20 ? "hot" : b.dpd > 0 ? "warm" : ""}">${h}${d}ยังไม่จ่าย ${b.dpd > 0 ? `เกินมา ${b.dpd} วัน` : b.dpd === 0 ? "ครบกำหนดวันนี้" : `อีก ${-b.dpd} วันครบกำหนด`}<br><span class="am n">${fmt(b.amt, 2)} บาท</span></div>`; };
const isoT = s => s ? s.split("-").reverse().join("/") : "";
function card(r) {
  const f = fu[r.a], st = stOf(r); return `<article class="c" data-a="${esc(r.a)}"><div class="tg">${flag(r.B[0], 0)}${flag(r.B[1], 1)}<span class="t ${STC[st]}">${esc(st)}</span></div>
  <div class="cg"><div class="id"><div class="cal"><span>เดือนติดตั้ง</span><b>${r.m ? TM[r.m % 100 - 1] : "–"}</b><small>${r.m ? Math.floor(r.m / 100) : ""}</small></div><div><h3 class="n">${esc(r.c)}</h3><div class="as n">Asset ${esc(r.a)}</div><div class="pn">${esc(r.name)}</div>${r.m ? `<div class="pn">มีผลกับเกรด ${ymT(addYm(r.m, 4))}</div>` : ""}</div></div>${billBox(r.B[0], 0)}${billBox(r.B[1], 1)}<div class="go"><button class="btn pri" data-e>บันทึกการติดตาม</button></div></div>
  ${f ? `<div class="fu">${f.nx ? `<span>นัดชำระใหม่ <b>${esc(isoT(f.nx))}</b></span>` : ""}${f.nm ? `<span>ลูกค้า <b>${esc(f.nm)}</b></span>` : ""}${f.tel ? `<span>โทร <b>${esc(f.tel)}</b></span>` : ""}${f.nt ? `<span>${esc(f.nt)}</span>` : ""}<span>บันทึกล่าสุด ${new Date(f.at).toLocaleString("en-GB", { day: "2-digit", month: "2-digit", year: "numeric", hour: "2-digit", minute: "2-digit" })}</span><button class="rm" data-rm>ลบบันทึก</button></div>` : ""}<div data-f></div></article>`;
}
function list() {
  const L = $("list"), n = S.mo.length + S.bill.length + S.dpd.length + S.st.length + (S.q ? 1 : 0); $("clear").hidden = !n;
  if (!U) { $("cnt").textContent = "รายการ Circuit"; $("more").hidden = true; L.innerHTML = loadErr ? `<div class="empty">โหลดข้อมูลไม่สำเร็จ ลองเปิดหน้านี้ใหม่อีกครั้ง</div>` : store && !packs.unpaid && packs.ready ? `<div class="empty">ยังไม่มีข้อมูล เริ่มจากอัปโหลดไฟล์ Unpaid Data<br><button class="btn pri" id="e1">เลือกไฟล์</button></div>` : `<div class="empty">กำลังโหลดข้อมูล…</div>`; if ($("e1")) $("e1").onclick = () => pick("unpaid"); return; }
  const m = rows.filter(match), mx = r => Math.max(...r.B.filter(b => b.live).map(b => b.dpd));
  m.sort(S.sort === "amt" ? (a, b) => owed(b) - owed(a) : S.sort === "nx" ? (a, b) => (fu[a.a]?.nx || "9999").localeCompare(fu[b.a]?.nx || "9999") || mx(b) - mx(a) : (a, b) => mx(b) - mx(a));
  if (openA && !m.slice(0, shown).some(r => r.a === openA)) { const i = m.findIndex(r => r.a === openA); if (i >= 0) shown = i + 1; else { const r = rows.find(x => x.a === openA); if (r) m.unshift(r); } }
  $("cnt").textContent = `รายการ Circuit ${fmt(m.length)}`; const keepForm = L.querySelector("form"), had = keepForm && keepForm.contains(document.activeElement) ? document.activeElement : null;
  L.innerHTML = m.slice(0, shown).map(card).join("") || `<div class="empty">ไม่พบ Circuit ตามตัวกรองนี้</div>`; $("more").hidden = m.length <= shown;
  if (openA) { const c = L.querySelector(`[data-a="${openA}"] [data-f]`); if (c) { if (keepForm && keepForm.dataset.a === openA) { c.append(keepForm); had?.focus(); } else form(openA, c); } }
}
$("list").onclick = async e => {
  const x = e.target.closest("[data-rm]");
  if (x) { if (!x.dataset.ok) { x.dataset.ok = 1; x.textContent = "ยืนยันลบบันทึกนี้"; return; } const id = x.closest("[data-a]").dataset.a; x.disabled = true;
    try { await store.del("fu/" + id); delete fu[id]; if (S.staff) summary(); if (openA === id) { $("list").querySelector("form")?.remove(); openA = draft = null; } list(); toast("ลบบันทึกแล้ว"); } catch (er) { x.disabled = false; toast(er.code === "invalid_argument" ? "บัญชีนี้ดูได้อย่างเดียว ลบไม่ได้" : "ลบไม่สำเร็จ ลองอีกครั้ง"); } return; }
  if (!e.target.closest("[data-e]")) return; const c = e.target.closest("[data-a]"), a = c.dataset.a, same = openA === a; $("list").querySelector("form")?.remove(); openA = same ? null : a; draft = null; if (!same) { form(a, c.querySelector("[data-f]")); c.querySelector("form select").focus(); } };
function form(a, box) {
  const r = rows.find(x => x.a === a), f = { ...(fu[a] || {}), ...(draft || {}) }, lim = limitDay(r), F = document.createElement("form"); F.dataset.a = a; F.noValidate = true;
  F.innerHTML = `<div class="f"><label for="q1">สถานะติดตาม</label><select id="q1" name="st">${ST.map(s => `<option ${s === (f.st || "ยังไม่โทร") ? "selected" : ""}>${s}</option>`).join("")}</select><small id="q1n">เพื่อโทรติดตามอีกครั้ง</small></div>
  <div class="f"><label for="q2">วันที่นัดชำระใหม่</label><input id="q2" name="nx" type="date" min="${iso(T)}" max="${iso(Math.max(lim, T))}" value="${esc(f.nx || "")}"><small>ห้ามเกิน ${dT(lim)} (ครบ 30 DPD)</small></div>
  <div class="f"><label for="q3">ชื่อลูกค้า</label><input id="q3" name="nm" maxlength="120" value="${esc(f.nm || "")}" autocomplete="off"></div><div class="f"><label for="q4">เบอร์โทรลูกค้า</label><input id="q4" name="tel" type="tel" maxlength="30" value="${esc(f.tel || "")}" autocomplete="off"></div>
  <div class="f" style="grid-column:1/-1"><label for="q5">บันทึกการโทร</label><textarea id="q5" name="nt" rows="2" maxlength="1000">${esc(f.nt || "")}</textarea></div><div class="full"><button class="btn pri">บันทึก</button><button class="btn" type="button" data-x>ยกเลิก</button><span class="er" role="alert"></span></div>`;
  const E = F.elements, sync = () => { E.nx.disabled = E.st.value !== "โทรแล้ว/นัดจ่าย"; F.querySelector("#q1n").hidden = !["โทรแล้ว/นัดจ่าย", "โทรแล้ว/ติดต่อไม่ได้"].includes(E.st.value); }; sync(); E.st.onchange = sync;
  F.oninput = () => { draft = Object.fromEntries(new FormData(F)); }; F.querySelector("[data-x]").onclick = () => { openA = draft = null; F.remove(); list(); };
  F.onsubmit = async e => { e.preventDefault(); const er = F.querySelector(".er"), nx = E.nx.disabled ? "" : E.nx.value; er.textContent = "";
    if (E.st.value === "โทรแล้ว/นัดจ่าย") { if (!nx) return er.textContent = "ใส่วันที่นัดชำระใหม่ก่อนบันทึก"; if (nx !== fu[a]?.nx && (nx < iso(T) || nx > iso(Math.max(lim, T)))) return er.textContent = `เลือกวันระหว่าง ${dT(T)} ถึง ${dT(Math.max(lim, T))}`; }
    const d = { m: r.m, c: r.c, code: r.code, sn: r.name, prov: r.prov, st: E.st.value, nx, nm: E.nm.value.trim(), tel: E.tel.value.trim(), nt: E.nt.value.trim(), at: Date.now() }, b = F.querySelector(".pri"); b.disabled = true;
    try { await store.set("fu/" + a, d); fu[a] = d; openA = draft = null; F.remove(); if (S.staff) summary(); list(); toast("บันทึกแล้ว"); } catch (x) { b.disabled = false; er.textContent = x.code === "invalid_argument" ? "บัญชีนี้ดูได้อย่างเดียว บันทึกไม่ได้" : "บันทึกไม่สำเร็จ ลองอีกครั้ง"; } };
  box.append(F);
}

/* ---------- copy summary ---------- */
const CP = { van: [["VAN", "Direct Sales Van"]], sso: [["SSO", "Sale Social Officer"]], both: [["VAN", "Direct Sales Van"], ["SSO", "Sale Social Officer"]] };
/* the next grade round: the earliest install month still in play whose grade month (ACT + 4) is after this month */
const nextRound = () => { const now = +iso(T).slice(0, 7).replace("-", ""), ms = actMonths(); return ms.filter(m => addYm(m, 4) > now).at(-1) || ms[0] || 0; };
const roundT = m => `งวดเกรด ${ymT(addYm(m, 4))} (ติดตั้ง ${ymT(m)})`;
function summaryText(k) {
  const act = nextRound();
  const amt = l => fmt(l.reduce((s, r) => s + owed(r), 0), 2), cnt = (l, s) => l.filter(r => stOf(r) === s).length;
  const sec = ([tag, ch]) => { const R = rows.filter(r => r.ch === ch && r.over && r.m === act && (!S.prov || r.prov === S.prov)), by = new Map(), off = []; R.forEach(r => { if (STAFF && !STAFF.has(r.pk)) return off.push(r); if (!by.has(r.pk)) by.set(r.pk, []); by.get(r.pk).push(r); });
    return [`[${tag}] ${ch}`, `รวม ${R.length} Circuit ยอดค้าง ${amt(R)} บาท`, ...[...by.values()].sort((a, b) => b.length - a.length).map((l, i) => `\n${i + 1}. ${STAFF?.get(l[0].pk)?.name || l[0].name}\n- Account ที่มีบิลค้างเกินกำหนด: ${l.length}\n- ยอดค้างรวม: ${amt(l)} บาท\n- โทรแล้ว/นัดจ่าย (ต้องโทรตามอีกรอบ): ${cnt(l, "โทรแล้ว/นัดจ่าย")} เคส\n- แจ้งว่าจ่ายแล้ว: ${cnt(l, "แจ้งว่าจ่ายแล้ว")} เคส\n- ยังไม่โทร: ${cnt(l, "ยังไม่โทร")} เคส`), ...(off.length ? [`\nพนักงานที่ไม่มียอดขายในเดือนที่มีผลแล้ว: ${off.length} Circuit ยอด ${amt(off)} บาท`] : [])].join("\n"); };
  return [`สรุปการติดตาม NAD - ${S.prov || "ทุกจังหวัด"}`, roundT(act), `วันที่ ${dT(T)} (Unpaid Data ณ ${dT(U.asof)})`, "", CP[k].map(sec).join("\n\n--------------------\n\n")].join("\n");
}
const cpMenu = on => { $("cpm").hidden = !on; $("copy").setAttribute("aria-expanded", on); };
$("copy").onclick = () => { if (!U) return toast("ยังไม่มีข้อมูล Unpaid"); if (!nextRound()) return toast("ไม่มีเดือนติดตั้งที่บิลยังอยู่ใน 30 DPD"); $("cpr").textContent = roundT(nextRound()); cpMenu($("cpm").hidden); if (!$("cpm").hidden) $("cpm").querySelector("button").focus(); };
document.addEventListener("click", e => { if (!e.target.closest(".cpw")) cpMenu(false); });
document.querySelector(".cpw").onkeydown = e => { if (e.key === "Escape") { cpMenu(false); $("copy").focus(); } };
$("cpm").onclick = async e => {
  const b = e.target.closest("[data-k]"); if (!b) return; cpMenu(false); const t = summaryText(b.dataset.k);
  try { await navigator.clipboard.writeText(t); toast(`คัดลอกสรุป ${b.dataset.n} ไปยังคลิปบอร์ดแล้ว`); } catch { $("dlgT").textContent = "สรุปการติดตาม NAD"; $("dlgB").innerHTML = `<p>คัดลอกอัตโนมัติไม่ได้ เลือกข้อความด้านล่างแล้วคัดลอก</p><textarea readonly></textarea>`; const x = $("dlgB").lastChild; x.value = t; $("dlg").showModal(); x.select(); }
};

/* ---------- maps ---------- */
const RG = { North: "ภาคเหนือ", Northeast1: "อีสาน 1", Northeast2: "อีสาน 2", East: "ภาคตะวันออก", "Central-West": "กลาง-ตะวันตก", BMA: "กทม.และปริมณฑล", South: "ภาคใต้" };
const M = { mode: "", path: [], ch: "ds", mo: { nad: "", pro: "" }, facts: null, geo: {}, seq: 0 }; let MA = null, locate = null;
async function geo(f) { return M.geo[f] ||= fetch("geo/" + f + ".json").then(r => { if (!r.ok) throw new Error("โหลดแผนที่ไม่สำเร็จ"); return r.json(); }).catch(e => { delete M.geo[f]; throw e; }); }
async function loadMaster() {
  const m = await part("master", "main"); if (!m) throw new Error("ยังไม่มีไฟล์ Master_MOOC ในฐานข้อมูล"); if (MA === m) return; MA = m; const N = s => s.replace(/\s/g, ""), byD = {}, byP = {}, en = {}, memo = new Map();
  for (const p in m.prov) { byP[N(m.prov[p][0])] = p; en[m.prov[p][1].toUpperCase()] = p; } for (const c in m.area) byD[c.slice(0, 2) + N(m.area[c][0])] = c.slice(0, 4);
  MA.en = en; locate = t => { if (memo.has(t)) return memo.get(t); let v = ""; if (t[0] === "~") { const [p, d] = N(t.slice(1)).split("_"), pc = byP[p]; if (pc) v = byD[pc + d] || pc; } else v = m.team[t] || ""; memo.set(t, v); return v; };
}
const nameOf = c => !c ? "ประเทศไทย" : RG[c] || (c.length === 2 ? MA.prov[c]?.[0] : MA.area[c]?.[c.length === 4 ? 0 : 1] || MA.areaD?.[c]) || M.names?.[c] || c;
const chOk = s => { const [c, g] = s.split("|"); return M.ch === "all" || (M.ch === "ds" ? g === "Direct Sales" : FOCUS.includes(c)); };
/* every fact is added at each level: country "", region, province, district, sub-district */
const keys = c => { if (!c) return [""]; const p = c.slice(0, 2), k = ["", MA.prov[p]?.[2] || "?", p]; if (c.length >= 4) k.push(c.slice(0, 4)); if (c.length === 6) k.push(c); return k; };
/* maps combine the regular updates (Unpaid, in-month new_sales) with the database (complete new_sales months, Master_MOOC).
   The in-month file is left out once the same month is in the database, so nothing is counted twice. */
const mapSales = () => { const d = Object.keys(packs).filter(i => i.startsWith("sales-2")).sort(), c = packs["sales-current"]; return c && !packs["sales-" + c.ym] ? [...d, "sales-current"] : d; };
const mapText = () => { const d = mapSales().filter(i => i !== "sales-current").map(i => packs[i].ym), c = mapSales().includes("sales-current") && packs["sales-current"];
  const a = [M.mode === "nad" && packs.unpaid && `Unpaid ณ ${dT(packs.unpaid.asof)}`, c && `new_sales ${ymT(c.ym)} (ถึง ${dT(c.last)})`].filter(Boolean), b = [d.length && `new_sales ${d.length > 1 ? ymT(d[0]) + " - " : ""}${ymT(d.at(-1))}`, packs.master && "Master_MOOC"].filter(Boolean);
  return "ที่มา: " + [a.length && "อัปเดตประจำ " + a.join(", "), b.length && "ฐานข้อมูล " + b.join(", ")].filter(Boolean).join(" + "); };
async function facts() {
  await loadMaster(); MA.areaD ||= Object.fromEntries(Object.entries(MA.area).map(([c, a]) => [c.slice(0, 4), a[0]])); const A = new Map(), get = k => { let e = A.get(k); if (!e) A.set(k, e = { n: 0, nad: 0, sd: 0, cd: 0, s: 0, z: 0, pr: new Map() }); return e; };
  const ids = mapSales();
  if (M.mode === "nad") {
    if (!U) throw new Error("ยังไม่มีไฟล์ Unpaid Data"); const at = new Map(), ms = [...new Set(U.m)];
    for (const mp of await pool(ids.filter(i => ms.includes(packs[i].ym)).map(i => () => part(i, "map")), 3)) mp.a.forEach((x, i) => at.set(x, mp.tm[mp.at[i]]));
    let fine = 0, tot = 0; for (let i = 0; i < U.a.length; i++) {
      if (!chOk(U.ch[U.h[i]]) || (M.mo.nad && U.m[i] !== +M.mo.nad)) continue; tot++; let c = locate(at.get(U.a[i]) || "~") || MA.en[U.sp[U.s[i]]] || ""; if (c.length > 2) fine++;
      let nad = 0, sd = 0, cd = 0; for (const b of [1, 2]) if (U["s" + b][i] === 1 && U["d" + b][i]) { const x = T - U["d" + b][i]; if (x > 0) { sd += x; cd++; if (b === 2 && x > 30) nad = 1; } }
      for (const k of keys(c)) { const e = get(k); e.n++; e.nad += nad; e.sd += sd; e.cd += cd; }
    }
    M.cover = fine < tot * .97 ? `ระบุอำเภอ/ตำบลได้ ${fmt(fine)} จาก ${fmt(tot)} Circuit เพิ่ม new_sales ของเดือนที่ขาดเพื่อให้ครบ` : "";
  } else {
    const use = ids.filter(i => !M.mo.pro || packs[i].ym === +M.mo.pro); if (!use.length) throw new Error("ยังไม่มีไฟล์ new_sales"); M.cover = "";
    for (const mp of await pool(use.map(i => () => part(i, "map")), 3)) { const g = mp.g, ok = mp.ch.map(chOk), lc = mp.tm.map(t => keys(locate(t))); for (let i = 0; i < g.t.length; i++) if (ok[g.c[i]]) { const [pc, pd] = mp.pr[g.p[i]]; for (const k of lc[g.t[i]]) { const e = get(k); e.n += g.n[i]; e.s += g.s[i]; e.z += g.z[i]; let q = e.pr.get(pc); if (!q) e.pr.set(pc, q = { d: pd, n: 0 }); q.n += g.n[i]; } } }
  }
  return A;
}
async function openMap(mode) {
  M.mode = mode; M.path = []; M.home = mode === "nad"; $("mT").textContent = mode === "nad" ? "Where NAD?" : "โปรไหน ขายดีที่ไหน?";
  const ms = mode === "nad" ? [...new Set(U ? U.m : [])].filter(Boolean) : [...new Set(mapSales().map(i => packs[i].ym))]; ms.sort((a, b) => b - a); if (M.mo[mode] && !ms.includes(+M.mo[mode])) M.mo[mode] = "";
  $("mMo").innerHTML = `<option value="">${mode === "nad" ? "ทุกเดือนติดตั้ง" : "ทุกเดือน"}</option>` + ms.map(m => `<option value="${m}">${mode === "nad" ? "ACT " : ""}${ymT(m)}</option>`).join(""); $("mMo").value = M.mo[mode]; $("mCh").value = M.ch;
  if (!$("mdl").open) $("mdl").showModal(); await refresh();
}
async function refresh() { const s = ++M.seq; M.facts = null; $("map").innerHTML = ""; $("lg").innerHTML = ""; $("cr").innerHTML = ""; $("pn").innerHTML = "<p>กำลังคำนวณข้อมูลพื้นที่…</p>"; try { const f = await facts(); if (s !== M.seq) return; M.facts = f; if (M.home) { M.home = false; const pv = Object.entries(MA.prov).find(([, p]) => p[1].toUpperCase() === S.prov)?.[0]; if (pv && f.get(pv)?.n) M.path = [MA.prov[pv][2], pv]; } await drawMap(); } catch (e) { if (s === M.seq) $("pn").innerHTML = `<div class="wn">${esc(e.message || "โหลดข้อมูลไม่สำเร็จ")}</div>`; } }
$("mNad").onclick = () => openMap("nad"); $("mPro").onclick = () => openMap("pro"); $("mCh").onchange = e => { M.ch = e.target.value; refresh(); }; $("mMo").onchange = e => { M.mo[M.mode] = e.target.value; refresh(); };
const NB = [["#fde3cf", "0-5%"], ["#f9bd92", "6-10%"], ["#ef8a57", "11-20%"], ["#d1502c", "21-30%"], ["#8f2413", ">30%"]], PR = ["#c9e3fc", "#0b3f86"], mix = t => "#" + [0, 1, 2].map(i => { const a = parseInt(PR[0].substr(1 + i * 2, 2), 16), b = parseInt(PR[1].substr(1 + i * 2, 2), 16); return Math.round(a + (b - a) * t).toString(16).padStart(2, "0"); }).join("");
const pctN = e => e && e.n ? e.nad / e.n * 100 : 0, avgD = e => e && e.cd ? e.sd / e.cd : 0, avgP = e => e && e.z ? e.s / e.z : 0;
const childKeys = async () => { const c = M.path.at(-1) || "", L = M.path.length; if (!L) return (await geo("thailand")).filter(x => x.k === "r"); if (L === 1) return (await geo("thailand")).filter(x => x.k === "p" && x.up === c); const g = await geo("p" + M.path[1]); M.names = { ...M.names, ...Object.fromEntries(g.map(x => [x.id, x.n])) }; return L === 2 ? g.filter(x => x.k === "d") : g.filter(x => x.k === "t" && x.up === M.path[2]); };
let shapes = [];
async function drawMap() {
  const s = M.seq, sig = M.path.join(); const sh = await childKeys(); if (s !== M.seq || sig !== M.path.join()) return; shapes = sh; M.names = { ...M.names, ...Object.fromEntries(sh.filter(x => x.n).map(x => [x.id, x.n])) };
  const F = M.facts, sel = M.path[3], b = sh.reduce((a, x) => [Math.min(a[0], x.b[0]), Math.min(a[1], x.b[1]), Math.max(a[2], x.b[2]), Math.max(a[3], x.b[3])], [1e9, 1e9, -1e9, -1e9]), pad = Math.max(b[2] - b[0], b[3] - b[1]) * .03, vb = [b[0] - pad, b[1] - pad, b[2] - b[0] + pad * 2, b[3] - b[1] + pad * 2];
  const vals = sh.map(x => F.get(x.id)).filter(e => e && e.z >= 5).map(avgP), lo = Math.min(...vals), hi2 = Math.max(...vals);
  const col = e => { if (!e || !e.n) return ["", 0]; if (M.mode === "nad") { const p = pctN(e), i = p <= 5 ? 0 : p <= 10 ? 1 : p <= 20 ? 2 : p <= 30 ? 3 : 4; return [NB[i][0], i > 2]; } if (!e.z) return ["", 0]; const t = hi2 > lo ? Math.max(0, Math.min(1, (avgP(e) - lo) / (hi2 - lo))) : .5; return [mix(t), t > .45]; };
  const svg = $("map"); svg.setAttribute("viewBox", vb.join(" ")); const R = svg.getBoundingClientRect(), k = Math.max(vb[2] / (R.width || 600), vb[3] / (R.height || 500));
  let lab = ""; const placed = []; const body = sh.map(x => { const e = F.get(x.id), [c, dk] = col(e), few = e && e.n > 0 && e.n < 5, nm = nameOf(x.id), w = (x.b[2] - x.b[0]) / k, h = (x.b[3] - x.b[1]) / k;
    if (e && e.n) { const v = M.mode === "nad" ? fmt(avgD(e)) : "฿" + fmt(avgP(e)), full = w > nm.length * 6.4 + 6 && h > 40, lw = full ? Math.max(nm.length * 6.6, 34) : v.length * 8, lh = full ? 32 : 16, bx = [x.c[0] / k - lw / 2, x.c[1] / k - lh / 2, x.c[0] / k + lw / 2, x.c[1] / k + lh / 2]; if ((full || (w > 20 && h > 15)) && !placed.some(q => bx[0] < q[2] && bx[2] > q[0] && bx[1] < q[3] && bx[3] > q[1])) { placed.push(bx); const ft = few ? 0 : dk, st = `fill="${ft ? "#fff" : "#10223a"}" stroke="${ft ? "rgba(30,10,5,.35)" : "rgba(255,255,255,.75)"}" stroke-width="${2.4 * k}"`; lab += full ? `<text x="${x.c[0]}" y="${x.c[1] - 3 * k}" font-size="${12 * k}" ${st}>${esc(nm)}</text><text x="${x.c[0]}" y="${x.c[1] + 13 * k}" font-size="${14 * k}" style="font-weight:700" ${st}>${v}</text>` : `<text x="${x.c[0]}" y="${x.c[1] + 4 * k}" font-size="${13 * k}" style="font-weight:600" ${st}>${v}</text>`; } }
    return `<path d="${x.d}" data-id="${esc(x.id)}" tabindex="0" role="button" aria-label="${esc(nm)}" class="${few ? "few " : ""}${e && e.n ? "" : "nd "}${sel === x.id ? "on" : ""}"${c ? ` style="fill:${c}"` : ""}/>`; }).join("");
  svg.innerHTML = body + lab; if (sel) { const o = svg.querySelector(".on"); if (o) o.parentNode.insertBefore(o, svg.querySelector("text")); }
  const pv = Object.entries(MA.prov).find(([, p]) => p[1].toUpperCase() === S.prov)?.[0], hop = pv && M.path[1] !== pv ? `<button class="go" data-hop="${pv}">ไปที่${esc(MA.prov[pv][0])}</button>` : "";
  $("cr").innerHTML = ["", ...M.path].map((c, i) => `${i ? "›" : ""}<button data-l="${i}">${esc(nameOf(c))}</button>`).join("") + hop;
  $("lg").innerHTML = (M.mode === "nad" ? `<span>สี = %NAD (Bill2 เกิน 30 DPD)</span>${NB.map(x => `<span><i style="background:${x[0]}"></i>${x[1]}</span>`).join("")}<span>ตัวเลข = DPD เฉลี่ย Bill1 และ Bill2 (วัน) · สีจาง = น้อยกว่า 5 Circuit</span>` : vals.length ? `<span>รายได้เฉลี่ยต่อการขาย</span><span>฿${fmt(lo)}</span><span class="rp" style="background:linear-gradient(90deg,${PR})"></span><span>฿${fmt(hi2)}</span><span>สีจาง = น้อยกว่า 5 Circuit</span>` : "") + `<span><i class="nd"></i>${M.mode === "nad" ? "ไม่มี Circuit ใน Unpaid" : "ไม่มียอดขาย"}</span><span>มีข้อมูล ${sh.filter(x => F.get(x.id)?.n).length} จาก ${sh.length} พื้นที่</span><span>${mapText()}</span>`;
  panel();
}
function panel() {
  const c = M.path.at(-1) || "", e = M.facts.get(c), nad = M.mode === "nad"; let h = `<h3>${esc(nameOf(c))}</h3>`; if (M.cover) h += `<div class="wn">${M.cover}</div>`;
  if (!e || !e.n) h += `<p>ไม่มีข้อมูลในพื้นที่นี้${nad ? " (Unpaid Data เป็นข้อมูลภาคใต้)" : ""}</p>`;
  else if (nad) h += `<div class="m3"><div><span>%NAD (Bill2 เกิน 30 DPD)</span><b class="n">${fmt(pctN(e), 1)}%</b></div><div><span>DPD เฉลี่ย</span><b class="n">${fmt(avgD(e))} วัน</b></div><div><span>Circuit NAD / ทั้งหมด</span><b class="n">${fmt(e.nad)} / ${fmt(e.n)}</b></div></div>`;
  else { const l = [...e.pr].sort((a, b) => b[1].n - a[1].n), N = M.all ? l.length : 8, mx = l[0][1].n; h += `<div class="m3" style="grid-template-columns:1fr 1fr"><div><span>รายได้เฉลี่ยต่อการขาย</span><b class="n">฿${fmt(avgP(e))}</b></div><div><span>ยอดขาย (Connect)</span><b class="n">${fmt(e.n)} Circuit</b></div></div><div><h4>โปรขายดี</h4>${l.slice(0, N).map(([k, q]) => `<div class="ar" style="cursor:default"><span>${esc(q.d || k)}</span><em class="n">${fmt(q.n / e.n * 100, 1)}%</em><small>${esc(k)}</small><small class="n">${fmt(q.n)}</small><span class="bb"><i style="width:${q.n / mx * 100}%"></i></span></div>`).join("")}${l.length > 8 ? `<button class="btn" id="pAll" style="margin-top:8px">${M.all ? "ย่อ" : `ดูทั้งหมด ${l.length} โปร`}</button>` : ""}</div>`; }
  { const up = M.path.length === 4 ? M.path[2] : c, L = up.length === 4 ? 6 : up.length === 2 ? 4 : up ? 2 : 0, ks = [...M.facts].filter(([k, x]) => x.n && (L === 0 ? RG[k] : L === 2 ? k.length === 2 && MA.prov[k][2] === up : k.length === L && k.startsWith(up))).sort((a, b) => nad ? pctN(b[1]) - pctN(a[1]) || b[1].n - a[1].n : avgP(b[1]) - avgP(a[1])), mx = Math.max(1, ...ks.map(([, x]) => nad ? pctN(x) : avgP(x))), sm = ks.filter(([, x]) => x.n < 5); const ord = [...ks.filter(([, x]) => x.n >= 5), ...sm];
    if (ord.length) h += `<div><h4>${{ 0: "แยกตามภาค", 2: "แยกตามจังหวัด", 4: "แยกตามอำเภอ", 6: "แยกตามตำบล" }[L]}</h4>${ord.map(([k, x]) => `<button class="ar" data-go="${esc(k)}"${k === c ? ' style="background:var(--asoft)"' : ""}><span>${esc(nameOf(k))}</span><em class="n">${nad ? fmt(pctN(x), 1) + "%" : "฿" + fmt(avgP(x))}</em><small>${fmt(x.n)} Circuit</small><small class="n">${nad ? "DPD เฉลี่ย " + fmt(avgD(x)) : ""}</small><span class="bb"><i style="width:${(nad ? pctN(x) : avgP(x)) / mx * 100}%;${nad ? "background:#d1502c" : ""}"></i></span></button>`).join("")}</div>`; }
  $("pn").innerHTML = h; $("pn").scrollTop = 0; if ($("pAll")) $("pAll").onclick = () => { M.all = !M.all; panel(); };
}
const goTo = id => { M.path = RG[id] ? [id] : id.length === 2 ? [MA.prov[id][2], id] : id.length === 4 ? [...M.path.slice(0, 2), id] : [...M.path.slice(0, 3), id]; $("tip").hidden = true; drawMap().catch(e => toast(e.message)); };
$("map").onclick = e => { const p = e.target.closest("[data-id]"); if (p) goTo(p.dataset.id); }; $("map").onkeydown = e => { if ((e.key === "Enter" || e.key === " ") && e.target.dataset.id) { e.preventDefault(); goTo(e.target.dataset.id); } };
$("pn").onclick = e => { const b = e.target.closest("[data-go]"); if (b) goTo(b.dataset.go); }; $("cr").onclick = e => { const b = e.target.closest("button"); if (!b) return; if (b.dataset.hop) return goTo(b.dataset.hop); M.path = M.path.slice(0, +b.dataset.l); drawMap().catch(x => toast(x.message)); };
$("map").onpointermove = e => { const p = e.pointerType === "mouse" && e.target.closest("[data-id]"), t = $("tip"); if (!p || !M.facts) return t.hidden = true; const x = M.facts.get(p.dataset.id), R = $("map").parentNode.getBoundingClientRect(); t.innerHTML = `<b>${esc(nameOf(p.dataset.id))}</b><br>` + (!x || !x.n ? "ไม่มีข้อมูล" : M.mode === "nad" ? `%NAD ${fmt(pctN(x), 1)}% (${fmt(x.nad)}/${fmt(x.n)})<br>DPD เฉลี่ย ${fmt(avgD(x))} วัน` : `เฉลี่ย ฿${fmt(avgP(x))}<br>${fmt(x.n)} Circuit`); t.hidden = false; t.style.left = Math.min(e.clientX - R.left + 14, R.width - t.offsetWidth - 6) + "px"; t.style.top = Math.max(4, e.clientY - R.top - t.offsetHeight - 10) + "px"; }; $("map").onpointerleave = () => { $("tip").hidden = true; };
let rz; addEventListener("resize", () => { clearTimeout(rz); rz = setTimeout(() => { if ($("mdl").open && M.facts) drawMap().catch(() => {}); }, 200); });

/* ---------- start ---------- */
function head() {
  const u = packs.unpaid, c = packs["sales-current"], d = Object.keys(packs).filter(i => i.startsWith("sales-2")).sort(), m = packs.master;
  $("asof").textContent = u ? `วันนี้ ${dT(T)} · Unpaid Data ณ ${dT(u.asof)}` + (store.shared ? "" : " · เก็บในเบราว์เซอร์นี้เท่านั้น") : "ยังไม่มีข้อมูล Unpaid Data";
  $("uUnpaid").textContent = u ? "ณ " + dT(u.asof) : "ยังไม่มีไฟล์"; $("uCur").textContent = c ? `${ymT(c.ym)} ถึง ${dT(c.last)}` : "ยังไม่มีไฟล์"; $("uDb").textContent = d.length ? `${d.length} เดือน ถึง ${ymT(packs[d.at(-1)].ym)}` : "ยังไม่มีไฟล์"; $("uMaster").textContent = m ? `${fmt(m.rows)} TEAM_CODE` : "ยังไม่มีไฟล์"; if (mgr && $("dlg").open) manager(mgr);
}
function watchFu() { const ms = actMonths(), k = ms.join(); if (k === visMonths) return; visMonths = k; unFu.forEach(f => f()); fu = {}; const by = {}; unFu = (store.shared ? ms : [0]).map(m => store.watch("fu", m, o => { by[m] = o; fu = Object.assign({}, ...Object.values(by)); if (S.staff) summary(); list(); }, () => toast("โหลดบันทึกการติดตามไม่ได้"))); }
let uv = "";
async function onPacks(o, cached) {
  if (cached && !Object.keys(o).length) return; packs = Object.defineProperty({ ...o }, "ready", { value: true, enumerable: false }); head();
  if (!packs.unpaid) { U = null; uv = ""; rows = []; summary(); list(); return; }
  const v = packs.unpaid.v; if (v !== uv) { try { const d = await part("unpaid", "main"); if (packs.unpaid?.v !== v) return; U = d; uv = v; loadErr = false; } catch { if (!U) { loadErr = true; list(); } else toast("โหลด Unpaid Data ชุดใหม่ไม่สำเร็จ"); return; } build(); }
  filters(); summary(); watchFu(); list(); loadStaff();
}
async function start(data) {
  if (data?.S) { Object.assign(S, data.S); $("fQ").value = S.q; openA = data.openA; draft = data.draft; }
  list(); let db = null; try { db = window.claude?.use ? await claude.use("db") : null; } catch {}
  store = window.NAD_API ? sheetStore(window.NAD_API) : db ? sharedStore(db) : localStore(); const slow = setTimeout(() => { if (!packs.ready && !$("pin").open) note("ยังเชื่อมต่อข้อมูลไม่ได้ กำลังลองใหม่…"); }, 10000);
  store.watch("packs", 0, (o, c) => { clearTimeout(slow); if (!busy && !packs.ready) note(""); onPacks(o, c); }, e => { clearTimeout(slow); loadErr = true; note(esc(e?.code === "setup" || e?.code === "server" ? e.message : "เชื่อมต่อฐานข้อมูลไม่ได้ ลองเปิดหน้านี้ใหม่"), true); list(); });
}
addEventListener("visibilitychange", () => { if (!document.hidden && today() !== T) { T = today(); build(); if (store) { head(); filters(); summary(); watchFu(); list(); loadStaff(); } } });
/* GitHub Pages lets browsers keep an old copy for about 10 minutes. Fetch the live page into the cache and reload in place,
   so the address always stays the one plain link. Waits while a form is open or a file is loading. */
const VER = (document.querySelector('script[src*="app.js?v="]')?.src.match(/v=(\d+)/) || [])[1];
async function checkVersion() {
  if (!VER || !window.NAD_API || document.hidden || openA || busy || document.querySelector("dialog[open]")) return;
  try { const t = await (await fetch(location.pathname, { cache: "reload" })).text(), v = (t.match(/app\.js\?v=(\d+)/) || [])[1];
    if (!v || v === VER || openA || busy || sessionStorage.getItem("nad-ver") === v) return; sessionStorage.setItem("nad-ver", v); location.reload(); } catch {}
}
if (location.search) history.replaceState(null, "", location.pathname);
checkVersion(); setInterval(checkVersion, 180000); addEventListener("visibilitychange", checkVersion);
window.claude?.hot?.snapshot?.(() => ({ S, openA, draft })); window.claude?.hot?.ready ? window.claude.hot.ready(start) : start(window.claude?.hot?.data);
}
