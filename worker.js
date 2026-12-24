importScripts("xlsx-stream.js?v=261224081520", "model.js?v=261224081520");
onmessage = async e => {
  const { kind, file } = e.data; let last = 0;
  try { const r = await Model.run(kind, file, file.name, p => { if (p - last > .01) { last = p; postMessage({ p }); } }); postMessage({ ok: r }); }
  catch (x) { postMessage({ err: String(x && x.message || x) }); }
};
