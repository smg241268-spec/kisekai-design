/* 変換エンジン（Python）を画面とは別の場所で動かす。通信はこのサイトのファイルの読み込みだけ。 */
importScripts("py/pyodide.js");
const WHEELS = ["typing_extensions-4.16.0-py3-none-any.whl", "xlsxwriter-3.3.8-py3-none-any.whl", "et_xmlfile-2.0.0-py3-none-any.whl",
  "openpyxl-3.1.5-py2.py3-none-any.whl", "python_pptx-1.0.2-py3-none-any.whl", "python_docx-1.2.0-py3-none-any.whl"];
const V = new URL(location.href).search;
const here = f => new URL(f, location.href).href;
let api, fonts;

async function get(f) {
  const r = await fetch(here(f));
  if (!r.ok) throw new Error(`${f} を読み込めませんでした（${r.status}）`);
  return r.arrayBuffer();
}
const ready = (async () => {
  const py = await loadPyodide({ indexURL: here("py/") });
  await py.loadPackage(["lxml", "pillow", ...WHEELS.map(w => here("py/" + w))], { messageCallback() {} });
  py.unpackArchive(await get("engine.zip" + V), "zip", { extractDir: "/app" });
  py.runPython("import sys; sys.path.insert(0, '/app')");
  api = py.pyimport("web_api");
  self.py = py;
  return JSON.parse(JSON.stringify(api.options().toJs({ dict_converter: Object.fromEntries })));
})();

const loadFonts = () => fonts ??= (async () => {
  py.FS.mkdirTree("/fonts");
  await Promise.all(["ZenKakuGothicNew-Regular.ttf", "ZenKakuGothicNew-Bold.ttf", "ShipporiMincho-Bold.ttf"].map(async f =>
    py.FS.writeFile("/fonts/" + f, new Uint8Array(await get("fonts/" + f)))));
})().catch(e => { fonts = null; throw e; });

const bytes = p => { const b = p.getBuffer("u8"), out = b.data.slice(); b.release(); p.destroy(); return out; };
const jobs = {
  init: () => ready,
  preview: s => JSON.parse(api.preview(s)),
  convert(name, buf, s) {
    const src = py.toPy(new Uint8Array(buf)), r = api.convert(name, src, s), info = JSON.parse(r.get(0));
    info.data = bytes(r.get(1)); r.destroy(); src.destroy();
    return info;
  },
  pasteInfo: t => JSON.parse(api.paste_info(t)),
  paste(...a) {
    const r = api.paste(...a), info = JSON.parse(r.get(0));
    info.data = bytes(r.get(1)); r.destroy();
    return info;
  },
  open(name, buf) { const src = py.toPy(new Uint8Array(buf)); try { return JSON.parse(api.open_file(name, src)); } finally { src.destroy(); } },
  async render(target, s) { if (target === "images") await loadFonts(); return JSON.parse(api.render(target, s)); },
  original: () => JSON.parse(api.original()),
  async save(targets, s) {
    if (targets.includes("images")) await loadFonts();
    const r = api.save(targets, s), name = r.get(0), data = bytes(r.get(1)); r.destroy();
    return { name, data };
  },
  exportDesign: (s, name) => api.export_design(s, name),
  importDesign: t => api.import_design(t),
};
let queue = Promise.resolve();
onmessage = ({ data: { id, job, args } }) => {
  queue = queue.then(async () => {
    try { await ready; postMessage({ id, ok: await jobs[job](...args) }); }
    catch (e) {
      // Pythonのエラーは最後の1行（「種類: 説明」）だけを見せる
      const line = String(e.message || e).trim().split("\n").filter(l => /^\S*(Error|Exception)\b/.test(l)).pop() || String(e.message || e);
      postMessage({ id, error: line.replace(/^[\w.]+: /, "") });
    }
  });
};
