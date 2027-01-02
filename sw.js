/* アプリとして入れたときに、オフラインでもすぐ開けるようにする。ユーザーのファイルには触れない。
   ページは通信できれば常に最新を取り、つながらないときだけ保存分を使う（更新が自動で届く）。 */
const V = "1fe9b723", APP = "app-" + V, LIB = "lib-5c33832c";
const SHELL = ["./", "app.css?v=1fe9b723", "app.js?v=1fe9b723", "worker.js?v=1fe9b723", "engine.zip?v=1fe9b723", "sample.pptx?v=1fe9b723", "sample.xlsx?v=1fe9b723", "manifest.webmanifest", "img/crayon.webp", "img/frame.svg", "img/line.svg", "img/scribble.svg", "img/icon.svg", "img/icon-192.png"], BIG = ["fonts/ShipporiMincho-Bold.ttf", "fonts/ZenKakuGothicNew-Bold.ttf", "fonts/ZenKakuGothicNew-Regular.ttf", "py/et_xmlfile-2.0.0-py3-none-any.whl", "py/lxml-6.0.0-cp313-cp313-pyodide_2025_0_wasm32.whl", "py/openpyxl-3.1.5-py2.py3-none-any.whl", "py/pillow-11.3.0-cp313-cp313-pyodide_2025_0_wasm32.whl", "py/pyodide-lock.json", "py/pyodide.asm.js", "py/pyodide.asm.wasm", "py/pyodide.js", "py/python_docx-1.2.0-py3-none-any.whl", "py/python_pptx-1.0.2-py3-none-any.whl", "py/python_stdlib.zip", "py/typing_extensions-4.16.0-py3-none-any.whl", "py/xlsxwriter-3.3.8-py3-none-any.whl"];
self.addEventListener("install", e => { self.skipWaiting(); e.waitUntil(caches.open(APP).then(c => c.addAll(SHELL))); });
self.addEventListener("activate", e => e.waitUntil((async () => {
  for (const k of await caches.keys()) if (/^(app|lib)-/.test(k) && k !== APP && k !== LIB) await caches.delete(k);
  await clients.claim();
})()));
self.addEventListener("fetch", e => {
  const u = new URL(e.request.url), root = new URL("./", self.registration.scope).pathname;
  if (e.request.method !== "GET") return;
  if (e.request.mode === "navigate" && u.origin === location.origin) {
    return e.respondWith(fetch(e.request).then(async r => { if (r.ok && u.pathname === root) (await caches.open(APP)).put("./", r.clone()); return r; })
      .catch(async () => (u.pathname === root && await caches.match("./")) || Response.error()));
  }
  const font = /^fonts\.(googleapis|gstatic)\.com$/.test(u.host);
  if (u.origin !== location.origin && !font) return;
  const lib = font || BIG.includes(u.pathname.slice(root.length));
  e.respondWith(caches.match(e.request).then(hit => hit || fetch(e.request).then(async r => {
    if (r.ok || r.type === "opaque") { const copy = r.clone(); e.waitUntil(caches.open(lib ? LIB : APP).then(c => c.put(e.request, copy))); }
    return r;
  })));
});
self.addEventListener("message", e => {
  if (e.data !== "prepare") return;
  e.waitUntil((async () => {
    try {
      const c = await caches.open(LIB);
      for (const f of BIG) if (!await c.match(f)) await c.add(f);
      e.source.postMessage("ready");
    } catch { e.source.postMessage("failed"); }
  })());
});
