"use strict";
const $ = id => document.getElementById(id), el = (t, p = {}, ...c) => { const e = Object.assign(document.createElement(t), p); e.append(...c); return e; };
const V = document.documentElement.dataset.v, TYPES = /\.(pptx|docx|xlsx|xlsm|html?)$/i, MAX = 50 * 1024 * 1024;
let worker, seq = 0, file = null, base64 = null, result = null, run = 0, preset = null;
const wait = new Map();

// ---- 変換エンジンは、最初に使うときだけ読み込む
function call(job, ...args) {
  if (!worker) {
    worker = new Worker("worker.js?v=" + V);
    worker.onmessage = ({ data }) => { const w = wait.get(data.id); wait.delete(data.id); data.error ? w[1](new Error(data.error)) : w[0](data.ok); };
    worker.onerror = e => { for (const w of wait.values()) w[1](new Error("変換の準備に失敗しました。通信環境のよい場所で、ページを読み込み直してください。")); wait.clear(); worker = null; engine = null; };
  }
  return new Promise((ok, ng) => { wait.set(++seq, [ok, ng]); worker.postMessage({ id: seq, job, args }); });
}
let engine = null;
function start() {
  if (!engine) {
    say("変換の準備をしています。初回は約17MB読み込みます。", true);
    engine = call("init").then(() => say(""), e => { engine = null; say(e.message, false, true); throw e; });
  }
  return engine;
}
function say(text, busy = false, bad = false) {
  $("status").hidden = !text; $("status").className = bad ? "bad" : busy ? "busy" : "";
  $("statusText").textContent = text;
}

// ---- デザイン
const level = { academic_simple: 0, corporate_navy: 2, soft_editorial: 1, crevix_crayon: 1 };
const DECO = ["極シンプル", "ひかえめ", "標準"], SIZE = ["小さめ", "やや小さめ", "ふつう", "やや大きめ", "大きめ"], SPACE = ["ぎゅっと", "やや狭め", "ふつう", "やや広め", "ゆったり"];
const state = () => JSON.stringify({
  base: $("base").value, deco: +$("deco").value, size: SIZE[$("size").value], space: SPACE[$("space").value],
  accent: $("accent").value, border: $("border").value, mode: $("mode").value, overflow: $("overflow").value, colors: $("colors").value,
  cleanup: Object.fromEntries([...document.querySelectorAll("[data-clean]")].map(c => [c.dataset.clean, c.checked])) });
function labels() {
  for (const [id, list] of [["deco", DECO], ["size", SIZE], ["space", SPACE]]) { $(id + "Now").textContent = list[$(id).value]; $(id).setAttribute("aria-valuetext", list[$(id).value]); }
}
let timer;
function changed() {
  labels(); clearTimeout(timer);
  timer = setTimeout(async () => {
    try {
      await start();
      const p = await call("preview", state());
      if (p.error) return say(p.error, false, true);
      say(""); preset = p;
      document.querySelectorAll(".live").forEach(b => b.innerHTML = p.html);
      if (file) convert();
    } catch (e) { say(e.message, false, true); }
  }, 180);
}
$("base").onchange = () => { $("deco").value = level[$("base").value]; $("size").value = $("space").value = 2; $("accent").selectedIndex = $("border").selectedIndex = 0; changed(); };
for (const c of document.querySelectorAll("#panel input,#panel select:not(#base),#detail input,#detail select")) c.oninput = changed;

// ---- ファイル
async function pick(f) {
  if (!f) return;
  if (!TYPES.test(f.name)) return say("PowerPoint（.pptx）、Word（.docx）、Excel（.xlsx）、HTMLのファイルを選んでください。.pptや.xlsは、保存し直すと使えます。", false, true);
  if (f.size > MAX) return say("50MBまでのファイルを選んでください。", false, true);
  file = { name: f.name, data: await f.arrayBuffer() };
  $("fileName").textContent = f.name;
  convert(true);
}
$("file-input").onchange = e => { pick(e.target.files[0]); e.target.value = ""; };
const drop = $("drop");
drop.ondragover = e => { e.preventDefault(); drop.classList.add("over"); };
drop.ondragleave = () => drop.classList.remove("over");
drop.ondrop = e => { e.preventDefault(); drop.classList.remove("over"); pick(e.dataTransfer.files[0]); };
const sample = ext => async () => {
  const r = await fetch(`sample.${ext}?v=` + V).catch(() => ({}));
  if (r.ok) pick(new File([await r.arrayBuffer()], "サンプル." + ext)); else say("サンプルを読み込めませんでした。", false, true);
};
$("sample").onclick = sample("pptx"); $("sampleX").onclick = sample("xlsx");

// ---- 変換と結果
async function convert(jump) {
  const me = ++run;
  try {
    await start(); say("着せ替えています。", true);
    const r = await call("convert", file.name, file.data, state());
    if (me !== run) return;
    result = r; say(""); show(r);
    if (jump) $("post").scrollIntoView();
  } catch (e) { if (me === run) { $("result").hidden = true; $("empty").hidden = false; say(e.message, false, true); } }
}
const MIME = { pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation", xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document", zip: "application/zip", png: "image/png", html: "text/html", css: "text/css", json: "application/json" };
function save(name, data) {
  const url = URL.createObjectURL(new Blob([data], { type: MIME[name.split(".").pop()] || "application/octet-stream" }));
  const a = el("a", { href: url, download: name }); document.body.append(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}
function show(r) {
  $("empty").hidden = true; $("result").hidden = false;
  $("resName").textContent = file.name;
  const miss = r.report.missing;
  $("check").textContent = miss.length ? `本文の一部（${miss.length}件）が引き継がれていません。元のファイルと見比べてください：${miss.join("／")}` : "本文はすべて引き継がれています。";
  $("check").className = miss.length ? "bad" : "good";
  $("warn").replaceChildren(...r.report.warnings.map(w => el("li", { textContent: w }))); $("warnBox").hidden = !r.report.warnings.length;
  $("gone").replaceChildren(...r.report.removed.map(x => el("li", { textContent: `スライド${x.slide}「${x.text}」（${x.reason}）` })));
  $("goneBox").hidden = !r.report.removed.length; $("goneCount").textContent = `消した文字と画像（${r.report.removed.length}件）`;
  $("sheets").hidden = !r.after; if (r.after) sheets("after");
  for (const t of document.querySelectorAll("#tabs button")) t.hidden = t.dataset.tab !== "file" && !r.deck;
  done = {}; tab(r.deck ? now : "file");
}
function sheets(when) {
  for (const b of document.querySelectorAll("[data-when]")) b.setAttribute("aria-pressed", b.dataset.when === when);
  $("sheetView").replaceChildren(...result[when].map(s => el("figure", {}, el("figcaption", { textContent: s.name + (s.note ? `（${s.note}）` : "") }), el("div", { className: "sheetBox", innerHTML: s.html, tabIndex: 0 }))));
}
$("when").onclick = e => e.target.dataset.when && sheets(e.target.dataset.when);
let now = "file", done = {};
function tab(name) {
  now = name;
  for (const t of document.querySelectorAll("#tabs button")) { const on = t.dataset.tab === name; t.setAttribute("aria-selected", on); t.tabIndex = on ? 0 : -1; $("tab-" + t.dataset.tab).hidden = !on; }
  if (name === "insta" && !done.insta) insta();
  if (name === "web" && !done.web) web();
}
$("tabs").onclick = e => e.target.dataset.tab && tab(e.target.dataset.tab);
$("tabs").onkeydown = e => {
  const all = [...document.querySelectorAll("#tabs button:not([hidden])")], i = all.indexOf(document.activeElement), d = { ArrowRight: 1, ArrowLeft: -1 }[e.key];
  if (d && i >= 0) { const t = all[(i + d + all.length) % all.length]; t.focus(); tab(t.dataset.tab); }
};
$("saveFile").onclick = () => save(result.name, result.data);

let shots = [], urls = [];
async function insta() {
  const me = run; done.insta = true; say("投稿用の画像を作っています。初回は文字の読み込みに少し時間がかかります。", true);
  try {
    const r = await call("social", $("format").value);
    if (me !== run) return;
    shots = r.images; say("");
    urls.forEach(URL.revokeObjectURL); urls = shots.map(b => URL.createObjectURL(new Blob([b], { type: "image/png" })));
    $("images").replaceChildren(...urls.map((u, i) => el("img", { src: u, alt: `投稿画像 ${i + 1}枚目` })));
    $("instaNotes").replaceChildren(...r.notes.map(n => el("li", { textContent: n }))); $("instaNotes").hidden = !r.notes.length;
    $("caption").value = r.caption; $("saveZip").textContent = `画像${shots.length}枚と投稿文を保存`; $("saveZip").dataset.name = r.stem + "_instagram.zip";
    $("share").hidden = !(matchMedia("(pointer:coarse)").matches && navigator.canShare && navigator.canShare({ files: pics() }));
  } catch (e) { done.insta = false; say(e.message, false, true); }
}
const pics = () => shots.slice(0, 20).map((b, i) => new File([b], String(i + 1).padStart(2, "0") + ".png", { type: "image/png" }));
$("format").onchange = insta;
$("saveZip").onclick = async () => { try { save($("saveZip").dataset.name, await call("zip", $("caption").value)); } catch (e) { say(e.message, false, true); } };
$("share").onclick = () => navigator.share({ files: pics() }).catch(() => {});
$("copy").onclick = async () => { try { await navigator.clipboard.writeText($("caption").value); $("copy").textContent = "コピーしました"; } catch { $("caption").select(); $("copy").textContent = "選択したのでコピーしてください"; } setTimeout(() => $("copy").textContent = "投稿文をコピー", 2500); };

async function web() {
  const me = run; done.web = true;
  try { const h = await call("web"); if (me === run) { base64 = h; $("page").srcdoc = h; } } catch (e) { done.web = false; say(e.message, false, true); }
}
$("saveHtml").onclick = () => base64 && save(result.name.replace(/\.\w+$/, ".html"), base64);
$("saveCss").onclick = async () => save("theme.css", (preset ??= await call("preview", state())).css);

// ---- Instagramなどのアプリ内ブラウザでは保存できないことがある
if (/Instagram|FBAN|FBAV|Line\//i.test(navigator.userAgent)) $("inapp").hidden = false;
labels();

// ---- アプリとして使う
if ("serviceWorker" in navigator) {
  navigator.serviceWorker.register("sw.js").catch(() => {});
  navigator.serviceWorker.addEventListener("message", ({ data }) =>
    data === "ready" ? ($("prepare").textContent = "準備できました。通信がなくても使えます", say("")) : data === "failed" && ($("prepare").disabled = false, say("準備できませんでした。通信環境のよい場所でもう一度押してください。", false, true)));
  $("prepare").onclick = async () => { $("prepare").disabled = true; say("オフライン用に保存しています。", true); (await navigator.serviceWorker.ready).active.postMessage("prepare"); };
} else $("prepare").hidden = true;
let ask;
addEventListener("beforeinstallprompt", e => { e.preventDefault(); ask = e; $("installBtn").hidden = false; });
$("installBtn").onclick = async () => { ask.prompt(); await ask.userChoice; ask = null; $("installBtn").hidden = true; };
addEventListener("appinstalled", () => { $("installBtn").hidden = true; if (!$("prepare").disabled) $("prepare").click(); });
// Finderなどで「このアプリで開く」を選んだファイルを受け取る（Chrome・Edge）
if ("launchQueue" in window) launchQueue.setConsumer(async p => { if (p.files?.length) pick(await p.files[0].getFile()); });
