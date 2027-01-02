"use strict";
/* Officeの中の操作パネル。ファイルの読み取りと受け渡しだけを行い、変換は ../worker.js のエンジンに任せる。
   今開いているファイルは書き換えず、結果は必ず新しいファイルとして開く。 */
const $ = id => document.getElementById(id), V = document.documentElement.dataset.v;
const LEVEL = { academic_simple: 0, corporate_navy: 2, soft_editorial: 1, crevix_crayon: 1 };
const WORDS = { deco: ["極シンプル", "ひかえめ", "標準"], size: ["小さめ", "やや小さめ", "ふつう", "やや大きめ", "大きめ"], space: ["ぎゅっと", "やや狭め", "ふつう", "やや広め", "ゆったり"] };
const SAVED = ["base", "deco", "size", "space", "accent", "border", "colors", "mode", "overflow"];
const KIND = { Excel: ["xlsx", "このブックを着せ替える"], PowerPoint: ["pptx", "このスライドを着せ替える"], Word: ["docx", "この文書を着せ替える"] };
let host, worker, seq = 0, engine;
const wait = new Map();

function call(job, ...args) {
  if (!worker) {
    worker = new Worker("../worker.js?v=" + V);
    worker.onmessage = ({ data }) => { const w = wait.get(data.id); wait.delete(data.id); data.error ? w[1](new Error(data.error)) : w[0](data.ok); };
    worker.onerror = () => { for (const w of wait.values()) w[1](new Error("準備に失敗しました。通信環境を確かめて、パネルを開き直してください。")); wait.clear(); worker = engine = null; };
  }
  return new Promise((ok, ng) => { wait.set(++seq, [ok, ng]); worker.postMessage({ id: seq, job, args }); });
}
const start = () => engine ??= call("init").catch(e => { engine = null; throw e; });
function say(text, kind = "") { $("status").hidden = !text; $("status").className = kind; $("statusText").textContent = text; }
/* 二重押しを防ぎ、失敗は必ず画面に出す */
async function run(button, text, job) {
  button.disabled = true; say(engine ? text : "準備をしています。初回は少し時間がかかります。", "busy");
  try { await start(); say(text, "busy"); await job(); } catch (e) { say(e.message || String(e), "bad"); } finally { button.disabled = false; }
}

// ---- 設定
const state = () => JSON.stringify({ base: $("base").value, deco: +$("deco").value, size: WORDS.size[$("size").value], space: WORDS.space[$("space").value],
  accent: $("accent").value, border: $("border").value, colors: $("colors").value, mode: $("mode").value, overflow: $("overflow").value, cleanup: {} });
function labels() { for (const k in WORDS) { $(k + "Now").textContent = WORDS[k][$(k).value]; $(k).setAttribute("aria-valuetext", WORDS[k][$(k).value]); } }
let timer;
function changed() {
  labels(); clearTimeout(timer);
  try { localStorage.setItem("kisekae-office", JSON.stringify(Object.fromEntries(SAVED.map(k => [k, $(k).value])))); } catch { /* 保存できなくても動作に影響しない */ }
  timer = setTimeout(async () => {
    try { await start(); const p = await call("preview", state()); if (p.error) return say(p.error, "bad"); document.querySelector(".live").innerHTML = p.html; if ($("status").className === "bad") say(""); } catch (e) { say(e.message, "bad"); }
  }, 180);
}
function restore() {
  try { const s = JSON.parse(localStorage.getItem("kisekae-office")) || {}; for (const k of SAVED) if (s[k] != null) { const old = $(k).value; $(k).value = s[k]; if (!$(k).value) $(k).value = old; } return !!s.base; } catch { return false; }
}

// ---- Officeとの受け渡し
const promise = f => new Promise((ok, ng) => f(r => r.status === Office.AsyncResultStatus.Succeeded ? ok(r.value) : ng(new Error("ファイルを読み取れませんでした: " + r.error.message))));
async function readFile() {
  const file = await promise(cb => Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 4194304 }, cb));
  try {
    const out = new Uint8Array(file.size); let at = 0;
    for (let i = 0; i < file.sliceCount; i++) { const s = await promise(cb => file.getSliceAsync(i, cb)); out.set(s.data, at); at += s.data.length; }
    return out.buffer;
  } finally { file.closeAsync(); }          // 閉じ忘れると、次から読み取れなくなる
}
function base64(u8) { let s = ""; for (let i = 0; i < u8.length; i += 32768) s += String.fromCharCode(...u8.subarray(i, i + 32768)); return btoa(s); }
const open = {
  Excel: b => Excel.createWorkbook(b),
  PowerPoint: b => PowerPoint.createPresentation(b),
  Word: b => Word.run(async c => { c.application.createDocument(b).open(); await c.sync(); }),
};
const NEED = { Excel: ["ExcelApi", "1.8"], PowerPoint: ["PowerPointApi", "1.1"], Word: ["WordApi", "1.3"] };
const can = (set, v) => Office.context.requirements.isSetSupported(set, v);

$("go").onclick = () => run($("go"), "着せ替えています。", async () => {
  if (!can(...NEED[host])) throw new Error("お使いのOfficeの版では、新しいファイルを開けません。Officeを更新してください。");
  if (/\.xlsm$/i.test(Office.context.document.url || "")) throw new Error("マクロ入りのブック（.xlsm）は、ここでは扱えません。.xlsxで保存し直すか、ブラウザ版を使ってください。");
  const r = await call("convert", "file." + KIND[host][0], await readFile(), state());
  const { missing, warnings, removed } = r.report, li = t => Object.assign(document.createElement("li"), { textContent: t });
  $("result").hidden = false;
  $("check").className = missing.length ? "bad" : "good";
  $("check").textContent = missing.length ? `本文の一部（${missing.length}件）が引き継がれていないため、開くのをやめました。` : "本文はすべて引き継がれています。";
  $("warn").replaceChildren(...missing.slice(0, 20).map(li), ...warnings.map(li));
  $("goneBox").hidden = !removed.length; $("goneCount").textContent = `消した文字と画像（${removed.length}件）`;
  $("gone").replaceChildren(...removed.map(x => li(`スライド${x.slide}「${x.text}」（${x.reason}）`)));
  if (missing.length) return say("");
  await open[host](base64(r.data)); say("新しいファイルとして開きました。名前を付けて保存してください。");
});

// ---- Excelの表を貼り付ける
let info;
$("tsv").oninput = () => {
  const text = $("tsv").value; $("found").hidden = true; if (!text.trim()) return say("");
  run($("insert"), "表を読み取っています。", async () => {
    info = await call("pasteInfo", text); say(""); $("found").hidden = false;
    $("size-info").textContent = `${info.rows}行・${info.cols}列の表を読み取りました。`;
    const fill = (id, list) => $(id).replaceChildren(...list.map(c => new Option(c.name || `${c.i + 1}列目`, c.i)));
    fill("value", info.chart); fill("label", info.labels); $("label").prepend(new Option("自動", -1)); $("label").value = -1;
    for (const o of $("layout").options) o.disabled = o.value !== "table" && !info.chart.length;
    if (!info.chart.length) $("layout").value = "table";
    $("layout").onchange();
  });
};
$("layout").onchange = () => $("cols").hidden = $("layout").value === "table";
$("insert").onclick = () => run($("insert"), "作っています。", async () => {
  const word = host === "Word", num = id => $(id).value === "" ? -1 : +$(id).value;
  if (!word && !can("PowerPointApi", "1.2")) throw new Error("お使いのPowerPointの版では、スライドを追加できません。Officeを更新してください。");
  const r = await call("paste", word ? "docx" : "pptx", $("tsv").value, $("title").value, state(), word ? "table" : $("layout").value, num("value"), num("label"));
  if (r.report.missing.length) throw new Error("表の一部を読み取れませんでした。範囲を選び直してください。");
  const b = base64(r.data);
  if (word) await Word.run(async c => { c.document.getSelection().insertFileFromBase64(b, "Replace"); await c.sync(); });
  else await PowerPoint.run(async c => {
    const o = { formatting: "KeepSourceFormatting" };
    const now = await new Promise(ok => Office.context.document.getSelectedDataAsync(Office.CoercionType.SlideRange, x => ok(x.status === Office.AsyncResultStatus.Succeeded && x.value.slides[0])));
    if (now) o.targetSlideId = now.id + "#";       // 選んでいるスライドの次に入れる
    c.presentation.insertSlidesFromBase64(b, o); await c.sync();
  });
  say(word ? "カーソルの位置に表を入れました。" : "スライドを追加しました。");
});

Office.onReady(({ host: h }) => {
  host = KIND[h] ? h : null;
  if (!host) return void ($("outside").hidden = false);
  $("app").hidden = false; $("go").textContent = KIND[host][1];
  $("forExcel").hidden = host !== "Excel"; $("forPpt").hidden = host !== "PowerPoint"; $("toPpt").hidden = host !== "Excel"; $("paste").hidden = host === "Excel";
  if (host === "Word") { $("pasteTitle").textContent = "Excelの表を文書に入れる"; $("chartOpts").hidden = true; $("insert").textContent = "ここに表を入れる"; }
  $("base").onchange = () => { $("deco").value = LEVEL[$("base").value]; $("size").value = $("space").value = 2; $("accent").selectedIndex = $("border").selectedIndex = 0; changed(); };
  for (const k of SAVED.slice(1)) $(k).oninput = changed;
  restore() ? changed() : labels(); start().catch(e => say(e.message, "bad"));
});
