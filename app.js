"use strict";
const $ = id => document.getElementById(id), V = document.documentElement.dataset.v;
const el = (tag, props = {}, ...kids) => { const e = document.createElement(tag); for (const [k, v] of Object.entries(props)) k in e ? e[k] = v : e.setAttribute(k, v); e.append(...kids.filter(k => k != null)); return e; };
const html = (tag, s, props = {}) => { const e = el(tag, props); e.innerHTML = s; return e; };

// ---- アイコン（書類の形に、表・グラフ・文章の絵を入れたオリジナル）
const GLYPH = { excel: '<path d="M11 17h18v15H11zM11 22h18M11 27h18M17.500 17v15"/>', ppt: '<path d="M11 32h18"/><path d="M14 32v-6M20 32V18M26 32v-10" stroke-width="4"/>',
  word: '<path d="M12 18h16M12 23h16M12 28h10"/>', images: '<path d="M11 31l6-8 5 6 3-3 4 5z"/><circle cx="25" cy="19" r="2"/>', web: '<circle cx="20" cy="24" r="8"/><path d="M12 24h16M20 16c-5 5-5 11 0 16 5-5 5-11 0-16z"/>' };
const COLOR = { excel: "#1f7a4d", ppt: "#c2562b", word: "#2f5fa7", images: "#6a5a8c", web: "#55616f" }, NAME = { excel: "Excel", ppt: "PowerPoint", word: "Word", images: "画像（SNS用）", web: "Webページ" };
const icon = (k, size = 40) => `<svg class="ico" width="${size}" height="${size}" viewBox="0 0 40 40" aria-hidden="true"><path d="M6 2h20l8 8v28H6z" fill="${COLOR[k]}"/><path d="M26 2v8h8z" fill="#fff" opacity=".55"/><g fill="none" stroke="#fff" stroke-width="2" stroke-linejoin="round">${GLYPH[k]}</g></svg>`;

// ---- チェック項目の定義。when は関係する出力。key はテーマの項目、own は独自の扱い
const FONTS = { "Yu Gothic": "游ゴシック", "Meiryo": "メイリオ", "BIZ UDPGothic": "BIZ UDPゴシック", "Hiragino Sans": "ヒラギノ角ゴ（Mac）", "Yu Mincho": "游明朝", "BIZ UDPMincho": "BIZ UDP明朝" };
const ACCENT = ["#1F3864", "#2F5FA7", "#0F766E", "#1E5B45", "#8A5A00", "#B4472A", "#7A2433", "#5B3F8C", "#333333"], BACK = ["#FFFFFF", "#FBF8F2", "#F4F6F8", "#EEF5F0", "#17202B"];
const GROUPS = [
  { id: "color", name: "色", open: true },
  { id: "font", name: "文字と余白" },
  { id: "title", name: "タイトル", items: [["under", "下線を引く"], ["bar", "左に縦線を付ける"], ["style.title_center", "中央にそろえる"], ["style.title_accent", "色を付ける"]] },
  { id: "table", name: "表", open: true, items: [["hline", "横の罫線を引く"], ["vline", "縦の罫線を引く"], ["table.header_fill", "見出しに色を付ける"], ["strong", "見出しの色を濃くする"], ["table.stripe", "1行おきに色を付ける"], ["style.total_emphasis", "合計の行を強調する"], ["style.numbers_right", "数値を右にそろえる"]] },
  { id: "excel", name: "Excelの整え方", when: ["excel"], items: [["excel.auto_width", "列の幅を中身に合わせる"], ["excel.thousands", "数値を3桁ごとに区切る"], ["keepColor", "意味のありそうな色は残す"], ["excel.freeze_header", "長い表は見出しを固定する"], ["excel.fit_print", "印刷を横1ページに収める"], ["excel.show_gridlines", "枠線（目盛線）を表示する"]] },
  { id: "slide", name: "スライドの整え方", when: ["ppt", "images", "web"], items: [["cleanup.page_number", "ページ番号を付ける"], ["shrink", "文字を小さくして1枚に収める"], ["layout", "元の配置を保つ", "ppt"]] },
  { id: "clean", name: "消す飾り", when: ["ppt", "images", "web"], from: "ppt", items: [["cleanup.label_mode", "英語の飾りラベル"], ["cleanup.strip_leading_symbols", "行頭の記号・絵文字"], ["cleanup.drop_number_badges", "番号のバッジ"], ["cleanup.drop_running_footers", "共通のヘッダーとフッター"], ["cleanup.drop_small_icons", "小さなアイコン画像"]] },
];
const MAKES = { excel: [["excel", "デザインを変えたExcel"], ["ppt", "PowerPointにする"], ["word", "Wordにする"], ["images", "画像（SNS用）にする"], ["web", "Webページにする"]], ppt: [["ppt", "デザインを変えたPowerPoint"], ["images", "画像（SNS用）にする"], ["web", "Webページにする"]], word: [["word", "デザインを変えたWord"]] };
const SIZE = ["小さめ", "やや小さめ", "ふつう", "やや大きめ", "大きめ"], SPACE = ["ぎゅっと", "やや狭め", "ふつう", "やや広め", "ゆったり"];

const st = { base: "academic_simple", custom: null, size: "ふつう", space: "ふつう", set: {}, accent: null, background: null, strong: null, mode: "auto", overflow: "split", colors: "keep", format: DATA.formats[0] };
let file = null, targets = new Set(), tab = null, mine = load();
function load() { try { return JSON.parse(localStorage.getItem("kisekae-mine")) || []; } catch { return []; } }
function store() { try { localStorage.setItem("kisekae-mine", JSON.stringify(mine)); return true; } catch { return false; } }

// ---- 変換エンジン（最初に使うときだけ読み込む）
let worker, seq = 0, engine; const wait = new Map();
function call(job, ...args) {
  if (!worker) {
    worker = new Worker("worker.js?v=" + V);
    worker.onmessage = ({ data }) => { const w = wait.get(data.id); wait.delete(data.id); data.error ? w[1](new Error(data.error)) : w[0](data.ok); };
    worker.onerror = () => { for (const w of wait.values()) w[1](new Error("変換の準備に失敗しました。通信環境のよい場所で、ページを読み込み直してください。")); wait.clear(); worker = engine = null; };
  }
  return new Promise((ok, ng) => { wait.set(++seq, [ok, ng]); worker.postMessage({ id: seq, job, args }); });
}
const start = () => engine ??= call("init").catch(e => { engine = null; throw e; });
const say = (t, kind = "") => { $("status").textContent = t; $("status").className = kind; };

// ---- 左の点検表を組み立てる
const check = (label, on, fn, extra = {}) => { const i = el("input", { type: "checkbox", checked: on, ...extra }); i.onchange = () => fn(i.checked, i); return el("label", { className: "ck" }, i, label instanceof Node ? label : el("span", { textContent: label })); };
const current = () => st.custom || DATA.themes[st.base];
const value = key => { if (key in st.set) return st.set[key]; const [a, b] = key.split("."); return current()[a][b]; };
const OWN = {
  under: { get: () => value("decoration.title_style") === "underline", set: on => st.set["decoration.title_style"] = on ? "underline" : "plain" },
  bar: { get: () => value("decoration.title_style") === "bar", set: on => st.set["decoration.title_style"] = on ? "bar" : "plain" },
  hline: { get: () => value("table.border_style") !== "none", set: on => st.set["table.border_style"] = on ? "horizontal" : "none" },
  vline: { get: () => value("table.border_style") === "grid", set: on => st.set["table.border_style"] = on ? "grid" : "horizontal" },
  strong: { get: () => st.strong ?? (value("table.header_fill") && dark(current().colors.table_header_bg)), set: on => { st.strong = on; if (on) st.set["table.header_fill"] = true; } },
  keepColor: { get: () => st.colors === "keep", set: on => st.colors = on ? "keep" : "clear" },
  shrink: { get: () => st.overflow === "shrink", set: on => st.overflow = on ? "shrink" : "split" },
  layout: { get: () => st.mode === "restyle", set: on => st.mode = on ? "restyle" : "auto" },
  "cleanup.label_mode": { get: () => value("cleanup.label_mode") !== "off", set: on => st.set["cleanup.label_mode"] = on ? "dictionary" : "off" },
};
const dark = h => { const [r, g, b] = [1, 3, 5].map(i => parseInt(h.slice(i, i + 2), 16)); return r * .3 + g * .59 + b * .11 < 140; };
const opened = new Set(GROUPS.filter(g => g.open).map(g => g.id));
function drawGroups() {
  const kind = file?.kind;
  $("groups").replaceChildren(...GROUPS.filter(g => !kind || ((!g.when || g.when.some(t => targets.has(t))) && (!g.from || g.from === kind))).map(g => {
    const body = el("div", { className: "body" });
    if (g.id === "color") body.append(el("label", { textContent: "テーマの色" }), swatches("accent", ACCENT, current().colors.accent), el("label", { textContent: "背景の色（スライド・画像・Web）" }), swatches("background", BACK, current().colors.background));
    if (g.id === "font") {
      const pick = (key, label) => { const now = value(key), s = el("select", { id: key }, ...Object.entries({ ...(now in FONTS ? {} : { [now]: now }), ...FONTS }).map(([v, n]) => new Option(n, v, false, v === now))); s.onchange = () => { st.set[key] = s.value; if (key === "fonts.body") st.set["fonts.latin"] = s.value; changed(); }; return [el("label", { textContent: label, htmlFor: key }), s]; };
      body.append(...pick("fonts.heading", "見出しのフォント"), ...pick("fonts.body", "本文のフォント"), ...level("size", "文字の大きさ", SIZE), ...level("space", "余白", SPACE));
      const now = value("decoration.bullet"), s = el("select", { id: "bullet" }, ...["・", "•", "–", "■"].map(b => new Option(b, b, false, b === now))); s.onchange = () => { st.set["decoration.bullet"] = s.value; changed(); };
      body.append(el("label", { textContent: "箇条書きの記号", htmlFor: "bullet" }), s);
    }
    let on = 0;
    for (const [key, label, only] of g.items || []) {
      if (only && kind && only !== kind) continue;
      const o = OWN[key], v = o ? o.get() : value(key); on += v;
      body.append(check(label, v, x => { o ? o.set(x) : st.set[key] = x; if (key === "table.header_fill" && !x) st.strong = null; drawGroups(); changed(); $("groups").querySelector(`[data-key="${key}"]`)?.focus(); }, { "data-key": key }));
    }
    const d = el("details", { className: "grp", open: opened.has(g.id) }, html("summary", g.name + (g.items ? `<em>${on}個</em>` : "")), body);
    d.ontoggle = () => d.open ? opened.add(g.id) : opened.delete(g.id);
    return d;
  }));
}
function level(key, label, list) { const s = el("select", { id: "lv-" + key }, ...list.map(v => new Option(v, v, false, v === st[key]))); s.onchange = () => { st[key] = s.value; changed(); }; return [el("label", { textContent: label, htmlFor: s.id }), s]; }
function swatches(key, list, base) {
  const now = (st[key] || base).toUpperCase(), all = [...new Set([base.toUpperCase(), ...list])];
  const box = el("div", { className: "sws", role: "radiogroup" }), choose = v => { st[key] = v; drawGroups(); changed(); };
  for (const c of all) { const i = el("input", { type: "radio", name: key, checked: c === now, "aria-label": c }); i.onchange = () => choose(c); box.append(el("label", { className: "sw", style: `background:${c}`, title: c }, i)); }
  const own = el("input", { type: "color", value: now.toLowerCase(), "aria-label": "好きな色を選ぶ" }); own.onchange = () => choose(own.value.toUpperCase());
  const any = el("label", { className: "sw any" }, "ほかの色", own); any.style.setProperty("--any", all.includes(now) ? "#fff" : now); if (!all.includes(now)) any.style.outline = "3px solid var(--red)"; box.append(any);
  return box;
}
function drawBases() {
  const tile = (id, name, t, del) => {
    const c = t.colors, i = el("input", { type: "radio", name: "base", checked: st.custom ? id === st.mineId : !st.mineId && id === st.base, "aria-label": name });
    i.onchange = () => { Object.assign(st, { base: del ? st.base : id, custom: del ? t : null, mineId: del ? id : null, set: {}, accent: null, background: null, strong: null, size: "ふつう", space: "ふつう" }); drawBases(); drawGroups(); changed(); };
    const head = t.table.header_fill ? c.table_header_bg : "transparent";
    const l = el("label", { className: "base" }, i, html("i", `<u style="background:${c.accent}"></u><s style="border-color:${c.rule};background:${head}"></s><s style="border-color:${c.rule}"></s>`, { style: `background:${c.background}` }), el("span", { textContent: name }));
    if (del) { const b = el("button", { type: "button", textContent: "×", "aria-label": name + "を削除" }); b.onclick = e => { e.preventDefault(); mine = mine.filter(m => m.id !== id); store(); if (st.mineId === id) { st.custom = st.mineId = null; drawGroups(); changed(); } drawBases(); }; l.append(b); }
    return l;
  };
  $("bases").replaceChildren(...Object.entries(DATA.themes).map(([k, t]) => tile(k, t.name, t)), ...mine.map(m => tile(m.id, m.name, m.theme, true)));
}
function drawMakes() {
  $("makes").replaceChildren(...(file ? MAKES[file.kind].map(([k, label]) => {
    const c = check(label, targets.has(k), on => { on ? targets.add(k) : targets.delete(k); if (on) tab = k; else if (tab === k) tab = [...targets][0] || null; sync(); changed(0); });
    c.insertBefore(html("span", icon(k, 28)), c.lastChild); return c;
  }) : [el("p", { textContent: "ファイルを入れると、選べるようになります。" })]));
}
function drawTables() {
  const on = file?.kind === "excel" && ["ppt", "word", "images", "web"].some(t => targets.has(t));
  $("tablesBox").hidden = !on; $("formatBox").hidden = !targets.has("images"); $("coverText").hidden = !$("cover").checked;
  if (!on) return;
  if (!file.tables.length) return $("tables").replaceChildren(el("p", { textContent: "スライドにできる表が見つかりませんでした。2行2列以上の表が必要です。" }));
  $("tables").replaceChildren(...file.tables.map(t => {
    const box = el("div", { className: "tbl" }, check(el("strong", { textContent: t.title }), t.on, x => { t.on = x; drawTables(); changed(); }));
    box.firstChild.append(el("small", { textContent: `${t.rows}行×${t.cols}列` }));
    if (!t.on) return box;
    const seg = el("div", { className: "seg", role: "radiogroup", "aria-label": "見せ方" }, ...[["table", "表"], ["chart", "グラフ"], ["both", "両方"]].map(([v, n]) => { const i = el("input", { type: "radio", name: "lay" + t.i, checked: t.layout === v, disabled: v !== "table" && !t.chart.length }); i.onchange = () => { t.layout = v; drawTables(); changed(); }; return el("label", {}, i, el("span", { textContent: n })); }));
    const o = el("div", { className: "opts" }, seg);
    if (t.layout !== "table") { const s = el("select", { "aria-label": "グラフにする数値" }, ...t.chart.map(c => new Option("グラフにする数値：" + c.name, c.i, false, c.i === t.value))); s.style.marginTop = "8px"; s.onchange = () => { t.value = +s.value; changed(); }; o.append(s); }
    if (t.layout !== "chart") o.append(el("div", { className: "cols", role: "group", "aria-label": "入れる列" }, ...t.head.map((h, k) => check(h || `${k + 1}列目`, t.use.has(k), (x, i) => { if (!x && t.use.size <= 2) { i.checked = true; return say("列は2つ以上必要です。", "ng"); } x ? t.use.add(k) : t.use.delete(k); changed(); }))));
    box.append(o); return box;
  }));
}
function sync() { drawMakes(); drawTables(); drawGroups(); drawTabs(); $("save").disabled = !targets.size; $("save").textContent = targets.size > 1 ? `${targets.size}つまとめて保存する` : "保存する"; }
function drawTabs() {
  $("tabs").replaceChildren(...[...targets].map(k => { const b = html("button", icon(k, 22) + NAME[k], { type: "button", role: "tab", "aria-selected": String(k === tab) }); b.onclick = () => { tab = k; $("before").checked = false; drawTabs(); changed(0); }; return b; }));
}

// ---- 見本を作り直す
const state = () => JSON.stringify({ ...st, mineId: undefined, cover: $("cover").checked, coverText: $("coverText").value, tables: (file?.tables || []).filter(t => t.on).map(t => ({ i: t.i, layout: t.layout, value: t.value, cols: [...t.use] })) });
let timer, turn = 0, notice = "";      // notice: 見本の作り直しが終わったあとに出す知らせ
function changed(delay = 250) { clearTimeout(timer); if (file) timer = setTimeout(refresh, delay); }
async function refresh() {
  const me = ++turn;
  if (!tab) { $("view").replaceChildren(el("p", { textContent: "「作るもの」にチェックを入れてください。" })); $("verdict").textContent = ""; $("notes").replaceChildren(); return say(""); }
  $("view").classList.add("busy"); say("見本を作っています", "busy");
  try {
    await start();
    const old = $("before").checked, r = old ? await call("original") : await call("render", tab, state());
    if (me !== turn) return;
    show(r.view); verdict(old ? null : r.report); say(notice); notice = "";
  } catch (e) { if (me === turn) { say(e.message, "ng"); } } finally { if (me === turn) $("view").classList.remove("busy"); }
}
function show(v) {
  const top = document.querySelector("main").scrollTop;
  $("view").className = v.pages?.length > 1 ? "many" : "";
  $("view").replaceChildren(...(v.pages ? [v.note && el("p", { className: "cap", textContent: v.note }), ...v.pages.map(p => html("div", p).firstChild)].filter(Boolean)
    : v.sheets ? v.sheets.flatMap(s => [el("p", { className: "cap", textContent: s.name + (s.note ? `（${s.note}）` : "") }), html("div", s.html, { className: "sheetbox", tabIndex: 0 })])
    : v.images ? [el("div", { className: "imgs" }, ...v.images.map((u, i) => el("img", { src: u, alt: `${i + 1}枚目` })))]
    : [el("iframe", { srcdoc: v.html, title: "Webページの見本", sandbox: "" })]));
  document.querySelector("main").scrollTop = top;
}
function verdict(r) {
  const box = $("verdict"); box.className = ""; $("notes").replaceChildren();
  if (!r) return box.textContent = "変更前のおおまかな表示です。";
  box.textContent = r.missing.length ? `本文の一部（${r.missing.length}件）が引き継がれていません。このままでは保存できません。` : "本文の照合：抜けはありません。"; if (r.missing.length) box.className = "ng";
  const li = a => el("ul", {}, ...a.map(t => el("li", { textContent: t })));
  if (r.missing.length) $("notes").append(li(r.missing));
  if (r.warnings.length) $("notes").append(el("strong", { textContent: "目で確かめてほしい点" }), li(r.warnings));
  if (r.removed.length) $("notes").append(el("details", {}, el("summary", { textContent: `消した文字と画像（${r.removed.length}件）` }), li(r.removed.map(x => `スライド${x.slide}「${x.text}」（${x.reason}）`))));
}

// ---- ファイルを入れる
async function open(f) {
  if (!f) return;
  if (!/\.(xlsx|xlsm|pptx|docx)$/i.test(f.name)) return say("Excel（.xlsx）、PowerPoint（.pptx）、Word（.docx）を選んでください。古い形式は、保存し直すと使えます。", "ng");
  if (f.size > 50 * 1024 * 1024) return say("50MBまでのファイルを選んでください。", "ng");
  const me = ++turn; say(engine ? "ファイルを読んでいます" : "準備をしています。初回は約16MB読み込みます", "busy");
  try {
    await start(); const r = await call("open", f.name, await f.arrayBuffer());
    if (me !== turn) return;
    file = { ...r, tables: (r.tables || []).map(t => ({ ...t, on: true, layout: "table", value: t.chart[0]?.i ?? null, use: new Set(t.head.map((_, k) => k)) })) };
    targets = new Set([r.kind]); tab = r.kind; $("before").checked = false; $("cover").checked = false; $("coverText").value = file.tables[0]?.title || "";
    $("drop").hidden = true; $("current").hidden = false; $("curIcon").innerHTML = icon(r.kind, 34); $("curName").textContent = f.name;
    $("empty").hidden = true; $("stage").hidden = false; document.body.classList.add("loaded"); document.body.dataset.view = "stage";
    sync(); refresh();
  } catch (e) { if (me === turn) say(e.message, "ng"); }
}
for (const k of ["excel", "ppt", "word"]) {
  const b = html("button", icon(k, 46) + `<span>${NAME[k]}</span>`, { type: "button" }); b.onclick = () => $("file").click(); $("pick").append(b);
  const s = html("button", icon(k, 34) + `<span>${NAME[k]}の<br>サンプルで試す</span>`, { type: "button" }), ext = { excel: "xlsx", ppt: "pptx", word: "docx" }[k];
  s.onclick = async () => { say("サンプルを読み込んでいます", "busy"); const r = await fetch(`sample.${ext}?v=${V}`).catch(() => ({})); r.ok ? open(new File([await r.arrayBuffer()], "サンプル." + ext)) : say("サンプルを読み込めませんでした。", "ng"); }; $("samples").append(s);
}
$("change").onclick = () => $("file").click();
$("file").onchange = e => { open(e.target.files[0]); e.target.value = ""; };
let depth = 0;
addEventListener("dragenter", e => { e.preventDefault(); depth++; document.body.classList.add("over"); });
addEventListener("dragleave", () => { if (--depth <= 0) { depth = 0; document.body.classList.remove("over"); } });
addEventListener("dragover", e => e.preventDefault());
addEventListener("drop", e => { e.preventDefault(); depth = 0; document.body.classList.remove("over"); open(e.dataTransfer.files[0]); });
$("sheet").onsubmit = e => e.preventDefault();
$("before").onchange = () => changed(0);
$("cover").onchange = () => { $("coverText").hidden = !$("cover").checked; changed(); };
$("coverText").oninput = () => changed(500);
$("format").append(...DATA.formats.map(f => new Option(f))); $("format").onchange = () => { st.format = $("format").value; changed(); };
$("views").onclick = e => { if (e.target.dataset.view) document.body.dataset.view = e.target.dataset.view; };

// ---- 保存
function download(name, data, type = "application/octet-stream") { const u = URL.createObjectURL(new Blob([data], { type })), a = el("a", { href: u, download: name }); document.body.append(a); a.click(); a.remove(); setTimeout(() => URL.revokeObjectURL(u), 60000); }
$("save").onclick = async () => {
  $("save").disabled = true; say("保存するファイルを作っています", "busy");
  try { const r = await call("save", JSON.stringify([...targets]), state()); download(r.name, r.data); say(`「${r.name}」を保存しました。元のファイルは変わっていません。`); } catch (e) { say(e.message, "ng"); } finally { $("save").disabled = !targets.size; }
};

// ---- マイデザイン
async function register(theme, name) { const m = { id: "my" + Date.now(), name, theme: { ...theme, name } }; mine = [...mine, m].slice(-12); const ok = store(); Object.assign(st, { custom: m.theme, mineId: m.id, set: {}, accent: null, background: null, strong: null, size: "ふつう", space: "ふつう" }); drawBases(); drawGroups(); notice = ok ? `「${name}」を登録しました。次からも選べます。` : "この画面を閉じるまで使えます。残すには、ファイルに書き出してください。"; if (!file) { say(notice); notice = ""; } changed(0); }
const design = async fn => { say("準備をしています", "busy"); try { await start(); await fn(); } catch (e) { say(e.message, "ng"); } };
const named = () => $("myName").value.trim() || "マイデザイン";
$("keep").onclick = () => design(async () => register(JSON.parse(await call("exportDesign", state(), named())), named()));
$("exportD").onclick = () => design(async () => { download(named() + ".json", await call("exportDesign", state(), named()), "application/json"); say("デザインを書き出しました。"); });
$("importD").onclick = () => $("designFile").click();
$("designFile").onchange = e => { const f = e.target.files[0]; e.target.value = ""; if (f) design(async () => { const t = JSON.parse(await call("importDesign", await f.text())); register(t, t.name); }); };

// ---- 使い方・アプリとして使う
$("about").onclick = () => $("aboutBox").showModal();
if ("serviceWorker" in navigator) {
  navigator.serviceWorker.register("sw.js").catch(() => {});
  navigator.serviceWorker.addEventListener("message", ({ data }) => { $("prepare").textContent = data === "ready" ? "準備できました" : "もう一度試す"; $("prepare").disabled = data === "ready"; });
  $("prepare").onclick = async () => { $("prepare").disabled = true; $("prepare").textContent = "保存しています…"; (await navigator.serviceWorker.ready).active.postMessage("prepare"); };
} else $("prepare").hidden = true;
let ask;
addEventListener("beforeinstallprompt", e => { e.preventDefault(); ask = e; $("installBtn").hidden = false; });
$("installBtn").onclick = async () => { ask.prompt(); await ask.userChoice; $("installBtn").hidden = true; };
if ("launchQueue" in window) launchQueue.setConsumer(async p => { if (p.files?.length) open(await p.files[0].getFile()); });
if (/Instagram|FBAN|FBAV|Line\//i.test(navigator.userAgent)) $("inapp").hidden = false;
drawBases(); drawMakes(); drawGroups();
