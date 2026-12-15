/**
 * app.js
 * ホーム画面と各エディタ（文書・スプレッドシート・スライド・フォーム）の切り替え、
 * 文書の読み書き、統計・プレビュー・テーマ切り替え。
 * 状態はすべてメモリ上のみで保持し、Cookie / Web Storage は使用しません。
 */

import { parseMarkdown, renderPreview, findLinkAt } from "./markdown.js";
import { drawChart } from "./chart.js";
import { exportDocx } from "./exporter.js";
import {
  readTextFile,
  readDocxText,
  downloadTextFile,
  buildFileName,
  stripExtension,
  enableUnsavedWarning,
} from "./fileManager.js";
import { initSuggestions } from "./suggestions.js";
import { TEMPLATES } from "./templates.js";
import { createSheetEditor } from "./sheet.js";
import { createSlideEditor } from "./slides.js";
import { createFormEditor, parseFormHtml } from "./form.js";
import { el } from "./dom.js";

const $ = (id) => document.getElementById(id);
const VIEWS = ["home", "doc", "sheet", "slides", "form"];
const views = Object.fromEntries(VIEWS.map((name) => [name, $(`view-${name}`)]));

const els = {
  editor: $("editor"),
  mirror: $("editor-mirror"),
  preview: $("preview"),
  body: $("editor-body"),
  fileName: $("file-name"),
  fileExt: $("file-ext"),
  modeButtons: document.querySelectorAll(".segmented [data-mode]"),
  status: $("status"),
  statChars: $("stat-chars"),
  statCharsNoSpace: $("stat-chars-nospace"),
  statLines: $("stat-lines"),
  statGenko: $("stat-genko"),
  toast: $("toast"),
  modal: $("modal"),
  templateDialog: $("template-dialog"),
  guideDialog: $("guide-dialog"),
  suggestTabs: $("suggest-tabs"),
  suggestList: $("suggest-list"),
  suggestToggle: $("suggest-toggle"),
};

/* ---------- 状態（メモリのみ） ---------- */
const state = {
  currentView: null,
  docSaved: "", // 文書エディタの最後に保存した本文
};

const LEAVE_MESSAGE = "未保存の変更があります。移動しますか？\n（内容は、このページを閉じるまで残ります）";
const isDark = () => document.documentElement.dataset.theme === "dark";

/* ---------- 共通：通知 ---------- */
let toastTimer = null;
function toast(message) {
  els.toast.textContent = message;
  els.toast.classList.add("is-visible");
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => els.toast.classList.remove("is-visible"), 2600);
}

/* ---------- 文書エディタ ---------- */
const isDocDirty = () => els.editor.value !== state.docSaved;

function renderStats() {
  const text = els.editor.value;
  const chars = [...text].length;
  const charsNoSpace = [...text.replace(/\s/g, "")].length;
  const lines = text === "" ? 0 : text.split("\n").length;
  const fmt = (n) => n.toLocaleString("ja-JP");
  els.statChars.textContent = fmt(chars);
  els.statCharsNoSpace.textContent = fmt(charsNoSpace);
  els.statLines.textContent = fmt(lines);
  els.statGenko.textContent = `${(chars / 400).toFixed(1)} 枚`;
}

function renderDocStatus() {
  if (isDocDirty()) els.status.textContent = "● 未保存の変更があります";
  else if (els.editor.value === "") els.status.textContent = "新規ドキュメント";
  else els.status.textContent = "✓ 保存済み";
}

/** 入力欄の背後に同じ文字を重ね、リンクだけ青く表示する */
function renderMirror() {
  const text = els.editor.value;
  const pattern = /\[[^\]\n]+\]\(https?:\/\/[^)\s]+\)|https?:\/\/[^\s<>()[\]「」、。]+|@video\s+https?:\/\/\S+/g;
  const frag = document.createDocumentFragment();
  let last = 0;
  let match;
  while ((match = pattern.exec(text)) !== null) {
    if (match.index > last) frag.append(text.slice(last, match.index));
    const span = document.createElement("span");
    span.className = "lk";
    span.textContent = match[0];
    frag.append(span);
    last = match.index + match[0].length;
  }
  if (last < text.length) frag.append(text.slice(last));
  frag.append(" ");
  els.mirror.replaceChildren(frag);
  els.mirror.scrollTop = els.editor.scrollTop;
}

let previewTimer = null;
function renderPreviewNow() {
  renderPreview(els.preview, parseMarkdown(els.editor.value), {
    drawChart: (canvas, spec) => drawChart(canvas, spec, { dark: isDark() }),
  });
}

function schedulePreview() {
  clearTimeout(previewTimer);
  previewTimer = setTimeout(() => {
    if (els.body.dataset.mode !== "edit") renderPreviewNow();
  }, 150);
}

function refreshDoc() {
  renderStats();
  renderDocStatus();
  renderMirror();
  schedulePreview();
}

function setMode(mode) {
  els.body.dataset.mode = mode;
  for (const button of els.modeButtons) {
    button.setAttribute("aria-pressed", String(button.dataset.mode === mode));
  }
  if (mode !== "edit") renderPreviewNow();
}

function enterDoc({ content = "", name = "", ext = ".md", saved = false }) {
  els.editor.value = content;
  state.docSaved = saved ? content : "";
  els.fileName.value = name;
  els.fileExt.value = ext;
  refreshDoc();
  renderPreviewNow();
  navigate("doc");
}

async function saveDoc() {
  const ext = els.fileExt.value;
  const fileName = buildFileName(els.fileName.value, ext);
  try {
    if (ext === ".docx") await exportDocx(parseMarkdown(els.editor.value), fileName);
    else downloadTextFile(els.editor.value, fileName);
    state.docSaved = els.editor.value;
    refreshDoc();
    toast(`「${fileName}」を保存しました`);
  } catch (error) {
    console.error(error);
    toast("保存に失敗しました");
  }
}

function clearDoc() {
  if (els.editor.value === "") return;
  if (!confirm("本文をすべて消去します。よろしいですか？\n（保存していない内容は元に戻せません）")) return;
  els.editor.value = "";
  refreshDoc();
  els.editor.focus();
}

async function loadDocFile(file) {
  const isDocx = /\.docx$/i.test(file.name);
  try {
    const content = isDocx ? await readDocxText(file) : await readTextFile(file);
    return {
      content,
      name: stripExtension(file.name),
      ext: isDocx ? ".docx" : /\.md$/i.test(file.name) ? ".md" : ".txt",
      saved: true,
    };
  } catch (error) {
    console.error(error);
    toast("ファイルの読み込みに失敗しました");
    return null;
  }
}

/* ---------- 画面遷移 ---------- */
const editors = {
  sheet: createSheetEditor({ root: views.sheet, toast }),
  slides: createSlideEditor({ root: views.slides, toast }),
  form: createFormEditor({ root: views.form, toast }),
};

function isCurrentDirty() {
  if (state.currentView === "doc") return isDocDirty();
  return editors[state.currentView]?.isDirty() ?? false;
}

function saveCurrent() {
  if (state.currentView === "doc") saveDoc();
  else editors[state.currentView]?.save();
}

function handleRoute() {
  const name = location.hash.replace(/^#\//, "");
  const target = VIEWS.includes(name) ? name : "home";
  if (target === state.currentView) return;

  if (state.currentView && state.currentView !== "home" && isCurrentDirty() && !confirm(LEAVE_MESSAGE)) {
    location.hash = `#/${state.currentView}`;
    return;
  }

  state.currentView = target;
  for (const view of VIEWS) views[view].hidden = view !== target;
  document.body.dataset.view = target;
  window.scrollTo(0, 0);
  if (target === "doc") els.editor.focus({ preventScroll: true });
}

function navigate(target) {
  location.hash = target === "home" ? "#/" : `#/${target}`;
  handleRoute();
}

/* ---------- ホームからのファイル読み込み（形式で振り分け） ---------- */
async function openFromHome(file) {
  const lower = file.name.toLowerCase();
  try {
    if (lower.endsWith(".csv")) {
      editors.sheet.openCsv(await readTextFile(file), stripExtension(file.name));
      navigate("sheet");
    } else if (lower.endsWith(".json")) {
      const data = JSON.parse(await readTextFile(file));
      if (data.type === "sheet") {
        editors.sheet.openJson(data);
        navigate("sheet");
      } else if (data.type === "slides") {
        editors.slides.openJson(data);
        navigate("slides");
      } else if (data.type === "form") {
        editors.form.openJson(data);
        navigate("form");
      } else {
        toast("このJSONは編集用データではありません");
      }
    } else if (lower.endsWith(".html")) {
      const data = parseFormHtml(await readTextFile(file));
      if (!data) {
        toast("回答用フォームのHTMLではありません");
        return;
      }
      editors.form.openHtml(data);
      navigate("form");
    } else if (/\.(txt|md|docx)$/i.test(file.name)) {
      const doc = await loadDocFile(file);
      if (doc) enterDoc(doc);
    } else {
      toast("対応形式：.txt / .md / .docx / .csv / .json / .html");
    }
  } catch (error) {
    console.error(error);
    toast("ファイルを開けませんでした");
  }
}

/* ---------- ダイアログ ---------- */
function openTemplateDialog() {
  return new Promise((resolve) => {
    const dialog = els.templateDialog;
    dialog.replaceChildren(
      el(
        "div",
        { class: "modal-form" },
        el("h2", { class: "modal-title" }, "テンプレートから作成"),
        el("p", { class: "form-desc" }, "選んだテンプレートが文書として読み込まれます。"),
        el(
          "div",
          { class: "template-grid" },
          ...TEMPLATES.map((t) =>
            el(
              "button",
              {
                type: "button",
                class: "template-card",
                onclick: () => {
                  dialog.close();
                  resolve(t);
                },
              },
              el("span", { class: "tc-icon", "aria-hidden": "true" }, t.icon),
              el("strong", {}, t.title),
              el("span", { class: "tc-desc" }, t.desc)
            )
          )
        ),
        el(
          "div",
          { class: "modal-actions" },
          el("button", { type: "button", class: "btn ghost", onclick: () => dialog.close() }, "閉じる")
        )
      )
    );
    dialog.addEventListener("close", () => resolve(null), { once: true });
    dialog.showModal();
  });
}

/* ---------- テーマ（メモリのみ） ---------- */
function applyTheme(theme) {
  document.documentElement.dataset.theme = theme;
  const label = theme === "dark" ? "☀ ライト" : "🌙 ダーク";
  for (const button of document.querySelectorAll(".theme-toggle")) button.textContent = label;
  if (state.currentView === "doc" && els.body.dataset.mode !== "edit") renderPreviewNow();
}

const toggleTheme = () => applyTheme(isDark() ? "light" : "dark");

/* ---------- イベント登録 ---------- */

// ホーム
$("new-btn").addEventListener("click", () => enterDoc({ ext: ".md" }));
$("new-sheet-btn").addEventListener("click", () => {
  editors.sheet.open({ title: "", cells: [], ext: ".xlsx", dirty: false });
  navigate("sheet");
});
$("new-slides-btn").addEventListener("click", () => {
  editors.slides.open({ title: "", slides: [], ext: ".pptx", dirty: false });
  navigate("slides");
});
$("new-form-btn").addEventListener("click", () => {
  editors.form.open({ title: "", description: "", questions: [], ext: ".html", dirty: false });
  navigate("form");
});
$("template-btn").addEventListener("click", async () => {
  const t = await openTemplateDialog();
  if (t) enterDoc({ content: t.body, name: t.title, ext: ".md" });
});
$("open-input-home").addEventListener("change", (event) => {
  const file = event.target.files[0];
  event.target.value = "";
  if (file) openFromHome(file);
});

// 文書エディタ
$("open-input").addEventListener("change", async (event) => {
  const file = event.target.files[0];
  event.target.value = "";
  if (!file) return;
  if (isDocDirty() && !confirm("未保存の変更があります。破棄してファイルを開きますか？")) return;
  if (/\.(txt|md|docx)$/i.test(file.name)) {
    const doc = await loadDocFile(file);
    if (doc) enterDoc(doc);
  } else {
    openFromHome(file);
  }
});
$("save-btn").addEventListener("click", saveCurrent);
$("clear-btn").addEventListener("click", clearDoc);
$("guide-btn").addEventListener("click", () => els.guideDialog.showModal());
for (const node of document.querySelectorAll("[data-guide]")) {
  node.addEventListener("click", () => els.guideDialog.showModal());
}
els.guideDialog.querySelector("[data-close]").addEventListener("click", () => els.guideDialog.close());
els.suggestToggle.addEventListener("click", () => {
  const open = els.body.classList.toggle("drawer-open");
  els.suggestToggle.setAttribute("aria-expanded", String(open));
});
for (const button of els.modeButtons) {
  button.addEventListener("click", () => setMode(button.dataset.mode));
}
els.editor.addEventListener("input", refreshDoc);
els.editor.addEventListener("scroll", () => {
  els.mirror.scrollTop = els.editor.scrollTop;
});
// Ctrl（Cmd）＋クリックでリンクを開く
els.editor.addEventListener("click", (event) => {
  if (!(event.ctrlKey || event.metaKey)) return;
  const url = findLinkAt(els.editor.value, els.editor.selectionStart);
  if (url) window.open(url, "_blank", "noopener,noreferrer");
});
els.fileName.addEventListener("keydown", (event) => {
  if (event.key === "Enter") event.preventDefault();
});

// 共通の操作
for (const button of document.querySelectorAll("[data-action='home']")) {
  button.addEventListener("click", () => navigate("home"));
}
for (const button of document.querySelectorAll(".theme-toggle")) {
  button.addEventListener("click", toggleTheme);
}

// Ctrl + S（Mac は Cmd + S）で保存
document.addEventListener("keydown", (event) => {
  if (state.currentView && state.currentView !== "home" && (event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "s") {
    event.preventDefault();
    saveCurrent();
  }
});

// 未保存の変更がある状態でのページ離脱を防止
enableUnsavedWarning(() => state.currentView !== null && state.currentView !== "home" && isCurrentDirty());

// 提案パネル（文書エディタ）
initSuggestions({
  textarea: els.editor,
  modal: els.modal,
  tabsEl: els.suggestTabs,
  listEl: els.suggestList,
  notify: toast,
});

/* ---------- 初期化 ---------- */
applyTheme(window.matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light");
history.replaceState(null, "", location.pathname + location.search);
els.body.classList.add("drawer-open");
els.suggestToggle.setAttribute("aria-expanded", "true");
refreshDoc();
handleRoute();
