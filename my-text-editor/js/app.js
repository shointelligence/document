/**
 * app.js
 * ホーム画面とエディタ画面の切り替え、文書の読み書き、統計・プレビュー・テーマ切り替え。
 * すべての状態はメモリ上のみで保持し、Cookie / Web Storage は使用しません。
 */

import { parseMarkdown, renderPreview } from "./markdown.js";
import { drawChart } from "./chart.js";
import { exportDocx } from "./exporter.js";
import {
  readTextFile,
  readDocxText,
  downloadTextFile,
  buildFileName,
  stripExtension,
  isSupportedFile,
  enableUnsavedWarning,
} from "./fileManager.js";
import { initSuggestions } from "./suggestions.js";
import { TEMPLATES } from "./templates.js";
import { el } from "./dom.js";

const $ = (id) => document.getElementById(id);

const els = {
  viewHome: $("view-home"),
  viewEditor: $("view-editor"),
  homeTheme: $("home-theme-btn"),
  editorTheme: $("editor-theme-btn"),
  newBtn: $("new-btn"),
  templateBtn: $("template-btn"),
  openHome: $("open-input-home"),
  openEditor: $("open-input"),
  backBtn: $("back-btn"),
  guideBtn: $("guide-btn"),
  clearBtn: $("clear-btn"),
  saveBtn: $("save-btn"),
  suggestToggle: $("suggest-toggle"),
  fileName: $("file-name"),
  fileExt: $("file-ext"),
  editor: $("editor"),
  preview: $("preview"),
  body: $("editor-body"),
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
};

/* ---------- 状態（メモリのみ） ---------- */
const state = {
  savedContent: "", // 最後に保存（または開いた）時点の本文
  currentView: null,
};

const LEAVE_MESSAGE =
  "未保存の変更があります。ホームに戻りますか？\n（エディタの内容は、このページを閉じるまで残ります）";

const isDirty = () => els.editor.value !== state.savedContent;
const isDark = () => document.documentElement.dataset.theme === "dark";

/* ---------- 統計・ステータス ---------- */
const GENKO_CHARS_PER_PAGE = 400;

function renderStats() {
  const text = els.editor.value;
  const chars = [...text].length;
  const charsNoSpace = [...text.replace(/\s/g, "")].length;
  const lines = text === "" ? 0 : text.split("\n").length;
  const fmt = (n) => n.toLocaleString("ja-JP");
  els.statChars.textContent = fmt(chars);
  els.statCharsNoSpace.textContent = fmt(charsNoSpace);
  els.statLines.textContent = fmt(lines);
  els.statGenko.textContent = `${(chars / GENKO_CHARS_PER_PAGE).toFixed(1)} 枚`;
}

function renderStatus() {
  if (isDirty()) els.status.textContent = "● 未保存の変更があります";
  else if (els.editor.value === "") els.status.textContent = "新規ドキュメント";
  else els.status.textContent = "✓ 保存済み";
}

function refresh() {
  renderStats();
  renderStatus();
  schedulePreview();
}

let toastTimer = null;
function toast(message) {
  els.toast.textContent = message;
  els.toast.classList.add("is-visible");
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => els.toast.classList.remove("is-visible"), 2600);
}

/* ---------- プレビュー ---------- */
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

function setMode(mode) {
  els.body.dataset.mode = mode;
  for (const button of els.modeButtons) {
    button.setAttribute("aria-pressed", String(button.dataset.mode === mode));
  }
  if (mode !== "edit") renderPreviewNow();
}

/* ---------- テーマ（メモリのみ） ---------- */
function applyTheme(theme) {
  document.documentElement.dataset.theme = theme;
  const label = theme === "dark" ? "☀ ライト" : "🌙 ダーク";
  els.homeTheme.textContent = label;
  els.editorTheme.textContent = label;
  if (els.body.dataset.mode !== "edit") renderPreviewNow();
}

function toggleTheme() {
  applyTheme(isDark() ? "light" : "dark");
}

/* ---------- 画面遷移 ---------- */
function handleRoute() {
  const target = location.hash === "#/editor" ? "editor" : "home";
  if (target === state.currentView) return;

  if (state.currentView === "editor" && target === "home" && isDirty() && !confirm(LEAVE_MESSAGE)) {
    location.hash = "#/editor";
    return;
  }

  state.currentView = target;
  els.viewHome.hidden = target !== "home";
  els.viewEditor.hidden = target !== "editor";
  document.body.dataset.view = target;
  window.scrollTo(0, 0);
  if (target === "editor") els.editor.focus({ preventScroll: true });
}

function navigate(target) {
  location.hash = target === "editor" ? "#/editor" : "#/";
  handleRoute();
}

/* ---------- 文書の読み書き ---------- */
async function loadFile(file) {
  if (!isSupportedFile(file)) {
    toast("対応形式は .txt / .md / .docx です");
    return null;
  }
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

function enterEditor({ content = "", name = "", ext = ".md", saved = false }) {
  els.editor.value = content;
  state.savedContent = saved ? content : "";
  els.fileName.value = name;
  els.fileExt.value = ext;
  refresh();
  renderPreviewNow();
  navigate("editor");
}

async function save() {
  const ext = els.fileExt.value;
  const fileName = buildFileName(els.fileName.value, ext);
  try {
    if (ext === ".docx") await exportDocx(parseMarkdown(els.editor.value), fileName);
    else downloadTextFile(els.editor.value, fileName);
    state.savedContent = els.editor.value;
    refresh();
    toast(`「${fileName}」を保存しました`);
  } catch (error) {
    console.error(error);
    toast("保存に失敗しました");
  }
}

function clearEditor() {
  if (els.editor.value === "") return;
  if (!confirm("本文をすべて消去します。よろしいですか？\n（保存していない内容は元に戻せません）")) return;
  els.editor.value = "";
  refresh();
  els.editor.focus();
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
        el("p", { class: "form-desc" }, "選んだテンプレートがエディタに読み込まれます。"),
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

/* ---------- イベント登録 ---------- */

// ホーム
els.newBtn.addEventListener("click", () => enterEditor({ ext: ".md" }));
els.templateBtn.addEventListener("click", async () => {
  const t = await openTemplateDialog();
  if (t) enterEditor({ content: t.body, name: t.title, ext: ".md" });
});
els.openHome.addEventListener("change", async () => {
  const file = els.openHome.files[0];
  els.openHome.value = "";
  if (!file) return;
  const doc = await loadFile(file);
  if (doc) enterEditor(doc);
});
els.homeTheme.addEventListener("click", toggleTheme);

// エディタ
els.openEditor.addEventListener("change", async () => {
  const file = els.openEditor.files[0];
  els.openEditor.value = "";
  if (!file) return;
  if (isDirty() && !confirm("未保存の変更があります。破棄してファイルを開きますか？")) return;
  const doc = await loadFile(file);
  if (doc) enterEditor(doc);
});
els.backBtn.addEventListener("click", () => navigate("home"));
els.saveBtn.addEventListener("click", save);
els.clearBtn.addEventListener("click", clearEditor);
els.editorTheme.addEventListener("click", toggleTheme);
els.guideBtn.addEventListener("click", () => els.guideDialog.showModal());
document.querySelectorAll("[data-guide]").forEach((node) =>
  node.addEventListener("click", () => els.guideDialog.showModal())
);
els.guideDialog.querySelector("[data-close]").addEventListener("click", () => els.guideDialog.close());
els.suggestToggle.addEventListener("click", () => {
  const open = els.body.classList.toggle("drawer-open");
  els.suggestToggle.setAttribute("aria-expanded", String(open));
});
for (const button of els.modeButtons) {
  button.addEventListener("click", () => setMode(button.dataset.mode));
}

els.editor.addEventListener("input", refresh);
els.fileName.addEventListener("keydown", (event) => {
  if (event.key === "Enter") event.preventDefault();
});

// Ctrl + S（Mac は Cmd + S）で保存
document.addEventListener("keydown", (event) => {
  if (state.currentView === "editor" && (event.ctrlKey || event.metaKey) && event.key.toLowerCase() === "s") {
    event.preventDefault();
    save();
  }
});

// 未保存の変更がある状態でのページ離脱を防止
enableUnsavedWarning(() => state.currentView === "editor" && isDirty());

// 提案パネル
initSuggestions({
  textarea: els.editor,
  modal: els.modal,
  tabsEl: els.suggestTabs,
  listEl: els.suggestList,
  notify: toast,
});

/* ---------- 初期化 ---------- */
applyTheme(window.matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light");
if (location.hash === "#/editor") history.replaceState(null, "", location.pathname + location.search);
els.body.classList.add("drawer-open");
els.suggestToggle.setAttribute("aria-expanded", "true");
refresh();
handleRoute();
