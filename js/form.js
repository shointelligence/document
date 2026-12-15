/**
 * form.js
 * フォーム作成：質問の追加・並べ替え、プレビュー、回答用 .html の書き出し、編集用 .json への保存。
 * 回答用 .html は相手がブラウザで開いて回答し、回答ファイル（.txt）をダウンロードして返送する方式です
 * （サーバーを使わないため、回答はあなたのサーバーに届きません）。
 */

import { el } from "./dom.js";
import { downloadTextFile, buildFileName } from "./fileManager.js";

export const FORM_CSS = `
.fw-page{margin:0;min-height:100vh;background:#f3f5fb;color:#1c1f2b;font-family:"Hiragino Sans","Yu Gothic UI","Meiryo","Noto Sans JP",system-ui,sans-serif;padding:24px 12px}
.fw-app{max-width:680px;margin:0 auto}
.fw-card{background:#fff;color:#1c1f2b;border-radius:16px;padding:28px 26px;box-shadow:0 12px 34px rgba(28,31,60,.08)}
.fw-title{margin:0 0 .4em;font-size:1.6rem;line-height:1.3}
.fw-desc{margin:0 0 1.4em;color:#6b7187;line-height:1.8;white-space:pre-wrap}
.fw-q{border:0;margin:0 0 1.4em;padding:0;min-width:0}
.fw-label{font-weight:700;margin-bottom:.5em;padding:0}
.fw-input{width:100%;padding:.6rem .8rem;font:inherit;color:inherit;background:#fff;border:1px solid #d8dce8;border-radius:10px}
.fw-input:focus{outline:none;border-color:#5b5bd6;box-shadow:0 0 0 4px rgba(91,91,214,.2)}
.fw-choice{display:block;padding:.35rem 0;cursor:pointer}
.fw-error{color:#c2473b;font-size:.85rem;min-height:1em;margin:.3em 0 0}
.fw-req{color:#c2473b;margin-left:.2em}
.fw-submit{margin-top:.6em;padding:.75rem 1.6rem;font:inherit;font-weight:600;color:#fff;background:linear-gradient(135deg,#5b5bd6,#2fb6e8);border:0;border-radius:999px;cursor:pointer}
.fw-submit:disabled{opacity:.55;cursor:not-allowed}
.fw-done{text-align:center;padding:2rem 0;line-height:1.9}
`;

/**
 * フォームを描画する。外部の変数を参照しない自己完結した関数です（回答用HTMLにそのまま埋め込むため）。
 * @param {HTMLElement} container
 * @param {{title: string, description: string, questions: Array<{type: string, label: string, required: boolean, options: string[]}>}} form
 * @param {{preview?: boolean}} options preview のとき送信は無効
 */
export function buildFormUI(container, form, options) {
  var preview = !!(options && options.preview);
  var questions = form.questions || [];
  container.textContent = "";

  var card = document.createElement("div");
  card.className = "fw-card";
  var title = document.createElement("h1");
  title.className = "fw-title";
  title.textContent = form.title || "無題のフォーム";
  card.appendChild(title);
  if (form.description) {
    var desc = document.createElement("p");
    desc.className = "fw-desc";
    desc.textContent = form.description;
    card.appendChild(desc);
  }

  var formEl = document.createElement("form");
  formEl.noValidate = true;
  var errors = [];

  questions.forEach(function (q, i) {
    var wrap = document.createElement("fieldset");
    wrap.className = "fw-q";
    var legend = document.createElement("legend");
    legend.className = "fw-label";
    legend.textContent = (i + 1) + ". " + (q.label || "（質問）");
    if (q.required) {
      var req = document.createElement("span");
      req.className = "fw-req";
      req.textContent = "*";
      legend.appendChild(req);
    }
    wrap.appendChild(legend);

    var name = "q" + i;
    if (q.type === "short" || q.type === "long") {
      var input = document.createElement(q.type === "long" ? "textarea" : "input");
      input.name = name;
      input.className = "fw-input";
      if (q.type === "long") input.rows = 4;
      else input.type = "text";
      wrap.appendChild(input);
    } else {
      (q.options || []).forEach(function (opt) {
        var label = document.createElement("label");
        label.className = "fw-choice";
        var choice = document.createElement("input");
        choice.type = q.type === "multi" ? "checkbox" : "radio";
        choice.name = name;
        choice.value = opt;
        label.appendChild(choice);
        label.appendChild(document.createTextNode(" " + opt));
        wrap.appendChild(label);
      });
    }

    var error = document.createElement("p");
    error.className = "fw-error";
    wrap.appendChild(error);
    errors[i] = error;
    formEl.appendChild(wrap);
  });

  function valueOf(q, i) {
    var name = "q" + i;
    if (q.type === "short" || q.type === "long") return formEl.elements[name].value.trim();
    var checked = Array.prototype.slice.call(formEl.querySelectorAll('input[name="' + name + '"]:checked'));
    return checked.map(function (c) { return c.value; }).join(", ");
  }

  var submit = document.createElement("button");
  submit.type = "submit";
  submit.className = "fw-submit";
  submit.disabled = preview;
  submit.textContent = preview ? "（プレビューのため送信できません）" : "回答を送信（回答ファイルを保存）";
  formEl.appendChild(submit);

  formEl.addEventListener("submit", function (event) {
    event.preventDefault();
    if (preview) return;
    var ok = true;
    questions.forEach(function (q, i) {
      errors[i].textContent = "";
      if (q.required && valueOf(q, i) === "") {
        errors[i].textContent = "この質問は必須です";
        ok = false;
      }
    });
    if (!ok) return;

    var stamp = new Date().toISOString().slice(0, 19).replace(/[:T]/g, "-");
    var lines = [form.title || "無題のフォーム", "回答日時: " + new Date().toLocaleString("ja-JP"), ""];
    questions.forEach(function (q, i) {
      lines.push("■ " + (q.label || "質問" + (i + 1)));
      lines.push(valueOf(q, i) || "（未回答）");
      lines.push("");
    });
    var safeTitle = (form.title || "フォーム").replace(/[\\/:*?"<>|]/g, "_");
    var blob = new Blob([lines.join("\n")], { type: "text/plain;charset=utf-8" });
    var url = URL.createObjectURL(blob);
    var a = document.createElement("a");
    a.href = url;
    a.download = "回答_" + safeTitle + "_" + stamp + ".txt";
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 1000);

    var done = document.createElement("div");
    done.className = "fw-done";
    done.textContent = "回答ありがとうございました。ダウンロードされた回答ファイルをお送りください。";
    container.querySelector(".fw-card").replaceChildren(title, done);
  });

  card.appendChild(formEl);
  var app = document.createElement("div");
  app.className = "fw-app";
  app.appendChild(card);
  container.appendChild(app);
}

/** 回答用HTML（単独で開ける1ファイル）を作る */
export function formHtml(form) {
  const escapeHtml = (s) =>
    String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
  const data = JSON.stringify({ type: "form", ...form }).replace(/</g, "\\u003c");
  return (
    `<!DOCTYPE html>\n<html lang="ja"><head><meta charset="UTF-8">` +
    `<meta name="viewport" content="width=device-width, initial-scale=1.0">` +
    `<title>${escapeHtml(form.title || "無題のフォーム")}</title>` +
    `<style>${FORM_CSS}</style></head><body class="fw-page">` +
    `<main id="app"></main>` +
    `<script type="application/json" id="form-data">${data}</script>` +
    `<script>(${buildFormUI.toString()})(document.getElementById("app"), ` +
    `JSON.parse(document.getElementById("form-data").textContent), { preview: false });</script>` +
    `</body></html>`
  );
}

/** 回答用HTMLに埋め込まれたフォーム定義を読み取る（無ければ null） */
export function parseFormHtml(text) {
  const match = /<script type="application\/json" id="form-data">([\s\S]*?)<\/script>/.exec(text);
  if (!match) return null;
  try {
    const data = JSON.parse(match[1]);
    return data.type === "form" ? data : null;
  } catch {
    return null;
  }
}

let styleInstalled = false;
function installStyle() {
  if (styleInstalled) return;
  const style = document.createElement("style");
  style.textContent = FORM_CSS;
  document.head.appendChild(style);
  styleInstalled = true;
}

const TYPE_LABELS = [
  ["short", "短い回答"],
  ["long", "長い回答"],
  ["single", "単一選択"],
  ["multi", "複数選択"],
];

/**
 * フォームエディタを作る。
 * @param {{root: HTMLElement, toast: (msg: string) => void}} options
 */
export function createFormEditor({ root, toast }) {
  installStyle();
  const q = (sel) => root.querySelector(sel);
  const titleInput = q('[data-role="title"]');
  const descInput = q('[data-role="desc"]');
  const extSelect = q('[data-role="ext"]');
  const listEl = q('[data-role="questions"]');
  const previewEl = q('[data-role="preview"]');
  const status = q('[data-role="status"]');

  let questions = [];
  let savedSnapshot = "";

  const toForm = () => ({
    title: titleInput.value.trim(),
    description: descInput.value.trim(),
    questions: questions.map((item) => ({
      type: item.type,
      label: item.label.trim(),
      required: item.required,
      options: item.optionsText.split("\n").map((s) => s.trim()).filter(Boolean),
    })),
  });
  const snapshot = () => JSON.stringify({ title: titleInput.value, description: descInput.value, questions });
  const isDirty = () => snapshot() !== savedSnapshot;

  function updateStatus() {
    status.textContent = isDirty() ? "● 未保存の変更があります" : "✓ 保存済み";
  }

  function refresh() {
    buildFormUI(previewEl, toForm(), { preview: true });
    updateStatus();
  }

  function move(i, delta) {
    const j = i + delta;
    if (j < 0 || j >= questions.length) return;
    [questions[i], questions[j]] = [questions[j], questions[i]];
    renderList();
    refresh();
  }

  function cardNode(item, i) {
    const typeSelect = el(
      "select",
      { class: "q-type", "aria-label": "質問の種類" },
      ...TYPE_LABELS.map(([value, label]) => el("option", { value, selected: value === item.type }, label))
    );
    typeSelect.addEventListener("change", () => {
      item.type = typeSelect.value;
      renderList();
      refresh();
    });

    const label = el("input", { type: "text", class: "q-label", placeholder: "質問文", value: item.label });
    label.addEventListener("input", () => {
      item.label = label.value;
      refresh();
    });

    const required = el("input", { type: "checkbox", checked: item.required });
    required.addEventListener("change", () => {
      item.required = required.checked;
      refresh();
    });

    const options = el("textarea", { class: "q-options", rows: 3, placeholder: "選択肢（1行に1つ）" });
    options.value = item.optionsText;
    options.addEventListener("input", () => {
      item.optionsText = options.value;
      refresh();
    });

    const hasOptions = item.type === "single" || item.type === "multi";
    return el(
      "div",
      { class: "q-card" },
      el(
        "div",
        { class: "q-head" },
        el("span", { class: "q-no" }, String(i + 1)),
        typeSelect,
        el("label", { class: "q-req" }, required, " 必須"),
        el(
          "div",
          { class: "q-tools" },
          el("button", { type: "button", class: "icon-btn", title: "上へ", onclick: () => move(i, -1) }, "↑"),
          el("button", { type: "button", class: "icon-btn", title: "下へ", onclick: () => move(i, 1) }, "↓"),
          el(
            "button",
            {
              type: "button",
              class: "icon-btn danger",
              title: "削除",
              onclick: () => {
                questions.splice(i, 1);
                renderList();
                refresh();
              },
            },
            "✕"
          )
        )
      ),
      label,
      hasOptions ? options : null
    );
  }

  function renderList() {
    listEl.replaceChildren(...questions.map((item, i) => cardNode(item, i)));
  }

  function open(doc) {
    titleInput.value = doc.title || "";
    descInput.value = doc.description || "";
    extSelect.value = doc.ext || ".html";
    questions = (doc.questions || []).map((item) => ({
      type: item.type || "short",
      label: item.label || "",
      required: !!item.required,
      optionsText: (item.options || []).join("\n"),
    }));
    if (questions.length === 0) questions.push({ type: "short", label: "", required: false, optionsText: "" });
    renderList();
    refresh();
    savedSnapshot = doc.dirty ? "" : snapshot();
    updateStatus();
  }

  function save() {
    const ext = extSelect.value;
    const name = buildFileName(titleInput.value, ext);
    const form = toForm();
    if (ext === ".html") downloadTextFile(formHtml(form), name);
    else downloadTextFile(JSON.stringify({ type: "form", ...form }, null, 2), name);
    savedSnapshot = snapshot();
    updateStatus();
    toast(`「${name}」を保存しました`);
  }

  titleInput.addEventListener("input", refresh);
  descInput.addEventListener("input", refresh);
  q('[data-action="add-q"]').addEventListener("click", () => {
    questions.push({ type: "short", label: "", required: false, optionsText: "" });
    renderList();
    refresh();
    listEl.querySelector(".q-card:last-child .q-label")?.focus();
  });
  q('[data-action="save"]').addEventListener("click", save);
  q('[data-action="clear"]').addEventListener("click", () => {
    if (!confirm("フォームの内容をすべて消去します。よろしいですか？")) return;
    open({ title: "", description: "", questions: [] });
  });

  return {
    open,
    save,
    isDirty,
    openJson(data) {
      open({ ...data, ext: ".json", dirty: false });
    },
    openHtml(data) {
      open({ ...data, ext: ".html", dirty: false });
    },
  };
}
