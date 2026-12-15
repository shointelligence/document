/**
 * slides.js
 * スライド編集：スライドの追加・並べ替え、プレビュー（16:9）、.pptx / 編集用 .json への保存。
 * 箇条書きのリンクは「表示名 (URL)」の形で .pptx に残ります。
 */

import { el } from "./dom.js";
import { parseInline, appendInlines } from "./markdown.js";
import { buildPptx } from "./office.js";
import { downloadTextFile, downloadBytes, buildFileName } from "./fileManager.js";

const PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation";

/** 1行の箇条書きを、リンクを残した素のテキストにする（.pptx用） */
function plainLine(line) {
  return parseInline(line)
    .map((part) => (part.type === "link" ? `${part.text} (${part.url})` : part.text))
    .join("");
}

const bulletLines = (text) => text.split("\n").map((s) => s.trim()).filter(Boolean);

/**
 * スライドエディタを作る。
 * @param {{root: HTMLElement, toast: (msg: string) => void}} options
 */
export function createSlideEditor({ root, toast }) {
  const q = (sel) => root.querySelector(sel);
  const titleInput = q('[data-role="title"]');
  const extSelect = q('[data-role="ext"]');
  const listEl = q('[data-role="list"]');
  const sTitle = q('[data-role="s-title"]');
  const sBody = q('[data-role="s-body"]');
  const stage = q('[data-role="stage"]');
  const counter = q('[data-role="counter"]');
  const status = q('[data-role="status"]');

  let slides = [{ title: "", bullets: "" }];
  let index = 0;
  let savedSnapshot = "";

  const snapshot = () => JSON.stringify({ title: titleInput.value, slides });
  const isDirty = () => snapshot() !== savedSnapshot;
  const current = () => slides[index];

  function updateStatus() {
    status.textContent = isDirty() ? "● 未保存の変更があります" : "✓ 保存済み";
  }

  function renderList() {
    listEl.replaceChildren(
      ...slides.map((slide, i) =>
        el(
          "button",
          {
            type: "button",
            class: "slide-thumb" + (i === index ? " is-active" : ""),
            onclick: () => select(i),
          },
          el("span", { class: "thumb-no" }, String(i + 1)),
          el("span", { class: "thumb-title" }, slide.title || "（無題）")
        )
      )
    );
  }

  function renderStage() {
    const slide = current();
    const body = el("ul", { class: "stage-bullets" });
    for (const line of bulletLines(slide.bullets)) {
      const li = el("li");
      appendInlines(li, parseInline(line));
      body.appendChild(li);
    }
    stage.replaceChildren(
      el("div", { class: "stage-inner" }, el("h2", { class: "stage-title" }, slide.title || "（タイトル未入力）"), body)
    );
    counter.textContent = `${index + 1} / ${slides.length}`;
  }

  function refresh() {
    renderList();
    renderStage();
    updateStatus();
  }

  function select(i) {
    index = Math.max(0, Math.min(slides.length - 1, i));
    sTitle.value = current().title;
    sBody.value = current().bullets;
    refresh();
  }

  function save() {
    const ext = extSelect.value;
    const name = buildFileName(titleInput.value, ext);
    if (ext === ".pptx") {
      const data = slides.map((s) => ({
        title: s.title.trim(),
        bullets: bulletLines(s.bullets).map(plainLine),
      }));
      downloadBytes(buildPptx(data), name, PPTX_MIME);
    } else {
      downloadTextFile(JSON.stringify({ type: "slides", title: titleInput.value, slides }, null, 2), name);
    }
    savedSnapshot = snapshot();
    updateStatus();
    toast(`「${name}」を保存しました`);
  }

  function open(doc) {
    titleInput.value = doc.title || "";
    slides = doc.slides?.length ? doc.slides.map((s) => ({ title: s.title || "", bullets: s.bullets || "" })) : [{ title: "", bullets: "" }];
    extSelect.value = doc.ext || ".pptx";
    index = 0;
    select(0);
    savedSnapshot = doc.dirty ? "" : snapshot();
    updateStatus();
  }

  sTitle.addEventListener("input", () => {
    current().title = sTitle.value;
    refresh();
  });
  sBody.addEventListener("input", () => {
    current().bullets = sBody.value;
    refresh();
  });
  titleInput.addEventListener("input", updateStatus);

  q('[data-action="add-slide"]').addEventListener("click", () => {
    slides.splice(index + 1, 0, { title: "", bullets: "" });
    select(index + 1);
    sTitle.focus();
  });
  q('[data-action="del-slide"]').addEventListener("click", () => {
    if (slides.length === 1) {
      slides[0] = { title: "", bullets: "" };
    } else {
      if (!confirm("このスライドを削除しますか？")) return;
      slides.splice(index, 1);
    }
    select(Math.min(index, slides.length - 1));
  });
  q('[data-action="move-up"]').addEventListener("click", () => {
    if (index === 0) return;
    [slides[index - 1], slides[index]] = [slides[index], slides[index - 1]];
    select(index - 1);
  });
  q('[data-action="move-down"]').addEventListener("click", () => {
    if (index >= slides.length - 1) return;
    [slides[index + 1], slides[index]] = [slides[index], slides[index + 1]];
    select(index + 1);
  });
  q('[data-action="prev"]').addEventListener("click", () => select(index - 1));
  q('[data-action="next"]').addEventListener("click", () => select(index + 1));
  q('[data-action="save"]').addEventListener("click", save);
  q('[data-action="clear"]').addEventListener("click", () => {
    if (!confirm("すべてのスライドを消去します。よろしいですか？")) return;
    slides = [{ title: "", bullets: "" }];
    select(0);
  });

  return {
    open,
    save,
    isDirty,
    openJson(data) {
      open({ title: data.title, slides: data.slides, ext: ".json", dirty: false });
    },
  };
}
