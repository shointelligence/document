/**
 * suggestions.js
 * 「提案」パネル：見出し・箇条書き・URL・画像・動画・グラフ・テンプレートを、カーソル位置に挿入する。
 */

import { isHttpUrl } from "./markdown.js";
import { TEMPLATES } from "./templates.js";
import { el } from "./dom.js";

const CATEGORIES = [
  ["all", "すべて"],
  ["text", "文章"],
  ["media", "画像・動画・URL"],
  ["data", "グラフ"],
  ["template", "テンプレート"],
];

const IMAGE_TYPES = ["image/png", "image/jpeg", "image/gif", "image/webp"];
const MAX_IMAGE_BYTES = 2 * 1024 * 1024;

/** [表示名](URL) や ![代替](URL) を壊す文字を取り除く */
const cleanLabel = (text) => text.trim().replace(/[[\]()\n]/g, "");

function requireHttp(url) {
  const value = url.trim();
  if (!isHttpUrl(value)) throw new Error("URLは https:// で始まる形式で入力してください");
  return value;
}

function readAsDataUrl(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result);
    reader.onerror = () => reject(new Error("画像を読み込めませんでした"));
    reader.readAsDataURL(file);
  });
}

const SUGGESTIONS = [
  {
    id: "heading",
    cat: "text",
    icon: "H",
    title: "見出し",
    desc: "章立てに使う見出しを挿入します。",
    fields: [
      {
        name: "level",
        label: "レベル",
        type: "select",
        options: [
          ["1", "大見出し（#）"],
          ["2", "中見出し（##）"],
          ["3", "小見出し（###）"],
        ],
        default: "2",
      },
      { name: "text", label: "見出しの文字", type: "text", required: true },
    ],
    build: (v) => `${"#".repeat(Number(v.level))} ${v.text.trim()}`,
  },
  {
    id: "list",
    cat: "text",
    icon: "•",
    title: "箇条書き",
    desc: "1行に1項目ずつ入力すると、まとめて箇条書きになります。",
    fields: [{ name: "items", label: "項目（1行に1つ）", type: "textarea", required: true }],
    build: (v) =>
      v.items
        .split("\n")
        .map((s) => s.trim())
        .filter(Boolean)
        .map((s) => `- ${s}`)
        .join("\n"),
  },
  {
    id: "hr",
    cat: "text",
    icon: "―",
    title: "区切り線",
    desc: "話題の切れ目に入れる横線です。",
    fields: [],
    build: () => "---",
  },
  {
    id: "link",
    cat: "media",
    icon: "🔗",
    title: "URL（リンク）",
    desc: "文中から参照できるリンクを挿入します。",
    fields: [
      { name: "title", label: "表示名", type: "text", required: true, placeholder: "例：公式サイト" },
      { name: "url", label: "URL", type: "text", required: true, placeholder: "https://example.com" },
    ],
    build: (v) => `[${cleanLabel(v.title)}](${requireHttp(v.url)})`,
  },
  {
    id: "image-url",
    cat: "media",
    icon: "🖼️",
    title: "画像（URL）",
    desc: "ウェブ上の画像をURLで指定します。プレビューに表示されます。",
    fields: [
      { name: "alt", label: "説明（代替テキスト）", type: "text", placeholder: "例：完成イメージ" },
      { name: "url", label: "画像のURL", type: "text", required: true, placeholder: "https://…/image.png" },
    ],
    build: (v) => `![${cleanLabel(v.alt)}](${requireHttp(v.url)})`,
    hint: "※ .docx に書き出すとき、外部画像は埋め込まれずリンクになります。",
  },
  {
    id: "image-file",
    cat: "media",
    icon: "📷",
    title: "画像（ファイル）",
    desc: "パソコン内の画像を選ぶと、文書の中に埋め込まれます。",
    fields: [
      { name: "alt", label: "説明（代替テキスト）", type: "text" },
      { name: "file", label: "画像ファイル", type: "file", accept: "image/png,image/jpeg,image/gif,image/webp", required: true },
    ],
    async build(v) {
      const file = v.file;
      if (!IMAGE_TYPES.includes(file.type)) throw new Error("PNG / JPEG / GIF / WebP の画像を選んでください");
      if (file.size > MAX_IMAGE_BYTES) throw new Error("画像は2MB以下にしてください（文書が重くなるため）");
      const dataUrl = await readAsDataUrl(file);
      return `![${cleanLabel(v.alt)}](${dataUrl})`;
    },
    hint: "※ 画像はファイル内にそのまま埋め込まれます（2MBまで）。",
  },
  {
    id: "video",
    cat: "media",
    icon: "🎬",
    title: "動画",
    desc: "YouTube・Vimeo・動画ファイルのURLを挿入します。YouTubeはサムネイル付きで表示されます。",
    fields: [
      { name: "url", label: "動画のURL", type: "text", required: true, placeholder: "https://www.youtube.com/watch?v=…" },
      { name: "title", label: "タイトル", type: "text", placeholder: "例：製品デモ" },
    ],
    build: (v) => {
      const title = v.title.trim().replace(/\s+/g, " ");
      return `@video ${requireHttp(v.url)}${title ? " " + title : ""}`;
    },
  },
  {
    id: "chart",
    cat: "data",
    icon: "📊",
    title: "グラフ",
    desc: "棒・折れ線・円グラフを、数値の入力だけで作成します。",
    fields: [
      {
        name: "type",
        label: "種類",
        type: "select",
        options: [
          ["bar", "棒グラフ"],
          ["line", "折れ線グラフ"],
          ["pie", "円グラフ"],
        ],
        default: "bar",
      },
      { name: "title", label: "グラフのタイトル", type: "text", placeholder: "例：月別売上（万円）" },
      { name: "labels", label: "項目名（カンマ区切り）", type: "text", required: true, placeholder: "4月, 5月, 6月" },
      { name: "values", label: "数値（カンマ区切り・桁区切りなし）", type: "text", required: true, placeholder: "120, 150, 180" },
    ],
    build(v) {
      const labels = v.labels.split(/[,、，]/).map((s) => s.trim()).filter(Boolean);
      const values = v.values.split(/[,、，]/).map((s) => s.trim()).filter(Boolean);
      if (labels.length === 0 || labels.length !== values.length) {
        throw new Error("項目名と数値の個数を同じにしてください");
      }
      if (values.some((x) => !Number.isFinite(Number(x)))) {
        throw new Error("数値は数字で入力してください（例：1200 は可、1,200 は不可）");
      }
      return [
        "```chart",
        `type: ${v.type}`,
        `title: ${v.title.trim()}`,
        `labels: ${labels.join(", ")}`,
        `values: ${values.join(", ")}`,
        "```",
      ].join("\n");
    },
  },
];

/** テキストをカーソル位置に挿入する（行頭でなければ改行を入れる） */
export function insertAtCursor(textarea, text) {
  const { selectionStart: start, selectionEnd: end, value } = textarea;
  const needsBreak = start > 0 && value[start - 1] !== "\n";
  const chunk = (needsBreak ? "\n" : "") + text + "\n";
  textarea.focus();
  textarea.setRangeText(chunk, start, end, "end");
  textarea.dispatchEvent(new Event("input", { bubbles: true }));
}

function renderField(field) {
  const id = `field-${field.name}`;
  let input;
  if (field.type === "select") {
    input = el(
      "select",
      { id, name: field.name },
      ...field.options.map(([value, label]) =>
        el("option", { value, selected: value === field.default }, label)
      )
    );
  } else if (field.type === "textarea") {
    input = el("textarea", { id, name: field.name, rows: 5, placeholder: field.placeholder });
  } else {
    input = el("input", {
      id,
      name: field.name,
      type: field.type === "file" ? "file" : "text",
      accept: field.accept,
      placeholder: field.placeholder,
      autocomplete: "off",
      required: field.required,
    });
  }
  return el(
    "label",
    { class: "field", for: id },
    el("span", { class: "field-label" }, field.label),
    input,
    field.hint ? el("span", { class: "field-hint" }, field.hint) : null
  );
}

function collectValues(form, fields) {
  const values = {};
  for (const field of fields) {
    const node = form.elements.namedItem(field.name);
    if (field.type === "file") {
      values[field.name] = node.files[0] || null;
      if (field.required && !values[field.name]) throw new Error("ファイルを選んでください");
    } else {
      values[field.name] = node.value;
      if (field.required && !node.value.trim()) throw new Error(`「${field.label}」を入力してください`);
    }
  }
  return values;
}

/**
 * 入力フォームのダイアログを開く。挿入するテキストを resolve する（キャンセル時は null）。
 */
function openForm(modal, spec) {
  return new Promise((resolve) => {
    const error = el("p", { class: "form-error", role: "alert" });
    const form = el(
      "form",
      { class: "modal-form", method: "dialog" },
      el("h2", { id: "modal-title", class: "modal-title" }, `${spec.icon}  ${spec.title}`),
      el("p", { class: "form-desc" }, spec.desc),
      ...spec.fields.map(renderField),
      spec.hint ? el("p", { class: "field-hint" }, spec.hint) : null,
      error,
      el(
        "div",
        { class: "modal-actions" },
        el("button", { type: "button", class: "btn ghost", onclick: () => modal.close() }, "キャンセル"),
        el("button", { type: "submit", class: "btn btn-primary" }, "挿入")
      )
    );

    form.addEventListener("submit", async (event) => {
      event.preventDefault();
      error.textContent = "";
      try {
        const values = collectValues(form, spec.fields);
        const text = await spec.build(values);
        modal.close();
        resolve(text);
      } catch (err) {
        error.textContent = err.message;
      }
    });

    modal.replaceChildren(form);
    modal.addEventListener("close", () => resolve(null), { once: true });
    modal.showModal();
    form.querySelector("input, textarea, select")?.focus();
  });
}

/**
 * 提案パネルを初期化する。
 * @param {{textarea: HTMLTextAreaElement, modal: HTMLDialogElement, tabsEl: HTMLElement, listEl: HTMLElement, notify: (msg: string) => void}} options
 */
export function initSuggestions({ textarea, modal, tabsEl, listEl, notify }) {
  let activeCat = "all";

  const cards = [
    ...SUGGESTIONS.map((spec) => ({
      cat: spec.cat,
      icon: spec.icon,
      title: spec.title,
      desc: spec.desc,
      run: async () => {
        const text = spec.fields.length === 0 ? await spec.build({}) : await openForm(modal, spec);
        if (text) {
          insertAtCursor(textarea, text);
          notify(`「${spec.title}」を挿入しました`);
        }
      },
    })),
    ...TEMPLATES.map((t) => ({
      cat: "template",
      icon: t.icon,
      title: t.title,
      desc: t.desc,
      run: () => {
        insertAtCursor(textarea, t.body);
        notify(`「${t.title}」を挿入しました`);
      },
    })),
  ];

  function renderTabs() {
    tabsEl.replaceChildren(
      ...CATEGORIES.map(([key, label]) =>
        el(
          "button",
          {
            type: "button",
            class: "chip",
            role: "tab",
            "aria-selected": key === activeCat,
            onclick: () => {
              activeCat = key;
              renderTabs();
              renderCards();
            },
          },
          label
        )
      )
    );
  }

  function renderCards() {
    const visible = cards.filter((c) => activeCat === "all" || c.cat === activeCat);
    listEl.replaceChildren(
      ...visible.map((c) =>
        el(
          "button",
          { type: "button", class: "suggest-card", onclick: () => c.run().catch((e) => notify(e.message)) },
          el("span", { class: "suggest-icon", "aria-hidden": "true" }, c.icon),
          el(
            "span",
            { class: "suggest-text" },
            el("strong", {}, c.title),
            el("span", {}, c.desc)
          )
        )
      )
    );
  }

  renderTabs();
  renderCards();
}
