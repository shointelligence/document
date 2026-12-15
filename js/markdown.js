/**
 * markdown.js
 * 軽量Markdown（見出し・段落・箇条書き・リンク・画像・区切り線・グラフ・動画）の解析と、プレビュー描画。
 * 描画は createElement / textContent のみを使い、HTML文字列は挿入しない（XSS対策）。
 */

import { parseChartSpec } from "./chart.js";

export function isHttpUrl(url) {
  return /^https?:\/\/\S+$/i.test(url);
}

/** 画像として安全に使えるURL（http(s) もしくは画像のdata URL） */
export function isSafeImageSrc(url) {
  return isHttpUrl(url) || /^data:image\/(png|jpe?g|gif|webp);base64,[A-Za-z0-9+/=]+$/i.test(url);
}

/** インライン要素（**太字** / [表示名](URL) / 直接書いたURL）を分解する */
export function parseInline(text) {
  const pattern = /(\*\*[^*\n]+\*\*|\[[^\]\n]+\]\([^)\s]+\)|https?:\/\/[^\s<>()[\]「」、。]+)/g;
  const parts = [];
  let last = 0;
  let match;
  while ((match = pattern.exec(text)) !== null) {
    if (match.index > last) parts.push({ type: "text", text: text.slice(last, match.index) });
    const token = match[0];
    if (token.startsWith("**")) {
      parts.push({ type: "bold", text: token.slice(2, -2) });
    } else if (token.startsWith("[")) {
      const link = /^\[([^\]]+)\]\(([^)\s]+)\)$/.exec(token);
      if (isHttpUrl(link[2])) parts.push({ type: "link", text: link[1], url: link[2] });
      else parts.push({ type: "text", text: token });
    } else {
      parts.push({ type: "link", text: token, url: token });
    }
    last = match.index + token.length;
  }
  if (last < text.length) parts.push({ type: "text", text: text.slice(last) });
  return parts;
}

/**
 * 位置 pos にあるリンクのURLを返す（Ctrl+クリック用）。無ければ null。
 * 対象：[名前](URL) / 直接書いたURL / @video URL
 */
export function findLinkAt(text, pos) {
  const pattern = /\[[^\]\n]+\]\((https?:\/\/[^)\s]+)\)|https?:\/\/[^\s<>()[\]「」、。]+|@video\s+(https?:\/\/\S+)/g;
  let match;
  while ((match = pattern.exec(text)) !== null) {
    const start = match.index;
    const end = start + match[0].length;
    if (pos >= start && pos <= end) return match[1] || match[2] || match[0];
  }
  return null;
}

/**
 * Markdown文字列をブロックの配列に変換する。
 * 対応構文:
 *   # / ## / ###        見出し
 *   - 項目             箇条書き
 *   ---                区切り線
 *   ![代替](URL or 画像data)  画像
 *   [表示名](https://...)     リンク
 *   @video https://... 題名   動画（YouTube / Vimeo / mp4 などのURL）
 *   ```chart ... ```   グラフ（type / title / labels / values）
 * @param {string} source
 * @returns {Array<object>}
 */
export function parseMarkdown(source) {
  const lines = source.replace(/\r\n?/g, "\n").split("\n");
  const blocks = [];
  let i = 0;

  while (i < lines.length) {
    const trimmed = lines[i].trim();
    if (trimmed === "") {
      i++;
      continue;
    }

    if (trimmed.startsWith("```chart")) {
      const body = [];
      i++;
      while (i < lines.length && lines[i].trim() !== "```") {
        body.push(lines[i]);
        i++;
      }
      i++; // 閉じ fence
      blocks.push({ type: "chart", spec: parseChartSpec(body.join("\n")) });
      continue;
    }

    let m = /^(#{1,3})\s+(.*)$/.exec(trimmed);
    if (m) {
      blocks.push({ type: "heading", level: m[1].length, inlines: parseInline(m[2]) });
      i++;
      continue;
    }

    if (/^-{3,}$/.test(trimmed)) {
      blocks.push({ type: "hr" });
      i++;
      continue;
    }

    m = /^!\[([^\]]*)\]\(([^)\s]+)\)$/.exec(trimmed);
    if (m && isSafeImageSrc(m[2])) {
      blocks.push({ type: "image", alt: m[1], src: m[2] });
      i++;
      continue;
    }

    m = /^@video\s+(\S+)(?:\s+(.*))?$/.exec(trimmed);
    if (m && isHttpUrl(m[1])) {
      blocks.push({ type: "video", url: m[1], title: (m[2] || "").trim() || "動画" });
      i++;
      continue;
    }

    m = /^[-*]\s+(.*)$/.exec(trimmed);
    if (m) {
      blocks.push({ type: "li", inlines: parseInline(m[1]) });
      i++;
      continue;
    }

    blocks.push({ type: "p", inlines: parseInline(trimmed) });
    i++;
  }
  return blocks;
}

/* ---------- プレビュー描画（DOM API のみ使用） ---------- */

export function youtubeId(url) {
  const m = /(?:youtube\.com\/(?:watch\?(?:.*&)?v=|embed\/|shorts\/)|youtu\.be\/)([\w-]{11})/.exec(url);
  return m ? m[1] : null;
}

export function appendInlines(node, inlines) {
  for (const part of inlines) {
    if (part.type === "bold") {
      const strong = document.createElement("strong");
      strong.textContent = part.text;
      node.appendChild(strong);
    } else if (part.type === "link") {
      const a = document.createElement("a");
      a.href = part.url;
      a.target = "_blank";
      a.rel = "noopener noreferrer";
      a.textContent = part.text;
      node.appendChild(a);
    } else {
      node.appendChild(document.createTextNode(part.text));
    }
  }
}

function videoCard(block) {
  const card = document.createElement("a");
  card.className = "pv-video";
  card.href = block.url;
  card.target = "_blank";
  card.rel = "noopener noreferrer";

  const thumb = document.createElement("div");
  thumb.className = "pv-video-thumb";
  const id = youtubeId(block.url);
  if (id) {
    const img = document.createElement("img");
    img.src = `https://img.youtube.com/vi/${id}/hqdefault.jpg`;
    img.alt = "";
    img.loading = "lazy";
    thumb.appendChild(img);
  }
  const play = document.createElement("span");
  play.className = "pv-play";
  play.textContent = "▶";
  thumb.appendChild(play);

  const meta = document.createElement("div");
  meta.className = "pv-video-meta";
  const title = document.createElement("strong");
  title.textContent = block.title;
  const url = document.createElement("small");
  url.textContent = block.url;
  meta.append(title, url);

  card.append(thumb, meta);
  return card;
}

/**
 * ブロック配列をプレビュー用のDOMとして描画する。
 * @param {HTMLElement} container
 * @param {Array<object>} blocks
 * @param {{drawChart: (canvas: HTMLCanvasElement, spec: object) => void}} options
 */
export function renderPreview(container, blocks, { drawChart }) {
  const frag = document.createDocumentFragment();
  let list = null;

  for (const block of blocks) {
    if (block.type === "li") {
      if (!list) {
        list = document.createElement("ul");
        frag.appendChild(list);
      }
      const li = document.createElement("li");
      appendInlines(li, block.inlines);
      list.appendChild(li);
      continue;
    }
    list = null;

    switch (block.type) {
      case "heading": {
        const h = document.createElement(`h${block.level}`);
        appendInlines(h, block.inlines);
        frag.appendChild(h);
        break;
      }
      case "p": {
        const p = document.createElement("p");
        appendInlines(p, block.inlines);
        frag.appendChild(p);
        break;
      }
      case "hr":
        frag.appendChild(document.createElement("hr"));
        break;
      case "image": {
        const fig = document.createElement("figure");
        fig.className = "pv-figure";
        const img = document.createElement("img");
        img.src = block.src;
        img.alt = block.alt;
        img.loading = "lazy";
        fig.appendChild(img);
        if (block.alt) {
          const cap = document.createElement("figcaption");
          cap.textContent = block.alt;
          fig.appendChild(cap);
        }
        frag.appendChild(fig);
        break;
      }
      case "chart": {
        const fig = document.createElement("figure");
        fig.className = "pv-figure pv-chart-fig";
        const canvas = document.createElement("canvas");
        canvas.className = "pv-chart";
        drawChart(canvas, block.spec);
        fig.appendChild(canvas);
        frag.appendChild(fig);
        break;
      }
      case "video":
        frag.appendChild(videoCard(block));
        break;
      default:
        break;
    }
  }
  container.replaceChildren(frag);
}
