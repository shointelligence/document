/**
 * fileManager.js
 * ローカルファイルの読み込み（.txt / .md / .docx）・ダウンロード保存・離脱防止を担当します。
 * Cookie / Web Storage（localStorage, sessionStorage, IndexedDB）は一切使用しません。
 */

const EXT_PATTERN = /\.(txt|md|docx|csv|json|html)$/i;
const STRIP_PATTERN = /\.(txt|md|docx|csv|xlsx|pptx|json|html)$/i;

/** 対応拡張子（.txt / .md / .docx）か判定する */
export function isSupportedFile(file) {
  return EXT_PATTERN.test(file.name);
}

/** 拡張子（.txt / .md / .docx）を取り除いた名前を返す */
export function stripExtension(fileName) {
  return fileName.replace(STRIP_PATTERN, "");
}

/**
 * 入力されたファイル名と拡張子から、保存用のファイル名を組み立てる。
 * 入力に含まれる拡張子は取り除き、選択された拡張子を付け直す。
 * OSで使えない文字は「_」に置き換え、空なら "untitled" を使う。
 */
export function buildFileName(rawName, ext) {
  let base = stripExtension((rawName ?? "").trim());
  // eslint-disable-next-line no-control-regex
  base = base.replace(/[\\/:*?"<>|\u0000-\u001f]/g, "_").replace(/^\.+/, "");
  if (!base) base = "untitled";
  return base + ext;
}

/** UTF-8 のテキストファイルとして読み込む（失敗したら Shift_JIS で再解釈） */
export async function readTextFile(file) {
  const buffer = await file.arrayBuffer();
  try {
    return new TextDecoder("utf-8", { fatal: true }).decode(buffer);
  } catch {
    return new TextDecoder("shift_jis").decode(buffer);
  }
}

/* ---------- .docx の読み込み（ZIP を自前で展開してテキスト化） ---------- */

function decodeEntities(text) {
  return text
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&");
}

async function inflateRaw(bytes) {
  const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}

/** ZIP の中から1つのファイルを取り出す */
async function extractZipEntry(buf, targetName) {
  const view = new DataView(buf.buffer, buf.byteOffset, buf.byteLength);
  let eocd = -1;
  for (let i = buf.length - 22; i >= Math.max(0, buf.length - 65557); i--) {
    if (view.getUint32(i, true) === 0x06054b50) {
      eocd = i;
      break;
    }
  }
  if (eocd < 0) throw new Error("ZIP形式ではありません");

  const count = view.getUint16(eocd + 10, true);
  let p = view.getUint32(eocd + 16, true);
  const decoder = new TextDecoder();

  for (let n = 0; n < count; n++) {
    if (view.getUint32(p, true) !== 0x02014b50) break;
    const method = view.getUint16(p + 10, true);
    const csize = view.getUint32(p + 20, true);
    const nlen = view.getUint16(p + 28, true);
    const xlen = view.getUint16(p + 30, true);
    const clen = view.getUint16(p + 32, true);
    const localOffset = view.getUint32(p + 42, true);
    const name = decoder.decode(buf.subarray(p + 46, p + 46 + nlen));
    p += 46 + nlen + xlen + clen;

    if (name !== targetName) continue;
    const start = localOffset + 30 + view.getUint16(localOffset + 26, true) + view.getUint16(localOffset + 28, true);
    const raw = buf.subarray(start, start + csize);
    return method === 0 ? raw : inflateRaw(raw);
  }
  return null;
}

/** WordprocessingML（document.xml）を、見出し・箇条書き付きのテキストに変換する */
function docxXmlToText(xml) {
  const lines = [];
  const source = xml.replace(/<\?xml[^>]*\?>/, "");
  for (const chunk of source.split("</w:p>")) {
    const heading = /<w:pStyle w:val="Heading(\d)"/.exec(chunk);
    const isList = /<w:numPr>/.test(chunk);
    const text = decodeEntities(
      chunk
        .replace(/<w:tab\/>/g, "\t")
        .replace(/<w:br\/>/g, "\n")
        .replace(/<[^>]+>/g, "")
    );
    const body = text.trim();
    let prefix = "";
    if (heading) prefix = "#".repeat(Math.min(Number(heading[1]), 3)) + " ";
    else if (isList) prefix = "- ";
    lines.push(body ? prefix + body : "");
  }
  return lines.join("\n").replace(/\n{3,}/g, "\n\n").trim() + "\n";
}

/** .docx をテキスト（Markdown風）として読み込む。書式は一部簡略化される */
export async function readDocxText(file) {
  const buf = new Uint8Array(await file.arrayBuffer());
  const xmlBytes = await extractZipEntry(buf, "word/document.xml");
  if (!xmlBytes) throw new Error("word/document.xml が見つかりません");
  return docxXmlToText(new TextDecoder("utf-8").decode(xmlBytes));
}

/* ---------- ダウンロード保存 ---------- */

function downloadBlob(blob, fileName) {
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = fileName;
  document.body.appendChild(anchor);
  anchor.click();
  anchor.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

/** テキストを UTF-8（BOMなし）のファイルとして保存する */
export function downloadTextFile(content, fileName) {
  downloadBlob(new Blob([content], { type: "text/plain;charset=utf-8" }), fileName);
}

/** バイナリ（.docx など）をファイルとして保存する */
export function downloadBytes(bytes, fileName, mime) {
  downloadBlob(new Blob([bytes], { type: mime }), fileName);
}

/**
 * 未保存の変更がある状態でページを閉じようとした際に、離脱確認を表示する。
 * @param {() => boolean} isDirty
 */
export function enableUnsavedWarning(isDirty) {
  window.addEventListener("beforeunload", (event) => {
    if (!isDirty()) return;
    event.preventDefault();
    event.returnValue = "";
    return "";
  });
}
