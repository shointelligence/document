/**
 * exporter.js
 * .docx（Word / WPS Office / Googleドキュメントで開ける形式）の生成。
 * 外部ライブラリは使わず、ZIP（無圧縮）とWordML（document.xml）を直接組み立てます。
 */

import { drawChart } from "./chart.js";
import { downloadBytes } from "./fileManager.js";

export const DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

/* ---------- ZIP（STORE方式・無圧縮） ---------- */

const CRC_TABLE = (() => {
  const table = new Uint32Array(256);
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    table[n] = c >>> 0;
  }
  return table;
})();

export function crc32(bytes) {
  let c = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}

function concatBytes(chunks) {
  const total = chunks.reduce((sum, c) => sum + c.length, 0);
  const out = new Uint8Array(total);
  let offset = 0;
  for (const c of chunks) {
    out.set(c, offset);
    offset += c.length;
  }
  return out;
}

/**
 * @param {Array<{name: string, data: Uint8Array}>} files
 * @returns {Uint8Array}
 */
export function makeZip(files) {
  const enc = new TextEncoder();
  const locals = [];
  const centrals = [];
  let offset = 0;

  for (const file of files) {
    const nameBytes = enc.encode(file.name);
    const data = file.data;
    const crc = crc32(data);

    const local = new DataView(new ArrayBuffer(30));
    local.setUint32(0, 0x04034b50, true);
    local.setUint16(4, 20, true);
    local.setUint16(6, 0x0800, true); // ファイル名はUTF-8
    local.setUint16(8, 0, true); // 無圧縮
    local.setUint16(12, 0x21, true); // 日付 1980-01-01
    local.setUint32(14, crc, true);
    local.setUint32(18, data.length, true);
    local.setUint32(22, data.length, true);
    local.setUint16(26, nameBytes.length, true);
    locals.push(new Uint8Array(local.buffer), nameBytes, data);

    const central = new DataView(new ArrayBuffer(46));
    central.setUint32(0, 0x02014b50, true);
    central.setUint16(4, 20, true);
    central.setUint16(6, 20, true);
    central.setUint16(8, 0x0800, true);
    central.setUint16(14, 0x21, true);
    central.setUint32(16, crc, true);
    central.setUint32(20, data.length, true);
    central.setUint32(24, data.length, true);
    central.setUint16(28, nameBytes.length, true);
    central.setUint32(42, offset, true);
    centrals.push(new Uint8Array(central.buffer), nameBytes);

    offset += 30 + nameBytes.length + data.length;
  }

  const centralSize = centrals.reduce((sum, c) => sum + c.length, 0);
  const end = new DataView(new ArrayBuffer(22));
  end.setUint32(0, 0x06054b50, true);
  end.setUint16(8, files.length, true);
  end.setUint16(10, files.length, true);
  end.setUint32(12, centralSize, true);
  end.setUint32(16, offset, true);

  return concatBytes([...locals, ...centrals, new Uint8Array(end.buffer)]);
}

/* ---------- DOCX（WordprocessingML） ---------- */

const NS_REL_OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const T_HYPERLINK = `${NS_REL_OFFICE}/hyperlink`;
const T_IMAGE = `${NS_REL_OFFICE}/image`;

function xmlEscape(text) {
  return String(text)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

/** 書式付きの run（文字列）を作る。rPr の子要素は OOXML の順序に従う */
function run(text, fmt = {}) {
  const props = [];
  if (fmt.bold) props.push("<w:b/>");
  if (fmt.color) props.push(`<w:color w:val="${fmt.color}"/>`);
  if (fmt.size) props.push(`<w:sz w:val="${fmt.size}"/><w:szCs w:val="${fmt.size}"/>`);
  if (fmt.underline) props.push('<w:u w:val="single"/>');
  const rPr = props.length ? `<w:rPr>${props.join("")}</w:rPr>` : "";
  return `<w:r>${rPr}<w:t xml:space="preserve">${xmlEscape(text)}</w:t></w:r>`;
}

function paragraph(runs, pPr = "") {
  return `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ""}${runs}</w:p>`;
}

/**
 * ブロック配列を .docx（Uint8Array）に変換する。
 * @param {Array<object>} blocks parseMarkdown の戻り値
 * @param {Map<string, {bytes: Uint8Array, ext: string, w: number, h: number}>} assets
 *   画像のキー: 画像ブロックの src / グラフのキー "chart@<ブロック番号>"
 */
export function buildDocx(blocks, assets = new Map()) {
  const rels = [];
  const media = [];
  let relSeq = 1;
  let picSeq = 0;

  const newRel = (type, target, external = false) => {
    const id = `rId${relSeq++}`;
    rels.push({ id, type, target, external });
    return id;
  };

  const hyperlink = (text, url) => {
    const id = newRel(T_HYPERLINK, url, true);
    return `<w:hyperlink r:id="${id}" w:history="1">${run(text, { color: "0563C1", underline: true })}</w:hyperlink>`;
  };

  const inlines = (parts, base = {}) =>
    parts
      .map((part) => {
        if (part.type === "link") return hyperlink(part.text, part.url);
        return run(part.text, { ...base, bold: base.bold || part.type === "bold" });
      })
      .join("");

  const drawing = (asset, maxPx) => {
    const n = ++picSeq;
    const name = `image${n}.${asset.ext}`;
    media.push({ name: `word/media/${name}`, bytes: asset.bytes });
    const rid = newRel(T_IMAGE, `media/${name}`);
    const wPx = Math.max(1, Math.min(asset.w, maxPx));
    const hPx = Math.max(1, Math.round((asset.h * wPx) / asset.w));
    const cx = wPx * 9525; // 1px = 9525 EMU
    const cy = hPx * 9525;
    return (
      `<w:r><w:drawing>` +
      `<wp:inline distT="0" distB="0" distL="0" distR="0">` +
      `<wp:extent cx="${cx}" cy="${cy}"/>` +
      `<wp:docPr id="${n}" name="Picture ${n}"/>` +
      `<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>` +
      `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
      `<pic:pic><pic:nvPicPr><pic:cNvPr id="${n}" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr>` +
      `<pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
      `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
      `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>` +
      `</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
    );
  };

  const body = blocks.map((block, index) => {
    switch (block.type) {
      case "heading": {
        const size = [0, 40, 32, 26][block.level] || 26;
        return paragraph(
          inlines(block.inlines, { bold: true, size }),
          `<w:pStyle w:val="Heading${block.level}"/><w:keepNext/><w:spacing w:before="280" w:after="120"/>`
        );
      }
      case "p":
        return paragraph(inlines(block.inlines), `<w:spacing w:after="160" w:line="330" w:lineRule="auto"/>`);
      case "li":
        return paragraph(
          run("•  ") + inlines(block.inlines),
          `<w:spacing w:after="80"/><w:ind w:left="420" w:hanging="280"/>`
        );
      case "hr":
        return paragraph(
          "",
          `<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="B0B0B0"/></w:pBdr>` +
            `<w:spacing w:before="200" w:after="200"/>`
        );
      case "image": {
        const asset = assets.get(block.src);
        if (asset) {
          const caption = block.alt ? paragraph(run(block.alt, { size: 18, color: "666666" })) : "";
          return paragraph(drawing(asset, 600), `<w:spacing w:before="120" w:after="60"/>`) + caption;
        }
        if (block.src.startsWith("data:")) return paragraph(run(`[画像] ${block.alt}`));
        return paragraph(run(`[画像] ${block.alt} `) + hyperlink(block.src, block.src));
      }
      case "chart": {
        const asset = assets.get(`chart@${index}`);
        if (asset) return paragraph(drawing(asset, 640), `<w:spacing w:before="160" w:after="160"/>`);
        return paragraph(run("[グラフ]"));
      }
      case "video":
        return paragraph(
          run("▶ ") +
            hyperlink(block.title, block.url) +
            run(`（${block.url}）`, { size: 18, color: "666666" }),
          `<w:spacing w:after="160"/>`
        );
      default:
        return "";
    }
  });

  const sectPr =
    `<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>` +
    `<w:pgMar w:top="1440" w:right="1274" w:bottom="1440" w:left="1274" w:header="709" w:footer="709" w:gutter="0"/>` +
    `</w:sectPr>`;

  const documentXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ` +
    `xmlns:r="${NS_REL_OFFICE}" ` +
    `xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ` +
    `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ` +
    `xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture">` +
    `<w:body>${body.join("") || paragraph("")}${sectPr}</w:body></w:document>`;

  const relXml = rels
    .map(
      (r) =>
        `<Relationship Id="${r.id}" Type="${r.type}" Target="${xmlEscape(r.target)}"` +
        (r.external ? ` TargetMode="External"` : "") +
        `/>`
    )
    .join("");
  const documentRels =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rIdStyles" Type="${NS_REL_OFFICE}/styles" Target="styles.xml"/>` +
    `${relXml}</Relationships>`;

  const headingStyle = (n, size) =>
    `<w:style w:type="paragraph" w:styleId="Heading${n}"><w:name w:val="heading ${n}"/>` +
    `<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:uiPriority w:val="9"/><w:qFormat/>` +
    `<w:pPr><w:keepNext/><w:outlineLvl w:val="${n - 1}"/></w:pPr>` +
    `<w:rPr><w:b/><w:sz w:val="${size}"/><w:szCs w:val="${size}"/></w:rPr></w:style>`;
  const stylesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
    `<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Yu Gothic" w:hAnsi="Yu Gothic" w:eastAsia="Yu Gothic" w:cs="Yu Gothic"/>` +
    `<w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="ja-JP" w:eastAsia="ja-JP"/></w:rPr></w:rPrDefault>` +
    `<w:pPrDefault/></w:docDefaults>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>` +
    headingStyle(1, 40) +
    headingStyle(2, 32) +
    headingStyle(3, 26) +
    `</w:styles>`;

  const contentTypes =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    `<Default Extension="png" ContentType="image/png"/>` +
    `<Default Extension="jpeg" ContentType="image/jpeg"/>` +
    `<Default Extension="gif" ContentType="image/gif"/>` +
    `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
    `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>` +
    `</Types>`;

  const rootRels =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="${NS_REL_OFFICE}/officeDocument" Target="word/document.xml"/>` +
    `</Relationships>`;

  const enc = new TextEncoder();
  const files = [
    { name: "[Content_Types].xml", data: enc.encode(contentTypes) },
    { name: "_rels/.rels", data: enc.encode(rootRels) },
    { name: "word/document.xml", data: enc.encode(documentXml) },
    { name: "word/_rels/document.xml.rels", data: enc.encode(documentRels) },
    { name: "word/styles.xml", data: enc.encode(stylesXml) },
    ...media.map((m) => ({ name: m.name, data: m.bytes })),
  ];
  return makeZip(files);
}

/* ---------- ブラウザ側：画像・グラフのPNG化と保存 ---------- */

function canvasToAsset(canvas) {
  return new Promise((resolve, reject) => {
    canvas.toBlob(async (blob) => {
      if (!blob) {
        reject(new Error("画像の変換に失敗しました"));
        return;
      }
      resolve({
        bytes: new Uint8Array(await blob.arrayBuffer()),
        ext: "png",
        w: canvas.width,
        h: canvas.height,
      });
    }, "image/png");
  });
}

async function imageAssetFromDataUrl(src) {
  const img = new Image();
  img.src = src;
  await img.decode();
  const canvas = document.createElement("canvas");
  canvas.width = img.naturalWidth;
  canvas.height = img.naturalHeight;
  canvas.getContext("2d").drawImage(img, 0, 0);
  return canvasToAsset(canvas);
}

/** ブロックに含まれる画像（data URL）とグラフを、PNGの素材として集める */
export async function collectAssets(blocks) {
  const assets = new Map();
  for (let i = 0; i < blocks.length; i++) {
    const block = blocks[i];
    try {
      if (block.type === "image" && block.src.startsWith("data:") && !assets.has(block.src)) {
        assets.set(block.src, await imageAssetFromDataUrl(block.src));
      } else if (block.type === "chart") {
        const canvas = document.createElement("canvas");
        drawChart(canvas, block.spec, { dark: false });
        assets.set(`chart@${i}`, await canvasToAsset(canvas));
      }
    } catch (error) {
      console.warn("素材の変換をスキップしました:", error);
    }
  }
  return assets;
}

/**
 * ブロックを .docx としてダウンロードする。
 * @param {Array<object>} blocks parseMarkdown の戻り値
 * @param {string} fileName 例: "報告書.docx"
 */
export async function exportDocx(blocks, fileName) {
  const assets = await collectAssets(blocks);
  const bytes = buildDocx(blocks, assets);
  downloadBytes(bytes, fileName, DOCX_MIME);
}
