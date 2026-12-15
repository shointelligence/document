/**
 * office.js
 * スプレッドシート（.xlsx / .csv）・スライド（.pptx）の生成と、CSVの読み取り。
 * 外部ライブラリは使わず、OOXML（XML + ZIP）を直接組み立てます。
 */

import { makeZip } from "./exporter.js";

const XML_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
const enc = new TextEncoder();

const esc = (s) =>
  String(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");

/** 列番号（0→A, 25→Z, 26→AA） */
export function colName(index) {
  let name = "";
  let n = index + 1;
  while (n > 0) {
    const m = (n - 1) % 26;
    name = String.fromCharCode(65 + m) + name;
    n = Math.floor((n - 1) / 26);
  }
  return name;
}

export function cellRef(row, col) {
  return colName(col) + (row + 1);
}

/* ---------- CSV ---------- */

/** 値の配列をCSV文字列にする（Excelで文字化けしないようBOMを付ける） */
export function toCsv(rows) {
  const line = (row) =>
    row
      .map((v) => {
        const s = v === null || v === undefined ? "" : String(v);
        return /[",\r\n]/.test(s) ? `"${s.replace(/"/g, '""')}"` : s;
      })
      .join(",");
  return "﻿" + rows.map(line).join("\r\n") + "\r\n";
}

/** CSV文字列を値の二次元配列にする */
export function parseCsv(text) {
  const src = text.replace(/^﻿/, "");
  const rows = [];
  let row = [];
  let field = "";
  let quoted = false;
  for (let i = 0; i < src.length; i++) {
    const ch = src[i];
    if (quoted) {
      if (ch === '"') {
        if (src[i + 1] === '"') {
          field += '"';
          i++;
        } else {
          quoted = false;
        }
      } else {
        field += ch;
      }
    } else if (ch === '"') {
      quoted = true;
    } else if (ch === ",") {
      row.push(field);
      field = "";
    } else if (ch === "\n" || ch === "\r") {
      if (ch === "\r" && src[i + 1] === "\n") i++;
      row.push(field);
      rows.push(row);
      row = [];
      field = "";
    } else {
      field += ch;
    }
  }
  if (field !== "" || row.length > 0) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

/* ---------- XLSX ---------- */

/**
 * 値の二次元配列から .xlsx（Uint8Array）を作る。数値は数値セル、それ以外は文字列セル。
 * @param {Array<Array<string|number>>} rows
 * @param {string} sheetName
 */
export function buildXlsx(rows, sheetName = "Sheet1") {
  const sheetData = rows
    .map((row, r) => {
      const cells = row
        .map((v, c) => {
          if (v === "" || v === null || v === undefined) return "";
          const ref = cellRef(r, c);
          if (typeof v === "object" && "f" in v) {
            // 数式セル：式と計算結果を両方書き出す（Excelで再計算されます）
            const isNum = typeof v.v === "number";
            return `<c r="${ref}"${isNum ? "" : ' t="str"'}><f>${esc(v.f)}</f><v>${esc(v.v)}</v></c>`;
          }
          if (typeof v === "number" && Number.isFinite(v)) return `<c r="${ref}"><v>${v}</v></c>`;
          return `<c r="${ref}" t="inlineStr"><is><t xml:space="preserve">${esc(v)}</t></is></c>`;
        })
        .join("");
      return `<row r="${r + 1}">${cells}</row>`;
    })
    .join("");
  const cols = Math.max(1, ...rows.map((row) => row.length));
  const dimension = `A1:${cellRef(Math.max(rows.length, 1) - 1, cols - 1)}`;
  const name = esc(String(sheetName).replace(/[[\]:*?/\\]/g, "_").slice(0, 31) || "Sheet1");

  const sheet =
    XML_HEAD +
    `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${REL_NS}">` +
    `<dimension ref="${dimension}"/><sheetViews><sheetView workbookViewId="0"/></sheetViews>` +
    `<sheetFormatPr defaultRowHeight="15"/><sheetData>${sheetData}</sheetData></worksheet>`;
  const workbook =
    XML_HEAD +
    `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="${REL_NS}">` +
    `<sheets><sheet name="${name}" sheetId="1" r:id="rId1"/></sheets></workbook>`;
  const workbookRels =
    XML_HEAD +
    `<Relationships xmlns="${PKG_REL_NS}">` +
    `<Relationship Id="rId1" Type="${REL_NS}/worksheet" Target="worksheets/sheet1.xml"/>` +
    `<Relationship Id="rId2" Type="${REL_NS}/styles" Target="styles.xml"/></Relationships>`;
  const styles =
    XML_HEAD +
    `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">` +
    `<fonts count="1"><font><sz val="11"/><name val="Yu Gothic"/></font></fonts>` +
    `<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>` +
    `<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>` +
    `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
    `<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>` +
    `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
  const contentTypes =
    XML_HEAD +
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>` +
    `<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>` +
    `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/></Types>`;
  const rootRels =
    XML_HEAD +
    `<Relationships xmlns="${PKG_REL_NS}">` +
    `<Relationship Id="rId1" Type="${REL_NS}/officeDocument" Target="xl/workbook.xml"/></Relationships>`;

  return makeZip([
    { name: "[Content_Types].xml", data: enc.encode(contentTypes) },
    { name: "_rels/.rels", data: enc.encode(rootRels) },
    { name: "xl/workbook.xml", data: enc.encode(workbook) },
    { name: "xl/_rels/workbook.xml.rels", data: enc.encode(workbookRels) },
    { name: "xl/styles.xml", data: enc.encode(styles) },
    { name: "xl/worksheets/sheet1.xml", data: enc.encode(sheet) },
  ]);
}

/* ---------- PPTX ---------- */

const SLIDE_W = 12192000; // 16:9（EMU）
const SLIDE_H = 6858000;

function textBox(id, name, x, y, cx, cy, paragraphsXml) {
  return (
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="${esc(name)}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
    `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
    `<p:txBody><a:bodyPr wrap="square" anchor="t"><a:normAutofit/></a:bodyPr><a:lstStyle/>${paragraphsXml}</p:txBody></p:sp>`
  );
}

function run(text, size, bold) {
  return (
    `<a:r><a:rPr lang="ja-JP" altLang="en-US" sz="${size}"${bold ? ' b="1"' : ""} dirty="0">` +
    `<a:ea typeface="Yu Gothic"/></a:rPr><a:t>${esc(text)}</a:t></a:r>`
  );
}

function slideXml(slide) {
  const title = textBox(
    2,
    "Title",
    609600,
    380000,
    10972800,
    1100000,
    `<a:p>${run(slide.title || "", 4000, true)}</a:p>`
  );
  const bullets = (slide.bullets || []).filter((b) => String(b).trim() !== "");
  const body = textBox(
    3,
    "Body",
    609600,
    1700000,
    10972800,
    4500000,
    bullets
      .map(
        (b) =>
          `<a:p><a:pPr marL="457200" indent="-457200"><a:buFont typeface="Arial"/><a:buChar char="•"/></a:pPr>` +
          `${run(b, 2400, false)}</a:p>`
      )
      .join("") || "<a:p><a:endParaRPr lang=\"ja-JP\"/></a:p>"
  );
  return (
    XML_HEAD +
    `<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL_NS}" ` +
    `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree>` +
    `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
    `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` +
    `${title}${body}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`
  );
}

const THEME_XML =
  XML_HEAD +
  `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Private Writer">` +
  `<a:themeElements>` +
  `<a:clrScheme name="Private Writer">` +
  `<a:dk1><a:srgbClr val="1C1F2B"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>` +
  `<a:dk2><a:srgbClr val="3A3F55"/></a:dk2><a:lt2><a:srgbClr val="F3F5FB"/></a:lt2>` +
  `<a:accent1><a:srgbClr val="5B5BD6"/></a:accent1><a:accent2><a:srgbClr val="2FB6E8"/></a:accent2>` +
  `<a:accent3><a:srgbClr val="F08A3C"/></a:accent3><a:accent4><a:srgbClr val="3FB97A"/></a:accent4>` +
  `<a:accent5><a:srgbClr val="C25AD6"/></a:accent5><a:accent6><a:srgbClr val="E0546A"/></a:accent6>` +
  `<a:hlink><a:srgbClr val="0969DA"/></a:hlink><a:folHlink><a:srgbClr val="6E7BD9"/></a:folHlink>` +
  `</a:clrScheme>` +
  `<a:fontScheme name="Private Writer">` +
  `<a:majorFont><a:latin typeface="Calibri"/><a:ea typeface="Yu Gothic"/><a:cs typeface=""/></a:majorFont>` +
  `<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface="Yu Gothic"/><a:cs typeface=""/></a:minorFont>` +
  `</a:fontScheme>` +
  `<a:fmtScheme name="Private Writer">` +
  `<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>` +
  `<a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="12700"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>` +
  `<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>` +
  `<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>` +
  `</a:fmtScheme></a:themeElements></a:theme>`;

const MASTER_XML =
  XML_HEAD +
  `<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL_NS}" ` +
  `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">` +
  `<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>` +
  `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` +
  `</p:spTree></p:cSld>` +
  `<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" ` +
  `accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>` +
  `<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>`;

const LAYOUT_XML =
  XML_HEAD +
  `<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL_NS}" ` +
  `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">` +
  `<p:cSld name="Blank"><p:spTree>` +
  `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
  `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` +
  `</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`;

/**
 * スライドの配列から .pptx（Uint8Array）を作る（白紙レイアウト・タイトルと箇条書き）。
 * @param {Array<{title: string, bullets: string[]}>} slides
 */
export function buildPptx(slides) {
  const list = slides.length ? slides : [{ title: "", bullets: [] }];
  const rel = (id, type, target) => `<Relationship Id="${id}" Type="${REL_NS}/${type}" Target="${target}"/>`;

  const presentation =
    XML_HEAD +
    `<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL_NS}" ` +
    `xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">` +
    `<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>` +
    `<p:sldIdLst>${list.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 2}"/>`).join("")}</p:sldIdLst>` +
    `<p:sldSz cx="${SLIDE_W}" cy="${SLIDE_H}"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`;

  const themeRid = `rId${list.length + 2}`;
  const presentationRels =
    XML_HEAD +
    `<Relationships xmlns="${PKG_REL_NS}">` +
    rel("rId1", "slideMaster", "slideMasters/slideMaster1.xml") +
    list.map((_, i) => rel(`rId${i + 2}`, "slide", `slides/slide${i + 1}.xml`)).join("") +
    rel(themeRid, "theme", "theme/theme1.xml") +
    `</Relationships>`;

  const files = [
    { name: "ppt/presentation.xml", data: presentation },
    { name: "ppt/_rels/presentation.xml.rels", data: presentationRels },
    { name: "ppt/slideMasters/slideMaster1.xml", data: MASTER_XML },
    {
      name: "ppt/slideMasters/_rels/slideMaster1.xml.rels",
      data: XML_HEAD + `<Relationships xmlns="${PKG_REL_NS}">${rel("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml")}${rel("rId2", "theme", "../theme/theme1.xml")}</Relationships>`,
    },
    { name: "ppt/slideLayouts/slideLayout1.xml", data: LAYOUT_XML },
    {
      name: "ppt/slideLayouts/_rels/slideLayout1.xml.rels",
      data: XML_HEAD + `<Relationships xmlns="${PKG_REL_NS}">${rel("rId1", "slideMaster", "../slideMasters/slideMaster1.xml")}</Relationships>`,
    },
    { name: "ppt/theme/theme1.xml", data: THEME_XML },
  ];
  list.forEach((slide, i) => {
    files.push({ name: `ppt/slides/slide${i + 1}.xml`, data: slideXml(slide) });
    files.push({
      name: `ppt/slides/_rels/slide${i + 1}.xml.rels`,
      data: XML_HEAD + `<Relationships xmlns="${PKG_REL_NS}">${rel("rId1", "slideLayout", "../slideLayouts/slideLayout1.xml")}</Relationships>`,
    });
  });

  const overrides = [
    ["/ppt/presentation.xml", "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"],
    ["/ppt/slideMasters/slideMaster1.xml", "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"],
    ["/ppt/slideLayouts/slideLayout1.xml", "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"],
    ["/ppt/theme/theme1.xml", "application/vnd.openxmlformats-officedocument.theme+xml"],
    ...list.map((_, i) => [`/ppt/slides/slide${i + 1}.xml`, "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"]),
  ];
  const contentTypes =
    XML_HEAD +
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    overrides.map(([part, type]) => `<Override PartName="${part}" ContentType="${type}"/>`).join("") +
    `</Types>`;
  const rootRels =
    XML_HEAD +
    `<Relationships xmlns="${PKG_REL_NS}">${rel("rId1", "officeDocument", "ppt/presentation.xml")}</Relationships>`;

  return makeZip([
    { name: "[Content_Types].xml", data: enc.encode(contentTypes) },
    { name: "_rels/.rels", data: enc.encode(rootRels) },
    ...files.map((f) => ({ name: f.name, data: enc.encode(f.data) })),
  ]);
}
