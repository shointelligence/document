/**
 * sheet.js
 * スプレッドシート編集：表の入力、数式（SUM / AVERAGE / MIN / MAX / COUNT と四則演算）、
 * .xlsx / .csv / 編集用 .json への保存。
 */

import { el } from "./dom.js";
import { isHttpUrl } from "./markdown.js";
import { toCsv, buildXlsx, colName, cellRef, parseCsv } from "./office.js";
import { downloadTextFile, downloadBytes, buildFileName } from "./fileManager.js";

const DEFAULT_ROWS = 15;
const DEFAULT_COLS = 6;
const XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";

function colIndex(letters) {
  let n = 0;
  for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

/**
 * 1つのセルの表示値を求める（数式は再帰的に計算。循環参照は #CIRC!）。
 * @param {string[][]} cells 入力値（生の文字列）
 * @returns {number|string} 数値、文字列、またはエラー表示（#DIV/0! など）
 */
export function computeCell(cells, r, c, stack = new Set()) {
  const raw = String(cells[r]?.[c] ?? "");
  if (raw.trim() === "") return "";
  if (!raw.startsWith("=")) {
    const n = Number(raw.trim());
    return raw.trim() !== "" && Number.isFinite(n) ? n : raw;
  }

  const key = `${r},${c}`;
  if (stack.has(key)) return "#CIRC!";
  const next = new Set(stack).add(key);

  // 参照を数値の引数に置き換える（A1 → REF(0,0)、A1:B3 → RANGE(0,0,2,1)）
  let expr = raw.slice(1).toUpperCase().replace(/\s+/g, "");
  expr = expr.replace(/\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?/g, (m, c1, r1, c2, r2) => {
    if (c2) return `RANGE(${Number(r1) - 1},${colIndex(c1)},${Number(r2) - 1},${colIndex(c2)})`;
    return `REF(${Number(r1) - 1},${colIndex(c1)})`;
  });

  // 許可する記号以外が残っていたら計算しない（任意のコードを実行させないため）
  const rest = expr.replace(/\b(SUM|AVERAGE|MIN|MAX|COUNT|RANGE|REF)\b/g, "");
  if (!/^[0-9+\-*/().,]*$/.test(rest)) return "#ERR!";

  const flat = (args) => args.flatMap((a) => (Array.isArray(a) ? a : [a]));
  const numbers = (args) => flat(args).filter((v) => typeof v === "number");
  const api = {
    SUM: (...a) => numbers(a).reduce((s, v) => s + v, 0),
    AVERAGE: (...a) => {
      const n = numbers(a);
      if (!n.length) throw new Error("#DIV/0!");
      return n.reduce((s, v) => s + v, 0) / n.length;
    },
    MIN: (...a) => {
      const n = numbers(a);
      return n.length ? Math.min(...n) : 0;
    },
    MAX: (...a) => {
      const n = numbers(a);
      return n.length ? Math.max(...n) : 0;
    },
    COUNT: (...a) => numbers(a).length,
    RANGE: (r1, c1, r2, c2) => {
      const out = [];
      for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) {
        for (let cc = Math.min(c1, c2); cc <= Math.max(c1, c2); cc++) {
          out.push(computeCell(cells, r, cc, next));
        }
      }
      return out;
    },
    REF: (r, c) => {
      const v = computeCell(cells, r, c, next);
      if (typeof v === "string" && v.startsWith("#")) throw new Error(v);
      return v === "" ? 0 : v;
    },
  };

  try {
    const fn = new Function(
      "SUM", "AVERAGE", "MIN", "MAX", "COUNT", "RANGE", "REF",
      `"use strict"; return (${expr || "0"});`
    );
    const result = fn(api.SUM, api.AVERAGE, api.MIN, api.MAX, api.COUNT, api.RANGE, api.REF);
    if (typeof result !== "number") return "#VALUE!";
    if (Number.isNaN(result)) return "#VALUE!";
    if (!Number.isFinite(result)) return "#DIV/0!";
    return result;
  } catch (error) {
    return error.message.startsWith("#") ? error.message : "#ERR!";
  }
}

const blankGrid = (rows, cols) => Array.from({ length: rows }, () => Array(cols).fill(""));

function normalizeGrid(rows) {
  const cols = Math.max(DEFAULT_COLS, ...rows.map((row) => row.length));
  const height = Math.max(DEFAULT_ROWS, rows.length);
  return Array.from({ length: height }, (_, r) => {
    const row = rows[r] ? [...rows[r]] : [];
    while (row.length < cols) row.push("");
    return row;
  });
}

function formatValue(v) {
  return typeof v === "number" ? v.toLocaleString("ja-JP", { maximumFractionDigits: 6 }) : String(v);
}

/**
 * スプレッドシートのエディタを作る。
 * @param {{root: HTMLElement, toast: (msg: string) => void}} options
 */
export function createSheetEditor({ root, toast }) {
  const q = (sel) => root.querySelector(sel);
  const grid = q('[data-role="grid"]');
  const titleInput = q('[data-role="title"]');
  const extSelect = q('[data-role="ext"]');
  const status = q('[data-role="status"]');

  let cells = blankGrid(DEFAULT_ROWS, DEFAULT_COLS);
  let savedSnapshot = "";

  const snapshot = () => JSON.stringify({ title: titleInput.value, cells });
  const isDirty = () => snapshot() !== savedSnapshot;

  function updateStatus() {
    status.textContent = isDirty() ? "● 未保存の変更があります" : "✓ 保存済み";
  }

  function refreshValues() {
    for (const input of grid.querySelectorAll("input[data-r]")) {
      const r = Number(input.dataset.r);
      const c = Number(input.dataset.c);
      const value = computeCell(cells, r, c);
      if (document.activeElement !== input) input.value = formatValue(value);
      input.classList.toggle("is-link", isHttpUrl(String(value)));
      input.classList.toggle("is-num", typeof value === "number");
      input.classList.toggle("is-error", typeof value === "string" && value.startsWith("#"));
    }
    updateStatus();
  }

  function focusCell(r, c) {
    grid.querySelector(`input[data-r="${r}"][data-c="${c}"]`)?.focus();
  }

  function cellNode(r, c) {
    const input = el("input", {
      type: "text",
      spellcheck: "false",
      autocomplete: "off",
      "aria-label": cellRef(r, c),
      "data-r": r,
      "data-c": c,
    });
    input.addEventListener("focus", () => {
      input.value = cells[r][c];
    });
    input.addEventListener("blur", () => refreshValues());
    input.addEventListener("input", () => {
      cells[r][c] = input.value;
      refreshValues();
    });
    input.addEventListener("keydown", (event) => {
      if (event.key === "Enter") {
        event.preventDefault();
        focusCell(r + 1, c);
      }
    });
    input.addEventListener("click", (event) => {
      if (!(event.ctrlKey || event.metaKey)) return;
      const value = String(computeCell(cells, r, c));
      if (isHttpUrl(value)) window.open(value, "_blank", "noopener,noreferrer");
    });
    return el("td", { class: "cell" }, input);
  }

  function render() {
    const cols = cells[0]?.length ?? 0;
    const head = el(
      "tr",
      {},
      el("th", { class: "corner" }),
      ...Array.from({ length: cols }, (_, c) => el("th", {}, colName(c)))
    );
    const body = cells.map((row, r) =>
      el("tr", {}, el("th", { class: "row-no" }, String(r + 1)), ...row.map((_, c) => cellNode(r, c)))
    );
    grid.replaceChildren(el("thead", {}, head), el("tbody", {}, ...body));
    refreshValues();
  }

  /** 保存用の値（数式は式と計算結果）。空の末尾行・列は取り除く */
  function exportMatrix() {
    let lastRow = 0;
    let lastCol = 0;
    cells.forEach((row, r) =>
      row.forEach((v, c) => {
        if (String(v).trim() !== "") {
          lastRow = Math.max(lastRow, r);
          lastCol = Math.max(lastCol, c);
        }
      })
    );
    const matrix = [];
    for (let r = 0; r <= lastRow; r++) {
      const line = [];
      for (let c = 0; c <= lastCol; c++) {
        const raw = String(cells[r][c]);
        const value = computeCell(cells, r, c);
        line.push(raw.startsWith("=") ? { f: raw.slice(1), v: value } : value);
      }
      matrix.push(line);
    }
    return matrix;
  }

  function plainMatrix() {
    return exportMatrix().map((line) => line.map((v) => (typeof v === "object" ? v.v : v)));
  }

  function save() {
    const ext = extSelect.value;
    const fileName = buildFileName(titleInput.value, ext);
    if (ext === ".xlsx") {
      const name = titleInput.value.trim() || "Sheet1";
      downloadBytes(buildXlsx(exportMatrix(), name), fileName, XLSX_MIME);
    } else if (ext === ".csv") {
      downloadTextFile(toCsv(plainMatrix()), fileName);
    } else {
      downloadTextFile(JSON.stringify({ type: "sheet", title: titleInput.value, cells }, null, 2), fileName);
    }
    savedSnapshot = snapshot();
    updateStatus();
    toast(`「${fileName}」を保存しました`);
  }

  function open(doc) {
    cells = normalizeGrid(doc.cells || []);
    titleInput.value = doc.title || "";
    extSelect.value = doc.ext || ".xlsx";
    render();
    savedSnapshot = doc.dirty ? "" : snapshot();
    updateStatus();
  }

  q('[data-action="add-row"]').addEventListener("click", () => {
    cells.push(Array(cells[0]?.length ?? DEFAULT_COLS).fill(""));
    render();
  });
  q('[data-action="add-col"]').addEventListener("click", () => {
    cells.forEach((row) => row.push(""));
    render();
  });
  q('[data-action="save"]').addEventListener("click", save);
  q('[data-action="clear"]').addEventListener("click", () => {
    if (!confirm("表の内容をすべて消去します。よろしいですか？")) return;
    cells = blankGrid(DEFAULT_ROWS, DEFAULT_COLS);
    render();
  });

  return {
    open,
    save,
    isDirty,
    /** 開くファイル（.csv / 編集用 .json）から読み込んだ内容を、表として開く */
    openCsv(text, title) {
      open({ title, cells: parseCsv(text), ext: ".csv", dirty: false });
    },
    /** 編集用 .json から読み込む */
    openJson(data) {
      open({ title: data.title, cells: data.cells, ext: ".json", dirty: false });
    },
    render,
  };
}
