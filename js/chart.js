/**
 * chart.js
 * グラフ定義の解析と、Canvasへの描画（棒グラフ・折れ線グラフ・円グラフ）。
 * プレビュー表示と .docx への埋め込み画像（PNG）の両方でこの描画関数を使います。
 */

const PALETTE = ["#5b5bd6", "#2fb6e8", "#f08a3c", "#3fb97a", "#c25ad6", "#e8c23a", "#e0546a", "#6e7bd9"];
const W = 960;
const H = 560;

/**
 * "chart" フェンスの中身を解析する。
 * type: bar | line | pie / title: 題名 / labels: カンマ区切り / values: カンマ区切りの数字（桁区切りなし）
 */
export function parseChartSpec(text) {
  const spec = { type: "bar", title: "", labels: [], values: [] };
  for (const raw of text.split("\n")) {
    const m = /^\s*(\w+)\s*:\s*(.*)$/.exec(raw);
    if (!m) continue;
    const key = m[1].toLowerCase();
    const val = m[2].trim();
    if (key === "type") spec.type = ["bar", "line", "pie"].includes(val) ? val : "bar";
    else if (key === "title") spec.title = val;
    else if (key === "labels") spec.labels = val.split(/[,、，]/).map((s) => s.trim()).filter(Boolean);
    else if (key === "values") spec.values = val.split(/[,、，]/).map((s) => Number(s.trim()));
  }
  const n = Math.min(spec.labels.length, spec.values.length);
  spec.labels = spec.labels.slice(0, n);
  spec.values = spec.values.slice(0, n).map((v) => (Number.isFinite(v) ? v : 0));
  return spec;
}

function fmt(n) {
  return Number.isInteger(n)
    ? n.toLocaleString("ja-JP")
    : n.toLocaleString("ja-JP", { maximumFractionDigits: 2 });
}

function niceMax(value) {
  if (value <= 0) return 1;
  const magnitude = 10 ** Math.floor(Math.log10(value));
  return Math.ceil(value / magnitude) * magnitude;
}

function drawCartesian(ctx, spec, c) {
  const plot = { x: 130, y: 120, w: W - 180, h: H - 200 };
  const values = spec.values;
  const max = niceMax(Math.max(0, ...values));

  ctx.font = '20px "Noto Sans JP", sans-serif';
  ctx.textAlign = "right";
  ctx.textBaseline = "middle";
  for (let g = 0; g <= 4; g++) {
    const y = plot.y + plot.h - (plot.h * g) / 4;
    ctx.strokeStyle = c.grid;
    ctx.lineWidth = 2;
    ctx.beginPath();
    ctx.moveTo(plot.x, y);
    ctx.lineTo(plot.x + plot.w, y);
    ctx.stroke();
    ctx.fillStyle = c.muted;
    ctx.fillText(fmt((max * g) / 4), plot.x - 14, y);
  }

  const slot = plot.w / values.length;
  const points = values.map((v, i) => ({
    x: plot.x + slot * (i + 0.5),
    y: plot.y + plot.h - plot.h * (Math.max(v, 0) / max),
    v,
  }));

  if (spec.type === "line") {
    ctx.strokeStyle = PALETTE[0];
    ctx.lineWidth = 5;
    ctx.lineJoin = "round";
    ctx.beginPath();
    points.forEach((p, i) => (i === 0 ? ctx.moveTo(p.x, p.y) : ctx.lineTo(p.x, p.y)));
    ctx.stroke();
    for (const p of points) {
      ctx.fillStyle = c.bg;
      ctx.strokeStyle = PALETTE[0];
      ctx.lineWidth = 4;
      ctx.beginPath();
      ctx.arc(p.x, p.y, 9, 0, Math.PI * 2);
      ctx.fill();
      ctx.stroke();
    }
  } else {
    const barWidth = Math.min(110, slot * 0.6);
    points.forEach((p, i) => {
      ctx.fillStyle = PALETTE[i % PALETTE.length];
      ctx.fillRect(p.x - barWidth / 2, p.y, barWidth, plot.y + plot.h - p.y);
    });
  }

  ctx.font = 'bold 22px "Noto Sans JP", sans-serif';
  ctx.textAlign = "center";
  ctx.textBaseline = "bottom";
  ctx.fillStyle = c.fg;
  for (const p of points) ctx.fillText(fmt(p.v), p.x, p.y - 12);

  ctx.font = '20px "Noto Sans JP", sans-serif';
  ctx.textBaseline = "top";
  ctx.fillStyle = c.muted;
  spec.labels.forEach((label, i) => ctx.fillText(label, plot.x + slot * (i + 0.5), plot.y + plot.h + 16));
}

function drawPie(ctx, spec, c) {
  const cx = 300;
  const cy = H / 2 + 30;
  const r = 180;
  const total = spec.values.reduce((s, v) => s + Math.max(v, 0), 0);

  let start = -Math.PI / 2;
  spec.values.forEach((v, i) => {
    const angle = (Math.max(v, 0) / total) * Math.PI * 2;
    ctx.beginPath();
    ctx.moveTo(cx, cy);
    ctx.arc(cx, cy, r, start, start + angle);
    ctx.closePath();
    ctx.fillStyle = PALETTE[i % PALETTE.length];
    ctx.fill();
    start += angle;
  });

  ctx.font = '22px "Noto Sans JP", sans-serif';
  ctx.textAlign = "left";
  ctx.textBaseline = "middle";
  spec.labels.forEach((label, i) => {
    const y = 170 + i * 52;
    ctx.fillStyle = PALETTE[i % PALETTE.length];
    ctx.fillRect(540, y - 12, 24, 24);
    const pct = ((Math.max(spec.values[i], 0) / total) * 100).toFixed(1);
    ctx.fillStyle = c.fg;
    ctx.fillText(`${label}　${fmt(spec.values[i])}（${pct}%）`, 580, y);
  });
}

/**
 * グラフを canvas に描画する（960×560 の論理解像度）。
 * @param {HTMLCanvasElement} canvas
 * @param {object} spec parseChartSpec の戻り値
 * @param {{dark?: boolean}} [options]
 */
export function drawChart(canvas, spec, { dark = false } = {}) {
  canvas.width = W;
  canvas.height = H;
  const ctx = canvas.getContext("2d");
  const c = dark
    ? { bg: "#1d2030", fg: "#e8eaf3", muted: "#9298ad", grid: "#33384c" }
    : { bg: "#ffffff", fg: "#1c1f2b", muted: "#6b7187", grid: "#e3e6ef" };

  ctx.fillStyle = c.bg;
  ctx.fillRect(0, 0, W, H);

  ctx.fillStyle = c.fg;
  ctx.font = 'bold 32px "Noto Sans JP", sans-serif';
  ctx.textAlign = "left";
  ctx.textBaseline = "top";
  ctx.fillText(spec.title || "グラフ", 48, 36);

  const total = spec.values.reduce((s, v) => s + Math.max(v, 0), 0);
  if (spec.values.length === 0 || (spec.type === "pie" && total <= 0)) {
    ctx.fillStyle = c.muted;
    ctx.font = '24px "Noto Sans JP", sans-serif';
    ctx.fillText("データがありません（labels と values を入力してください）", 48, 130);
    return;
  }

  if (spec.type === "pie") drawPie(ctx, spec, c);
  else drawCartesian(ctx, spec, c);
}
