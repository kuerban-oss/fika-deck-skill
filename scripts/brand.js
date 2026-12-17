// FIKA deck design system for pptxgenjs.
// Usage:
//   const B = require("<this skill's folder>/scripts/brand.js");
//   const p = B.newDeck({ title: "資料名" });
//   B.cover(p, {...}); const s = B.slide(p, {...}); /* 本文は自由に配置 */ B.closing(p, {...});
//   await B.save(p, "out.pptx");
//
// What is FIXED here (the style): colors, font, logo, kicker/title/source/footer/page-number positions.
// What is FREE (the layout): everything inside the body area B.AREA — arrange it per the user's instructions.
const path = require("path");
const fs = require("fs");
const PptxGenJS = require("pptxgenjs");
const JSZip = require("jszip");

// ---- theme (written into the .pptx theme, so colleagues get the same palette in the color picker) ----
const THEME = {
  name: "FIKA",
  font: "Meiryo",
  colors: {
    dk1: "1C1C1C", lt1: "FFFFFF", dk2: "18213F", lt2: "F3F3F1",
    accent1: "B8602A", accent2: "18213F", accent3: "2F5240", accent4: "8C8C8C", accent5: "D9C3B0", accent6: "F6EAE1",
    hlink: "B8602A", folHlink: "6B6B6B",
  },
};
// Hex values, for the few pptxgenjs options that cannot take a theme color (chart colors, grid lines, table borders, shadows).
const HEX = { INK: "1C1C1C", PAPER: "FFFFFF", NAVY: "18213F", MIST: "F3F3F1", ORANGE: "B8602A", GREEN: "2F5240", GREY: "8C8C8C", SAND: "D9C3B0", TINT: "F6EAE1", GRID: "E5E5E2" };
// Theme colors — use these everywhere else.
const C = { INK: "tx1", PAPER: "bg1", NAVY: "tx2", MIST: "bg2", ORANGE: "accent1", GREEN: "accent3", GREY: "accent4", SAND: "accent5", TINT: "accent6" };

// ---- geometry (16:9, inches) ----
const W = 13.33, H = 7.5, M = 0.5, CW = W - 2 * M;
// Body area of a light slide. `AREA` = under the title; `AREA_LEAD` = under the 結論 band.
const AREA = { x: M, y: 1.7, w: CW, h: 4.8 };
const AREA_LEAD = { x: M, y: 2.6, w: CW, h: 3.9 };
const FOOT = "Fika | Confidential";

const A = f => path.join(__dirname, "..", "assets", f);
const WORD_AR = 1833 / 648; // wordmark width / height

// Layout names (also what colleagues see under ホーム > 新しいスライド)
const L = { COVER: "01_表紙", SECTION: "02_セクション扉", TITLE: "03_タイトルのみ", LEAD_BODY: "04_結論＋本文", LEAD: "05_結論＋自由配置", TWO: "06_2カラム", PHOTO: "07_写真＋本文", CLOSING: "08_締め" };

function defineLayouts(p) {
  const wordmark = () => ({ image: { path: A("wordmark_white.png"), x: W - M - 1.5, y: 0.45, w: 1.5, h: 1.5 / WORD_AR } }); // dark pages: white wordmark
  const lightFrame = () => ([
    { image: { path: A("symbol_black.png"), x: W - M - 0.6, y: 0.3, w: 0.6, h: 0.6 } },                 // light pages: round mark, top right (0.6in = 115px on a 1920px screen; guideline minimum is 120px wide on screen / 20mm in print — enlarge for print)
    { rect: { x: M, y: 0.68, w: 2.0, h: 0.03, fill: { color: C.ORANGE }, line: { type: "none" } } },
    { text: { text: FOOT, options: { x: M, y: 7.08, w: 4, h: 0.25, fontSize: 8, color: C.GREY, margin: 0 } } },
  ]);
  const kicker = () => ({ placeholder: { options: { name: "kicker", type: "body", x: M, y: 0.3, w: 8, h: 0.32, fontSize: 12, bold: true, color: C.ORANGE, margin: 0, valign: "middle" }, text: "01　セクション名" } });
  const title = () => ({ placeholder: { options: { name: "title", type: "title", x: M, y: 0.8, w: 11.2, h: 0.6, fontSize: 24, bold: true, color: C.INK, margin: 0, valign: "middle", align: "left" }, text: "タイトルは「言いたいこと」を1文で書く" } });
  const source = () => ({ placeholder: { options: { name: "source", type: "body", x: M, y: 6.68, w: CW, h: 0.32, fontSize: 9, color: C.GREY, margin: 0, valign: "bottom" }, text: "出典：資料名（年月）／注記" } });
  const num = () => ({ x: W - M - 0.6, y: 7.08, w: 0.6, h: 0.25, fontSize: 8, color: C.GREY, align: "right", margin: 0 });
  const body = (name, x, y, w, h, text, valign) => ({ placeholder: { options: { name, type: "body", x, y, w, h, fontSize: 16, color: C.INK, margin: 0, valign: valign || "top", paraSpaceAfter: 10 }, text } });
  const leadBand = () => ([
    { rect: { x: M, y: 1.6, w: CW, h: 0.72, fill: { color: C.TINT }, line: { type: "none" } } },
    { placeholder: { options: { name: "lead", type: "body", x: M + 0.2, y: 1.6, w: CW - 0.4, h: 0.72, fontSize: 16, bold: true, color: C.INK, margin: 0, valign: "middle" }, text: "結論：このスライドで言いたいことを1〜2行で書く" } },
  ]);

  p.defineSlideMaster({ title: L.COVER, background: { color: C.INK }, objects: [
    wordmark(),
    { rect: { x: 0.8, y: 5.75, w: 5.2, h: 0.02, fill: { color: C.GREY }, line: { type: "none" } } },
    { placeholder: { options: { name: "kicker", type: "body", x: 0.8, y: 2.15, w: 11.7, h: 0.45, fontSize: 16, bold: true, color: C.ORANGE, margin: 0, valign: "middle" }, text: "案件名｜資料の種類" } },
    { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 2.75, w: 11.7, h: 1.75, fontSize: 48, bold: true, color: C.PAPER, margin: 0, valign: "top", align: "left" }, text: "資料タイトル" } },
    { placeholder: { options: { name: "subtitle", type: "body", x: 0.8, y: 4.6, w: 11.7, h: 0.8, fontSize: 22, color: C.SAND, margin: 0, valign: "top" }, text: "サブタイトル（この資料で決めたいこと）" } },
    { placeholder: { options: { name: "meta", type: "body", x: 0.8, y: 5.95, w: 11.7, h: 0.6, fontSize: 13, color: C.GREY, margin: 0, valign: "top" }, text: "2026年00月00日　会議名／作成者" } },
  ] });
  p.defineSlideMaster({ title: L.SECTION, background: { color: C.INK }, slideNumber: num(), objects: [
    wordmark(),
    { placeholder: { options: { name: "number", type: "body", x: 0.8, y: 2.3, w: 3, h: 1.2, fontSize: 66, bold: true, color: C.ORANGE, margin: 0, valign: "bottom" }, text: "01" } },
    { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 3.6, w: 11, h: 0.9, fontSize: 36, bold: true, color: C.PAPER, margin: 0, valign: "top", align: "left" }, text: "セクション名" } },
    { placeholder: { options: { name: "lead", type: "body", x: 0.8, y: 4.6, w: 11.7, h: 0.8, fontSize: 20, color: C.SAND, margin: 0, valign: "top" }, text: "このセクションで伝えることを1行で" } },
    { text: { text: FOOT, options: { x: M, y: 7.08, w: 4, h: 0.25, fontSize: 8, color: C.GREY, margin: 0 } } },
  ] });
  p.defineSlideMaster({ title: L.TITLE, background: { color: C.PAPER }, slideNumber: num(), objects: [...lightFrame(), kicker(), title(), source()] });
  p.defineSlideMaster({ title: L.LEAD_BODY, background: { color: C.PAPER }, slideNumber: num(), objects: [...lightFrame(), kicker(), title(), ...leadBand(), body("body", AREA_LEAD.x, AREA_LEAD.y, AREA_LEAD.w, AREA_LEAD.h, "本文を入力"), source()] });
  p.defineSlideMaster({ title: L.LEAD, background: { color: C.PAPER }, slideNumber: num(), objects: [...lightFrame(), kicker(), title(), ...leadBand(), source()] });
  p.defineSlideMaster({ title: L.TWO, background: { color: C.PAPER }, slideNumber: num(), objects: [...lightFrame(), kicker(), title(),
    { rect: { x: M, y: 1.7, w: 6.04, h: 4.8, fill: { color: C.MIST }, line: { type: "none" } } },
    { rect: { x: 6.79, y: 1.7, w: 6.04, h: 4.8, fill: { color: C.MIST }, line: { type: "none" } } },
    body("left", M + 0.45, 2.0, 5.14, 4.2, "左：本文を入力", "middle"), body("right", 7.24, 2.0, 5.14, 4.2, "右：本文を入力", "middle"), source()] });
  p.defineSlideMaster({ title: L.PHOTO, background: { color: C.PAPER }, slideNumber: num(), objects: [...lightFrame(), kicker(), title(),
    { rect: { x: M, y: 1.7, w: 6.4, h: 4.8, fill: { color: C.MIST }, line: { type: "none" } } },
    { placeholder: { options: { name: "photo", type: "image", x: M, y: 1.7, w: 6.4, h: 4.8, color: C.GREY }, text: "写真を挿入" } },
    body("body", 7.3, 1.7, 5.53, 4.8, "写真から読み取ってほしいことを書く"), source()] });
  p.defineSlideMaster({ title: L.CLOSING, background: { color: C.INK }, objects: [
    wordmark(),
    { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 2.7, w: 11, h: 1.0, fontSize: 48, bold: true, color: C.PAPER, margin: 0, valign: "top", align: "left" }, text: "Thank you" } },
    { placeholder: { options: { name: "lead", type: "body", x: 0.8, y: 3.95, w: 11.7, h: 0.8, fontSize: 20, color: C.SAND, margin: 0, valign: "top" }, text: "次のアクション／ご相談事項" } },
    { placeholder: { options: { name: "meta", type: "body", x: 0.8, y: 5.4, w: 11.7, h: 1.0, fontSize: 13, color: C.GREY, margin: 0, valign: "top" }, text: "株式会社FIKA　担当：氏名／メールアドレス" } },
  ] });
}

// ---- deck ----
function newDeck(o = {}) {
  const p = new PptxGenJS();
  p.layout = "LAYOUT_WIDE";
  p.theme = { headFontFace: THEME.font, bodyFontFace: THEME.font };
  p.title = o.title || "FIKA"; p.company = "株式会社FIKA"; p.author = o.author || "FIKA";
  defineLayouts(p);
  return p;
}

// ---- fixed frames ----
function cover(p, o) {
  const s = p.addSlide({ masterName: L.COVER });
  s.addText(o.kicker || " ", { placeholder: "kicker" }); s.addText(o.title, { placeholder: "title" });
  s.addText(o.subtitle || " ", { placeholder: "subtitle" }); s.addText(o.meta || " ", { placeholder: "meta" });
  return s;
}
function section(p, o) {
  const s = p.addSlide({ masterName: L.SECTION });
  s.addText(o.no || " ", { placeholder: "number" }); s.addText(o.title, { placeholder: "title" }); s.addText(o.lead || " ", { placeholder: "lead" });
  return s;
}
function head(s, o) {
  s.addText(((o.no ? o.no + "　" : "") + (o.section || "")) || " ", { placeholder: "kicker" });
  s.addText(o.title, { placeholder: "title" });
  s.addText(o.source || " ", { placeholder: "source" });
  if (o.lead) s.addText([{ text: (o.lead.label || "結論") + "　", options: { color: C.ORANGE } }, { text: o.lead.text }], { placeholder: "lead" });
}
// Light content slide. o = { no, section, title, source, lead: {label, text} }.
// Returns the slide; put the content anywhere inside B.AREA (or B.AREA_LEAD when `lead` is given).
function slide(p, o) {
  const s = p.addSlide({ masterName: o.lead ? L.LEAD : L.TITLE });
  head(s, o); return s;
}
// Bulleted body. o.items = ["...", ...] or pptxgenjs runs.
function bullets(p, o) {
  const s = p.addSlide({ masterName: L.LEAD_BODY });
  head(s, { ...o, lead: o.lead || { label: "結論", text: " " } });
  s.addText(runs(o.items), { placeholder: "body" }); return s;
}
// o.left / o.right = { heading, color, items }
function twoCol(p, o) {
  const s = p.addSlide({ masterName: L.TWO }); head(s, o);
  for (const k of ["left", "right"]) {
    const c = o[k];
    s.addText([{ text: c.heading, options: { bold: true, color: c.color || C.NAVY, breakLine: true } }, ...runs(c.items)], { placeholder: k });
  }
  return s;
}
// o.image = file path (optional; when omitted the picture placeholder stays empty for the user to fill)
function photo(p, o) {
  const s = p.addSlide({ masterName: L.PHOTO }); head(s, o);
  if (o.image) s.addImage({ path: o.image, x: M, y: 1.7, w: 6.4, h: 4.8, sizing: { type: "cover", w: 6.4, h: 4.8 }, altText: o.alt || o.title });
  s.addText(o.heading ? [{ text: o.heading, options: { bold: true, color: C.ORANGE, breakLine: true } }, ...runs(o.items)] : runs(o.items), { placeholder: "body" });
  return s;
}
function closing(p, o = {}) {
  const s = p.addSlide({ masterName: L.CLOSING });
  s.addText(o.title || "Thank you", { placeholder: "title" }); s.addText(o.lead || " ", { placeholder: "lead" });
  s.addText(o.meta || "株式会社FIKA", { placeholder: "meta" }); return s;
}
function runs(items) {
  return (items || []).map((t, i, a) => typeof t === "string" ? { text: t, options: { bullet: { indent: 18 }, breakLine: i < a.length - 1 } } : t);
}

// ---- building blocks for the free body area ----
// Text box with house defaults (ink, 14pt, top-left, no inner margin).
function text(s, str, o) { return s.addText(str, { isTextBox: true, margin: 0, color: C.INK, fontSize: 14, valign: "top", ...o }); }
function box(s, x, y, w, h, color, name) { return s.addShape("rect", { x, y, w, h, fill: { color: color || C.MIST }, line: { type: "none" }, objectName: name }); }

// ---- reference patterns: OPTIONAL. Use only when the user gave no layout instruction that fits better. ----
// Equal cards. items = [{ no, heading, text, accent }]; o = { y, h } (defaults fill AREA_LEAD)
function cards(s, items, o = {}) {
  const y = o.y ?? AREA_LEAD.y, h = o.h ?? 3.7, gap = 0.15, w = (CW - gap * (items.length - 1)) / items.length;
  items.forEach((it, i) => {
    const x = M + i * (w + gap);
    box(s, x, y, w, h, C.MIST, "card " + (i + 1));
    let ty = y + 0.25;
    if (it.no) { text(s, it.no, { x: x + 0.3, y: ty, w: w - 0.6, h: 0.7, fontSize: 32, bold: true, color: it.accent ? C.ORANGE : C.NAVY }); ty += 0.9; }
    text(s, it.heading, { x: x + 0.3, y: ty, w: w - 0.6, h: 0.45, fontSize: 18, bold: true });
    text(s, it.text, { x: x + 0.3, y: ty + 0.65, w: w - 0.6, h: h - (ty - y) - 0.85, fontSize: 14, paraSpaceAfter: 6 });
  });
}
// Comparison table. o = { headers, rows, colW, highlight (column index), y, rowH }
function table(s, o) {
  const hi = o.highlight ?? -1;
  const th = (t, i) => ({ text: t, options: { bold: true, color: C.PAPER, fill: { color: i === hi ? C.ORANGE : C.NAVY }, fontSize: 14, valign: "middle" } });
  const td = (t, i) => ({ text: String(t), options: { fontSize: 14, color: C.INK, valign: "middle", bold: i === 0 || i === hi, ...(i === hi ? { fill: { color: C.TINT } } : {}) } });
  const n = o.headers.length;
  s.addTable([o.headers.map(th), ...o.rows.map(r => r.map(td))], {
    x: M, y: o.y ?? AREA_LEAD.y, w: CW, colW: o.colW || Array(n).fill(CW / n), rowH: o.rowH || 0.74,
    border: { type: "solid", color: HEX.SAND, pt: 0.75 }, margin: [0, 0.15, 0, 0.15], objectName: "table",
  });
}
// Big-number tiles stacked vertically. items = [{ value, unit, label, accent }]; o = { x, y, w, h }
function stats(s, items, o = {}) {
  const x = o.x ?? M, y0 = o.y ?? AREA.y, w = o.w ?? 3.6, h = o.h ?? 1.4, gap = 0.2;
  items.forEach((it, i) => {
    const y = y0 + i * (h + gap), col = it.accent ? C.ORANGE : C.INK;
    box(s, x, y, w, h, C.MIST, "stat " + it.label);
    s.addText([{ text: String(it.value), options: { fontSize: 40, bold: true, color: col } }, { text: " " + (it.unit || ""), options: { fontSize: 14, bold: true, color: col } }],
      { isTextBox: true, x: x + 0.25, y: y + 0.12, w: w - 0.5, h: 0.75, margin: 0, valign: "bottom" });
    text(s, it.label, { x: x + 0.25, y: y + 0.92, w: w - 0.5, h: 0.3, fontSize: 12, color: C.GREY });
  });
}
// Left-to-right steps. items = [{ step, heading, when, text, now }]; o = { y, h }
function steps(s, items, o = {}) {
  const y = o.y ?? AREA_LEAD.y, h = o.h ?? 3.3, gap = 0.26, w = (CW - gap * (items.length - 1)) / items.length;
  items.forEach((it, i) => {
    const x = M + i * (w + gap);
    box(s, x, y, w, 0.55, it.now ? C.ORANGE : C.NAVY, "step head " + (i + 1));
    s.addText(it.step || "STEP " + (i + 1), { isTextBox: true, x: x + 0.2, y, w: w - 0.4, h: 0.55, fontSize: 13, bold: true, color: C.PAPER, valign: "middle", margin: 0 });
    box(s, x, y + 0.55, w, h, it.now ? C.TINT : C.MIST, "step body " + (i + 1));
    text(s, it.heading, { x: x + 0.2, y: y + 0.8, w: w - 0.4, h: 0.45, fontSize: 18, bold: true });
    if (it.when) text(s, it.when, { x: x + 0.2, y: y + 1.35, w: w - 0.4, h: 0.3, fontSize: 12, bold: true, color: it.now ? C.ORANGE : C.GREY });
    const ty = it.when ? 1.85 : 1.45; // no date line → body text moves up
    text(s, it.text || "", { x: x + 0.2, y: y + ty, w: w - 0.4, h: h + 0.55 - ty - 0.2, fontSize: 14 });
    if (i < items.length - 1) text(s, "›", { x: x + w, y: y + 0.55 + h / 2 - 0.25, w: gap, h: 0.5, fontSize: 20, bold: true, color: C.GREY, align: "center", valign: "middle" });
  });
}
// House options for a native chart: s.addChart(p.charts.BAR, data, { ...B.chartOpts("タイトル", data.length), x, y, w, h })
// nSeries = number of data series (a one-series chart given several colors paints every bar differently).
function chartOpts(title, nSeries = 1) {
  return {
    chartColors: [HEX.NAVY, HEX.ORANGE, HEX.GREEN, HEX.GREY, HEX.SAND].slice(0, nSeries), barGapWidthPct: 60,
    showTitle: !!title, title, titleFontSize: 12, titleFontFace: "+mn-lt", titleColor: HEX.INK,
    showValue: true, dataLabelFontSize: 11, dataLabelFontFace: "+mn-lt", dataLabelColor: HEX.INK,
    catAxisLabelFontFace: "+mn-lt", valAxisLabelFontFace: "+mn-lt", catAxisLabelFontSize: 11, valAxisLabelFontSize: 10,
    catAxisLabelColor: HEX.GREY, valAxisLabelColor: HEX.GREY, valGridLine: { color: HEX.GRID, size: 0.5 }, catGridLine: { style: "none" },
    legendFontFace: "+mn-lt", legendFontSize: 10, legendColor: HEX.GREY,
  };
}

// ---- save: write the file, then fix what pptxgenjs cannot do ----
//  1. write the FIKA colors and Japanese font into the theme
//  2. picture placeholder -> a real one (inserted photos are cropped to the frame)
//  3. page number -> a field on the layout (slides added later in PowerPoint keep it)
//  4. Japanese font hints: no Simplified-Chinese charset, lang="ja-JP"
async function save(p, file) {
  await p.writeFile({ fileName: file });
  const z = await JSZip.loadAsync(fs.readFileSync(file));
  const names = Object.keys(z.files);
  const rd = n => z.file(n).async("string");
  const ja = x => x.replace(/lang="en-US"/g, 'lang="ja-JP"').replace(/<a:(ea|cs) typeface="([^"]+)"[^>]*\/>/g, '<a:$1 typeface="$2"/>');

  for (const n of names.filter(n => /ppt\/theme\/theme\d+\.xml$/.test(n))) {
    let x = await rd(n);
    for (const [k, v] of Object.entries(THEME.colors)) x = x.replace(new RegExp(`<a:${k}>[\\s\\S]*?</a:${k}>`), `<a:${k}><a:srgbClr val="${v}"/></a:${k}>`);
    x = x.replace(/<a:theme([^>]*) name="[^"]*"/, `<a:theme$1 name="${THEME.name}"`).replace(/<a:clrScheme name="[^"]*"/, `<a:clrScheme name="${THEME.name}"`)
      .replace(/<a:ea typeface="[^"]*"\/>/g, `<a:ea typeface="${THEME.font}"/>`)
      .replace(/<a:font script="Jpan" typeface="[^"]*"\/>/g, `<a:font script="Jpan" typeface="${THEME.font}"/>`); // a ja-JP run takes the Jpan script font
    z.file(n, x);
  }
  const picIdx = {}; // layout file -> [idx] of picture placeholders
  for (const n of names.filter(n => /ppt\/slideLayouts\/slideLayout\d+\.xml$/.test(n))) {
    let x = await rd(n); const idxs = [];
    x = x.replace(/<p:ph\b([^>]*?)\/>/g, (m, a) => { if (/type=/.test(a)) return m; idxs.push(a.match(/idx="(\d+)"/)[1]); return `<p:ph type="pic"${a.replace(/\s+/g, " ")}/>`; });
    x = x.replace(/<p:nvPr>\s*<p:ph type="sldNum"[^>]*\/>\s*<\/p:nvPr>/g, "<p:nvPr/>");
    picIdx[path.posix.basename(n)] = idxs; z.file(n, ja(x));
  }
  for (const n of names.filter(n => /ppt\/slideMasters\/slideMaster\d+\.xml$/.test(n))) z.file(n, ja(await rd(n)));
  for (const n of names.filter(n => /ppt\/slides\/slide\d+\.xml$/.test(n))) {
    let x = await rd(n);
    const rel = await rd(n.replace("slides/", "slides/_rels/") + ".rels");
    const idxs = picIdx[(rel.match(/slideLayouts\/(slideLayout\d+\.xml)/) || [])[1]] || [];
    x = x.replace(/<p:ph\b([^>]*?)\/>/g, (m, a) => (!/type=/.test(a) && idxs.some(i => a.includes(`idx="${i}"`))) ? `<p:ph type="pic"${a.replace(/\s+/g, " ")}/>` : m);
    x = x.split(/(?=<p:sp>)/).map(part => /<p:ph type="sldNum"/.test(part) ? part.slice(part.indexOf("</p:sp>") + 7) : part).join("");
    z.file(n, ja(x));
  }
  fs.writeFileSync(file, await z.generateAsync({ type: "nodebuffer", compression: "DEFLATE" }));
  return file;
}

module.exports = { THEME, HEX, C, W, H, M, CW, AREA, AREA_LEAD, L, FOOT, newDeck, cover, section, slide, bullets, twoCol, photo, closing, head, text, box, cards, table, stats, steps, chartOpts, save };
