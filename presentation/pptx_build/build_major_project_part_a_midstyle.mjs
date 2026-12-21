import fs from "node:fs/promises";
import path from "node:path";
import { Presentation, PresentationFile } from "@oai/artifact-tool";

const ROOT = "D:/proposal presentation latex/-latex-presentation-beamer-template-tcioe-main";
const OUT = path.join(ROOT, "major project part a midstyle.pptx");
const PREVIEW_DIR = path.join(ROOT, "pptx_build", "preview");
const W = 1280;
const H = 720;
const BLACK = "#000000";
const WHITE = "#ffffff";
const GRAY = "#9a9a9a";

const sources = [
  "Source: main_mid_presentation.pdf used as design reference",
  "Source: post_midterm_development_and_research.pdf",
  "Source: Major_Project_Synopsis_Thapathali_Format.pdf",
  "Assets: colored figures from src/images",
];

async function readImage(rel) {
  const bytes = await fs.readFile(path.join(ROOT, rel));
  return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
}

function addText(slide, text, position, style = {}) {
  const shape = slide.shapes.add({
    geometry: "textbox",
    position,
    fill: "none",
    line: { style: "solid", fill: "none", width: 0 },
  });
  shape.text = text;
  shape.text.style = {
    fontFace: "Arial",
    fontSize: style.fontSize ?? 34,
    bold: style.bold ?? false,
    color: style.color ?? BLACK,
    alignment: style.alignment ?? "left",
  };
  return shape;
}

function notes(slide) {
  slide.speakerNotes.textFrame.setText(["[Sources]", ...sources]);
  slide.speakerNotes.setVisible(true);
}

function title(slide, text) {
  addText(slide, text, { left: 48, top: 22, width: 1184, height: 78 }, {
    fontSize: 50,
    bold: true,
    alignment: "center",
  });
}

function footer(slide, n) {
  addText(slide, "August 2026", { left: 16, top: 680, width: 220, height: 28 }, {
    fontSize: 18,
    color: GRAY,
  });
  addText(slide, String(n), { left: 1212, top: 680, width: 48, height: 28 }, {
    fontSize: 18,
    color: GRAY,
    alignment: "right",
  });
}

function bullets(slide, items, y = 118, gaps = undefined, fontSize = 34) {
  let top = y;
  items.forEach((item, i) => {
    addText(slide, "•", { left: 90, top, width: 34, height: 44 }, { fontSize });
    addText(slide, item, { left: 132, top, width: 1050, height: 96 }, { fontSize });
    top += gaps?.[i] ?? 88;
  });
}

async function imageSlide(slide, rel, box, alt) {
  slide.images.add({
    blob: await readImage(rel),
    contentType: "image/png",
    alt,
    fit: "contain",
    position: box,
  });
}

function addTable(slide, values, frame, colWidths, fontSize = 30) {
  const table = slide.tables.add({
    rows: values.length,
    columns: values[0].length,
    left: frame.left,
    top: frame.top,
    width: frame.width,
    height: frame.height,
    values,
    columnWidths: colWidths,
  });
  table.borders.assign({ style: "solid", fill: BLACK, width: 1 });
  for (let r = 0; r < values.length; r++) {
    for (let c = 0; c < values[0].length; c++) {
      const cell = table.getCell(r, c);
      cell.text.style = { fontFace: "Arial", fontSize, color: BLACK, bold: r === 0 };
      cell.fill = WHITE;
    }
  }
  return table;
}

function colorBarChart(slide, chartTitle, labels, values, frame, options = {}) {
  const colors = options.colors ?? ["#4c72b0", "#dd8452", "#55a868", "#c44e52"];
  const max = Math.max(...values) * 1.18;
  addText(slide, chartTitle, { left: frame.left, top: frame.top - 58, width: frame.width, height: 44 }, {
    fontSize: 34,
    bold: true,
    alignment: "center",
  });
  slide.shapes.add({
    geometry: "line",
    position: { left: frame.left, top: frame.top + frame.height, width: frame.width, height: 0 },
    fill: "none",
    line: { style: "solid", fill: BLACK, width: 1.2 },
  });
  const slot = frame.width / values.length;
  const barW = slot * 0.58;
  values.forEach((value, i) => {
    const h = (value / max) * frame.height;
    const x = frame.left + i * slot + (slot - barW) / 2;
    const y = frame.top + frame.height - h;
    slide.shapes.add({
      geometry: "rect",
      position: { left: x, top: y, width: barW, height: h },
      fill: colors[i % colors.length],
      line: { style: "solid", fill: BLACK, width: 1 },
    });
    addText(slide, String(value), { left: x - 12, top: y - 36, width: barW + 24, height: 30 }, {
      fontSize: 26,
      alignment: "center",
    });
    addText(slide, labels[i], { left: frame.left + i * slot, top: frame.top + frame.height + 22, width: slot, height: 70 }, {
      fontSize: 28,
      alignment: "center",
    });
  });
}

function statusTable(slide, values, frame, fontSize = 28) {
  return addTable(slide, values, frame, [520, 300, 300], fontSize);
}

async function main() {
  await fs.mkdir(PREVIEW_DIR, { recursive: true });
  const deck = Presentation.create({ slideSize: { width: W, height: H } });
  const slides = [];

  function addSlide(t) {
    const s = deck.slides.add();
    s.background.fill = WHITE;
    slides.push(s);
    title(s, t);
    footer(s, slides.length);
    notes(s);
    return s;
  }

  let s = deck.slides.add();
  s.background.fill = WHITE;
  slides.push(s);
  addText(s, "EXPLAINABLE WIND-AWARE", { left: 80, top: 34, width: 1120, height: 58 }, { fontSize: 50, bold: true, alignment: "center" });
  addText(s, "SPATIO-TEMPORAL GRAPH NEURAL", { left: 80, top: 92, width: 1120, height: 58 }, { fontSize: 50, bold: true, alignment: "center" });
  addText(s, "NETWORK", { left: 80, top: 150, width: 1120, height: 58 }, { fontSize: 50, bold: true, alignment: "center" });
  addText(s, "FOR AIR QUALITY FORECASTING", { left: 80, top: 208, width: 1120, height: 58 }, { fontSize: 50, bold: true, alignment: "center" });
  addText(s, "Team Members:", { left: 72, top: 338, width: 430, height: 40 }, { fontSize: 34, bold: true });
  addText(s, "Aman Singh (THA079BCT002)\nAvinash Joshi (THA079BCT007)\nKaushik Rayamajhi (THA079BCT018)\nNirika Lamichhane (THA079BCT024)", { left: 72, top: 382, width: 650, height: 150 }, { fontSize: 29 });
  addText(s, "Supervised By:", { left: 820, top: 338, width: 350, height: 40 }, { fontSize: 34, bold: true });
  addText(s, "Er. Suwarna Lingden", { left: 820, top: 382, width: 350, height: 40 }, { fontSize: 29 });
  addText(s, "Department of Electronics and Computer Engineering", { left: 120, top: 590, width: 1040, height: 32 }, { fontSize: 28, alignment: "center" });
  addText(s, "Institute of Engineering, Thapathali Campus", { left: 120, top: 624, width: 1040, height: 32 }, { fontSize: 28, alignment: "center" });
  addText(s, "August 2026", { left: 120, top: 658, width: 1040, height: 32 }, { fontSize: 28, alignment: "center" });
  notes(s);

  s = addSlide("Presentation Outline");
  bullets(s, [
    "Objectives",
    "Methodology and system block diagram",
    "Dataset exploration and modeling equations",
    "Completed results",
    "Analysis and discussion of results",
    "Completed and remaining tasks",
    "References",
  ], 108, undefined, 33);

  s = addSlide("Objectives");
  bullets(s, [
    "To build a wind-aware dynamic graph from PM2.5 and meteorological data, incorporating distance, correlation, wind factors, and virtual nodes for spatial modeling.",
    "To develop and evaluate GAT-GRU and baseline models for PM2.5 forecasting with an explainable dashboard showing forecasts, AQI, spatial patterns, virtual nodes, and model insights.",
  ], 142, [190, 190], 32);

  s = addSlide("Methodology: System Block Diagram");
  await imageSlide(s, "src/images/sys_diagram.png", { left: 40, top: 100, width: 1200, height: 540 }, "System block diagram");

  s = addSlide("Methodology: Dataset Exploration");
  bullets(s, [
    "Canonical OpenAQ hourly layer contains 56 PM2.5 sensor datasets.",
    "Prepared forecasting datasets cover 201,658 model-ready rows.",
    "Chronological train, validation, and test splits are preserved.",
    "No random shuffling is used for time-series forecasting.",
    "Missing PM2.5 is kept explicit through masks and validity checks.",
  ], 116, [96, 88, 88, 88, 88], 33);

  s = addSlide("Methodology: Data Preparation");
  bullets(s, [
    "Merged station, weather, temporal, and wind-aligned feature layers.",
    "Rebuilt lag and rolling features using corrected hourly timestamps.",
    "Prepared direct targets and residual targets for fair comparison.",
    "Separated monitored nodes from hidden-node estimation experiments.",
  ], 132, [104, 96, 96, 96], 33);

  s = addSlide("Methodology: Mathematical Modeling");
  await imageSlide(s, "src/images/spatial_modeling.png", { left: 55, top: 116, width: 540, height: 420 }, "Spatial modeling figure");
  await imageSlide(s, "src/images/temporal_modeling.png", { left: 650, top: 116, width: 560, height: 420 }, "Temporal modeling figure");
  addText(s, "GAT models station influence; GRU models temporal PM2.5 patterns.", { left: 85, top: 598, width: 1110, height: 42 }, { fontSize: 28, alignment: "center" });

  s = addSlide("Methodology: Evaluation Protocol");
  bullets(s, [
    "One-hour-ahead PM2.5 forecasting is evaluated chronologically.",
    "Persistence is retained as the primary operational benchmark.",
    "Tree, linear, LSTM, and graph-ready datasets use matched splits.",
    "RMSE is emphasized because high-error events are decision-critical.",
  ], 132, [104, 96, 96, 96], 33);

  s = addSlide("Result: Timestamp Validation");
  statusTable(s, [
    ["Validation Item", "Before", "After"],
    ["Invalid adjacent transitions", "4,501", "0"],
    ["Duplicate merged timestamps", "Present", "0"],
    ["Lag-1 timestamp correctness", "98.97%", "100%"],
    ["Lag-24 timestamp correctness", "97.77%", "100%"],
    ["Rolling-24 correctness", "97.77%", "100%"],
  ], { left: 78, top: 130, width: 1124, height: 420 }, 28);
  addText(s, "Canonical hourly migration removed duplicate and irregular model-hour transitions.", { left: 85, top: 590, width: 1110, height: 42 }, { fontSize: 28, alignment: "center" });

  s = addSlide("Result: Baseline Comparison");
  colorBarChart(s, "Corrected Pooled Test RMSE", ["Persistence", "Ridge", "Random\nForest", "XGBoost"], [12.083, 12.591, 11.653, 11.813], { left: 150, top: 210, width: 980, height: 310 });
  addText(s, "Random Forest is the strongest completed learned model by pooled RMSE.", { left: 85, top: 612, width: 1110, height: 42 }, { fontSize: 28, alignment: "center" });

  s = addSlide("Result: Feature Ablation");
  colorBarChart(s, "Validation RMSE", ["History", "+ Time", "+ Weather", "+ Wind"], [13.407, 12.499, 12.497, 12.449], { left: 150, top: 210, width: 980, height: 310 }, {
    colors: ["#4c72b0", "#dd8452", "#55a868", "#c44e52"],
  });
  addText(s, "Cyclical time gives the largest gain; local wind adds a small conditional gain.", { left: 85, top: 612, width: 1110, height: 42 }, { fontSize: 28, alignment: "center" });

  s = addSlide("Result: Temporal Models");
  colorBarChart(s, "Matched Validation RMSE", ["Persistence", "Random\nForest", "Direct\nLSTM", "Residual\nLSTM"], [11.848, 12.233, 15.021, 10.588], { left: 150, top: 210, width: 980, height: 310 });
  addText(s, "Residual LSTM became the strongest validation-only temporal baseline.", { left: 85, top: 612, width: 1110, height: 42 }, { fontSize: 28, alignment: "center" });

  s = addSlide("Result: Policy-B Graph Dataset");
  addTable(s, [
    ["Protocol Item", "Value"],
    ["Context graph nodes", "41"],
    ["Supervised forecast nodes", "39"],
    ["Directed context edges", "204"],
    ["Train / validation / test windows", "3,691 / 718 / 795"],
    ["Train / validation / test targets", "73,662 / 4,766 / 14,542"],
  ], { left: 110, top: 120, width: 1060, height: 430 }, [660, 400], 28);
  addText(s, "The frozen graph protocol is ready for graph-model training.", { left: 85, top: 600, width: 1110, height: 42 }, { fontSize: 28, alignment: "center" });

  s = addSlide("Result: Dynamic Wind Graph");
  bullets(s, [
    "Wind direction and station geometry define directed context edges.",
    "Policy-B keeps only supervised forecast nodes in target evaluation.",
    "Hidden stations remain available for virtual-node estimation tests.",
    "The graph design is now frozen for GAT-GRU training.",
  ], 132, [104, 96, 96, 96], 33);

  s = addSlide("Analysis: Baseline Behavior");
  bullets(s, [
    "Correct hourly data semantics mattered more than adding model complexity.",
    "Persistence remains a serious benchmark for one-hour PM2.5 forecasting.",
    "Random Forest reduces larger squared errors but does not dominate every metric.",
  ], 132, [120, 104, 104], 34);

  s = addSlide("Analysis: Model Direction");
  bullets(s, [
    "Residual learning is better suited than direct absolute PM2.5 prediction.",
    "The graph protocol is now ready for spatial model training.",
    "Remaining gains depend on graph training, ablation, and XAI validation.",
  ], 132, [112, 104, 104], 34);

  s = addSlide("Completed Work");
  addTable(s, [
    ["Completed Item", "Status"],
    ["Canonical hourly PM2.5 layer", "Done"],
    ["Fair baseline evaluation", "Done"],
    ["Residual LSTM baseline", "Done"],
    ["Dynamic wind-edge weights", "Done"],
    ["Frozen Policy-B protocol", "Done"],
  ], { left: 130, top: 126, width: 1020, height: 438 }, [660, 360], 30);

  s = addSlide("Remaining Work");
  addTable(s, [
    ["Remaining Item", "Purpose"],
    ["Policy-B graph loader", "Train graph models"],
    ["Simple graph baseline", "Sanity-check graph benefit"],
    ["Residual GAT-GRU", "Final spatio-temporal model"],
    ["Graph and wind ablation", "Quantify each design choice"],
    ["Dashboard, XAI, virtual nodes", "Interpret and demonstrate outputs"],
  ], { left: 85, top: 126, width: 1110, height: 438 }, [500, 610], 28);

  s = addSlide("References [1]");
  await imageSlide(s, "pptx_build/mid_all-25.png", { left: 0, top: 0, width: 1280, height: 720 }, "Previous mid-presentation references page 1");

  s = addSlide("References [2]");
  await imageSlide(s, "pptx_build/mid_all-26.png", { left: 0, top: 0, width: 1280, height: 720 }, "Previous mid-presentation references page 2");

  for (const [index, sl] of slides.entries()) {
    const png = await deck.export({ slide: sl, format: "png", scale: 1 });
    await fs.writeFile(path.join(PREVIEW_DIR, `slide-${String(index + 1).padStart(2, "0")}.png`), new Uint8Array(await png.arrayBuffer()));
  }
  const pptx = await PresentationFile.exportPptx(deck);
  await pptx.save(OUT);
  console.log(`Saved ${OUT}`);
  console.log(`slides=${slides.length}`);
}

main().catch((error) => {
  console.error(error);
  process.exitCode = 1;
});
