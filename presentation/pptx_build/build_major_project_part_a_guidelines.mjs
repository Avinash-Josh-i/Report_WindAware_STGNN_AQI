import fs from "node:fs/promises";
import path from "node:path";
import { Presentation, PresentationFile } from "@oai/artifact-tool";

const ROOT = "D:/proposal presentation latex/-latex-presentation-beamer-template-tcioe-main";
const OUT = path.join(ROOT, "major project part a guidelines.pptx");
const PREVIEW_DIR = path.join(ROOT, "pptx_build", "preview");

const W = 1280;
const H = 720;
const BLACK = "#000000";
const WHITE = "#ffffff";
const GRID = "#d9d9d9";
const LIGHT = "#f2f2f2";

const sources = [
  "Source: post_midterm_development_and_research.pdf",
  "Source: Major_Project_Synopsis_Thapathali_Format.pdf",
  "Guideline: 1. Slide Design Guidelines (Student Presentation).pdf",
  "Guideline: 3. Final Slide Guidelines - Major Project (Part-A, Batch 2079).pdf",
  "Guideline: 4. Presentation Flow for Progress Checkpoint.pdf",
];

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
    fontSize: style.fontSize ?? 28,
    bold: style.bold ?? false,
    color: style.color ?? BLACK,
    alignment: style.alignment ?? "left",
  };
  return shape;
}

function addTitle(slide, title) {
  addText(slide, title, { left: 64, top: 38, width: 1152, height: 52 }, {
    fontSize: 38,
    bold: true,
    alignment: "center",
  });
}

function addFooter(slide, n) {
  addText(slide, "August 2026", { left: 34, top: 680, width: 220, height: 26 }, {
    fontSize: 16,
    color: "#666666",
  });
  addText(slide, String(n), { left: 1184, top: 680, width: 60, height: 26 }, {
    fontSize: 16,
    color: "#666666",
    alignment: "right",
  });
}

function notes(slide, extra = []) {
  slide.speakerNotes.textFrame.setText(["[Sources]", ...sources, ...extra]);
  slide.speakerNotes.setVisible(true);
}

function bulletSlide(slide, items, startY = 150) {
  items.forEach((item, i) => {
    const y = startY + i * 86;
    addText(slide, "-", { left: 120, top: y, width: 28, height: 36 }, {
      fontSize: 28,
      bold: true,
    });
    addText(slide, item, { left: 158, top: y, width: 980, height: 74 }, {
      fontSize: 28,
    });
  });
}

function addBox(slide, text, x, y, w, h, fontSize = 24) {
  slide.shapes.add({
    geometry: "rect",
    position: { left: x, top: y, width: w, height: h },
    fill: WHITE,
    line: { style: "solid", fill: BLACK, width: 1.4 },
  });
  addText(slide, text, { left: x + 12, top: y + 12, width: w - 24, height: h - 20 }, {
    fontSize,
    alignment: "center",
  });
}

function addArrow(slide, x1, y1, x2, y2) {
  slide.shapes.add({
    geometry: "line",
    position: {
      left: Math.min(x1, x2),
      top: Math.min(y1, y2),
      width: Math.abs(x2 - x1),
      height: Math.abs(y2 - y1),
    },
    fill: "none",
    line: { style: "solid", fill: BLACK, width: 1.5, endArrowType: "triangle" },
  });
}

function addSimpleTable(slide, values, frame, colWidths = undefined, fontSize = 24) {
  const table = slide.tables.add({
    rows: values.length,
    columns: values[0].length,
    left: frame.left,
    top: frame.top,
    width: frame.width,
    height: frame.height,
    values,
    ...(colWidths ? { columnWidths: colWidths } : {}),
  });
  table.borders.assign({ style: "solid", fill: BLACK, width: 1 });
  for (let r = 0; r < values.length; r++) {
    for (let c = 0; c < values[0].length; c++) {
      const cell = table.getCell(r, c);
      cell.text.style = { fontFace: "Arial", fontSize, color: BLACK, bold: r === 0 };
      cell.fill = r === 0 ? LIGHT : WHITE;
    }
  }
  return table;
}

function addBarChart(slide, title, labels, values, x, y, w, h) {
  addText(slide, title, { left: x, top: y - 48, width: w, height: 36 }, {
    fontSize: 28,
    bold: true,
    alignment: "center",
  });
  const max = Math.max(...values) * 1.12;
  const barW = w / labels.length - 32;
  values.forEach((value, i) => {
    const bh = (value / max) * h;
    const bx = x + i * (w / labels.length) + 20;
    const by = y + h - bh;
    slide.shapes.add({
      geometry: "rect",
      position: { left: bx, top: by, width: barW, height: bh },
      fill: i === values.indexOf(Math.min(...values)) ? "#666666" : "#cccccc",
      line: { style: "solid", fill: BLACK, width: 1 },
    });
    addText(slide, value.toFixed(3), { left: bx, top: by - 38, width: barW, height: 32 }, {
      fontSize: 24,
      alignment: "center",
    });
    addText(slide, labels[i], { left: bx - 8, top: y + h + 16, width: barW + 16, height: 34 }, {
      fontSize: 24,
      alignment: "center",
    });
  });
  slide.shapes.add({
    geometry: "line",
    position: { left: x, top: y + h, width: w, height: 0 },
    line: { style: "solid", fill: BLACK, width: 1 },
    fill: "none",
  });
}

async function main() {
  await fs.mkdir(PREVIEW_DIR, { recursive: true });
  const deck = Presentation.create({ slideSize: { width: W, height: H } });
  const slides = [];

  function slide(title) {
    const s = deck.slides.add();
    s.background.fill = WHITE;
    slides.push(s);
    addTitle(s, title);
    addFooter(s, slides.length);
    notes(s);
    return s;
  }

  let s = deck.slides.add();
  s.background.fill = WHITE;
  slides.push(s);
  addText(s, "EXPLAINABLE WIND-AWARE", { left: 80, top: 94, width: 1120, height: 58 }, { fontSize: 44, bold: true, alignment: "center" });
  addText(s, "SPATIO-TEMPORAL GRAPH NEURAL NETWORK", { left: 80, top: 154, width: 1120, height: 58 }, { fontSize: 40, bold: true, alignment: "center" });
  addText(s, "FOR AIR QUALITY FORECASTING", { left: 80, top: 214, width: 1120, height: 58 }, { fontSize: 40, bold: true, alignment: "center" });
  addText(s, "Major Project Part-A", { left: 80, top: 300, width: 1120, height: 42 }, { fontSize: 28, bold: true, alignment: "center" });
  addText(s, "Aman Singh (THA079BCT002)", { left: 120, top: 392, width: 520, height: 32 }, { fontSize: 22, bold: true });
  addText(s, "Avinash Joshi (THA079BCT007)", { left: 660, top: 392, width: 520, height: 32 }, { fontSize: 22, bold: true });
  addText(s, "Kaushik Rayamajhi (THA079BCT018)", { left: 120, top: 436, width: 520, height: 32 }, { fontSize: 22, bold: true });
  addText(s, "Nirika Lamichhane (THA079BCT024)", { left: 660, top: 436, width: 520, height: 32 }, { fontSize: 22, bold: true });
  addText(s, "Department of Electronics and Computer Engineering", { left: 80, top: 536, width: 1120, height: 30 }, { fontSize: 20, alignment: "center" });
  addText(s, "Institute of Engineering, Thapathali Campus", { left: 80, top: 570, width: 1120, height: 30 }, { fontSize: 20, alignment: "center" });
  addText(s, "August 2026", { left: 80, top: 604, width: 1120, height: 30 }, { fontSize: 20, alignment: "center" });
  notes(s);

  s = slide("Project Objectives");
  bulletSlide(s, [
    "Construct a wind-aware dynamic graph for Kathmandu Valley PM2.5 stations",
    "Forecast next-hour PM2.5 using spatio-temporal graph neural networks",
    "Compare the proposed model against Persistence, Ridge, RF, XGBoost, and LSTM",
    "Support estimation at selected unmonitored or hidden station locations",
    "Provide interpretable feature-level and graph-level explanations",
  ]);

  s = slide("System Block Diagram");
  addBox(s, "OpenAQ\nPM2.5", 80, 165, 180, 86);
  addBox(s, "Open-Meteo\nWeather", 80, 330, 180, 86);
  addBox(s, "Canonical\nHourly Merge", 360, 248, 210, 92);
  addBox(s, "Feature And\nTarget Builder", 660, 248, 220, 92);
  addBox(s, "Baselines And\nResidual LSTM", 970, 155, 230, 86);
  addBox(s, "Policy-B\nGraph Dataset", 970, 335, 230, 86);
  addBox(s, "Residual\nGAT-GRU", 610, 510, 260, 78);
  addText(s, "->", { left: 292, top: 280, width: 50, height: 36 }, { fontSize: 30, bold: true, alignment: "center" });
  addText(s, "->", { left: 588, top: 276, width: 50, height: 36 }, { fontSize: 30, bold: true, alignment: "center" });
  addText(s, "->", { left: 900, top: 190, width: 50, height: 36 }, { fontSize: 30, bold: true, alignment: "center" });
  addText(s, "->", { left: 900, top: 370, width: 50, height: 36 }, { fontSize: 30, bold: true, alignment: "center" });
  addText(s, "v", { left: 730, top: 424, width: 50, height: 42 }, { fontSize: 30, bold: true, alignment: "center" });

  s = slide("Dataset Exploration");
  addSimpleTable(s, [
    ["Dataset Item", "Value"],
    ["Canonical PM2.5 datasets", "56"],
    ["Prepared datasets", "53"],
    ["Eligible split datasets", "51"],
    ["Prepared rows", "201,658"],
    ["Chronological split", "70 / 15 / 15"],
  ], { left: 185, top: 150, width: 910, height: 410 }, [560, 350], 26);

  s = slide("Mathematical Modeling");
  addText(s, "Wind components:", { left: 130, top: 150, width: 1010, height: 34 }, { fontSize: 28, bold: true });
  addText(s, "u(t) = -s(t) sin(phi(t))", { left: 180, top: 210, width: 900, height: 36 }, { fontSize: 30, alignment: "center" });
  addText(s, "v(t) = -s(t) cos(phi(t))", { left: 180, top: 260, width: 900, height: 36 }, { fontSize: 30, alignment: "center" });
  addText(s, "Residual target:", { left: 130, top: 350, width: 1010, height: 34 }, { fontSize: 28, bold: true });
  addText(s, "delta y(t+1) = PM2.5(t+1) - PM2.5(t)", { left: 180, top: 410, width: 900, height: 36 }, { fontSize: 30, alignment: "center" });

  s = slide("Algorithm Workflow");
  const x = 145;
  const w = 990;
  const ys = [130, 218, 306, 394, 482];
  ["Validate hourly data", "Build 24-hour windows", "Train temporal baseline", "Apply graph masks", "Train residual GAT-GRU"].forEach((t, i) => addBox(s, t, x, ys[i], w, 56, 26));
  for (let i = 0; i < ys.length - 1; i++) addArrow(s, 640, ys[i] + 56, 640, ys[i + 1]);

  s = slide("Overall Working");
  bulletSlide(s, [
    "Hourly PM2.5 and weather records are synchronized station-wise",
    "The model predicts PM2.5 exactly one hour ahead",
    "Input and target masks preserve missing PM2.5 without imputation",
    "Source-station wind controls directed dynamic graph edge weights",
    "The final model predicts residual correction over Persistence",
  ]);

  s = slide("Result: Temporal Validation");
  addSimpleTable(s, [
    ["Validation Item", "Before", "After"],
    ["Invalid transitions", "4,501", "0"],
    ["Duplicate merged timestamps", "Present", "0"],
    ["Lag-1 correctness", "98.97%", "100%"],
    ["Lag-24 correctness", "97.77%", "100%"],
    ["Rolling-24 correctness", "97.77%", "100%"],
  ], { left: 110, top: 142, width: 1060, height: 420 }, [480, 290, 290], 24);

  s = slide("Result: Classical Baselines");
  addBarChart(s, "Pooled Test RMSE", ["Persistence", "Ridge", "Random\nForest", "XGBoost"], [12.083, 12.591, 11.653, 11.813], 170, 210, 940, 300);

  s = slide("Result: Feature Ablation");
  addBarChart(s, "Validation RMSE", ["History", "+ Time", "+ Weather", "+ Wind"], [13.407, 12.499, 12.497, 12.449], 170, 210, 940, 300);

  s = slide("Result: Temporal Models");
  addBarChart(s, "Matched Validation RMSE", ["Persistence", "Random\nForest", "Direct\nLSTM", "Residual\nLSTM"], [11.848, 12.233, 15.021, 10.588], 170, 210, 940, 300);

  s = slide("Result: Policy-B Graph Dataset");
  addSimpleTable(s, [
    ["Protocol Item", "Value"],
    ["Context graph nodes", "41"],
    ["Supervised forecast nodes", "39"],
    ["Directed context edges", "204"],
    ["Train windows", "3,691"],
    ["Validation windows", "718"],
    ["Test windows", "795"],
  ], { left: 165, top: 132, width: 950, height: 460 }, [620, 330], 24);

  s = slide("Analysis: Model Comparison");
  addSimpleTable(s, [
    ["Model", "Main Finding"],
    ["Persistence", "Best MAE reference"],
    ["Ridge", "Does not beat Persistence"],
    ["Random Forest", "Best held-out RMSE"],
    ["Direct LSTM", "Valid negative result"],
    ["Residual LSTM", "Best validation RMSE"],
  ], { left: 115, top: 145, width: 1050, height: 420 }, [390, 660], 24);

  s = slide("Analysis: Error Reasons");
  bulletSlide(s, [
    "Persistence is highly competitive because PM2.5 changes slowly hour-to-hour",
    "Very low station-level target variance can distort macro R2",
    "Station deployment timing is uneven across the monitoring network",
    "Local wind features show heterogeneous effects across stations",
    "Sparse masks are unavoidable for graph-window training",
  ]);

  s = slide("Demo Progress");
  bulletSlide(s, [
    "Canonical hourly data pipeline runs from raw sources to prepared splits",
    "Baseline evaluation scripts reproduce matched-row comparison results",
    "Residual LSTM baseline is implemented and validation-tested",
    "Static graph, dynamic wind edges, snapshots, and windows are generated",
    "Policy-B graph protocol is frozen for graph-model training",
  ]);

  s = slide("Completed And Remaining Tasks");
  addSimpleTable(s, [
    ["Completed", "Remaining"],
    ["Canonical hourly data", "Policy-B graph loader"],
    ["Fair baseline frame", "Simple graph baseline"],
    ["Residual LSTM baseline", "Residual GAT-GRU"],
    ["Dynamic wind edges", "Graph ablation study"],
    ["Policy-B graph protocol", "Dashboard and XAI"],
  ], { left: 90, top: 142, width: 1100, height: 420 }, [550, 550], 24);

  s = slide("References");
  bulletSlide(s, [
    "OpenAQ API documentation for PM2.5 measurements and hourly intervals",
    "Open-Meteo Historical Weather API for station-coordinate meteorology",
    "Major Project Synopsis, Thapathali Campus format",
    "Post-Midterm Development and Research Record",
    "Detailed IEEE references are included in the submitted report",
  ]);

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
