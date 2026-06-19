#!/usr/bin/env node
/*
 * 看拼音写词语 worksheet generator.
 *
 * Usage:  node generate.js <input.json> <output.docx>
 *
 * Input JSON shape:
 * {
 *   "title": "看拼音，写词语",         // optional, defaults below
 *   "show_name_line": true,            // optional, default true
 *   "words": [
 *     { "hanzi": "散落", "pinyin": ["sàn", "luò"] },
 *     ...
 *   ],
 *   "layout": {                        // all optional
 *     "box": 760,                      // 田字格边长 (DXA, 1440 = 1 inch)
 *     "max_box_cols": 10,              // 用来推算每行词数：perRow = floor(max_box_cols / 词长)
 *     "per_row": { "2": 5, "3": 3 }    // 按词长覆盖每行词数
 *   }
 * }
 *
 * The caller (Claude) is responsible for supplying correct Hanyu Pinyin with
 * tone marks. One syllable per character; the number of 田字格 equals the number
 * of pinyin syllables. Use a bare vowel (no tone mark) for neutral tone, e.g.
 * 葫芦 -> ["hú", "lu"].
 */
const fs = require("fs");

// Resolve the globally-installed docx package regardless of cwd.
function loadDocx() {
  try { return require("docx"); } catch (e) {}
  const { execSync } = require("child_process");
  const root = execSync("npm root -g").toString().trim();
  return require(require("path").join(root, "docx"));
}
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, BorderStyle, WidthType, VerticalAlign, HeightRule,
} = loadDocx();

const [, , inPath, outPath] = process.argv;
if (!inPath || !outPath) {
  console.error("Usage: node generate.js <input.json> <output.docx>");
  process.exit(1);
}
const cfg = JSON.parse(fs.readFileSync(inPath, "utf8"));
const words = (cfg.words || []).filter((w) => w && w.pinyin && w.pinyin.length);
if (!words.length) { console.error("No words found in input."); process.exit(1); }

const L = cfg.layout || {};
const BOX = L.box || 760;
const HALF = Math.round(BOX / 2);
const CELLW = BOX + 80;                 // 田字格列宽（含右侧间隙）
const MAXCOLS = L.max_box_cols || 10;
const PERROW = L.per_row || {};
const CONTENT = 11906 - 1080 - 1080;    // A4 内容宽度（页边距各 1080 DXA）

const RED = "C0504D", RED_LIGHT = "D99694";
const noBorder = { style: BorderStyle.NONE, size: 0, color: "FFFFFF" };
const noBorders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder,
                    insideHorizontal: noBorder, insideVertical: noBorder };
const solid = { style: BorderStyle.SINGLE, size: 6, color: RED };
const dashed = { style: BorderStyle.DASHED, size: 4, color: RED_LIGHT };

function gridCell(top, bottom, left, right) {
  return new TableCell({
    width: { size: HALF, type: WidthType.DXA },
    margins: { top: 0, bottom: 0, left: 0, right: 0 },
    borders: { top, bottom, left, right },
    children: [new Paragraph({ children: [] })],
  });
}

// 一个田字格（2x2：实线外框 + 虚线十字）
function makeTianzige() {
  return new Table({
    width: { size: BOX, type: WidthType.DXA },
    columnWidths: [HALF, HALF],
    alignment: AlignmentType.CENTER,
    borders: noBorders,
    rows: [
      new TableRow({ height: { value: HALF, rule: HeightRule.EXACT }, children: [
        gridCell(solid, dashed, solid, dashed), gridCell(solid, dashed, dashed, solid)] }),
      new TableRow({ height: { value: HALF, rule: HeightRule.EXACT }, children: [
        gridCell(dashed, solid, solid, dashed), gridCell(dashed, solid, dashed, solid)] }),
    ],
  });
}

// 一个词块：拼音行 + 田字格行，逐列对齐
function wordBlock(syllables) {
  const n = syllables.length;
  const pinyinRow = new TableRow({ children: syllables.map((s) => new TableCell({
    width: { size: CELLW, type: WidthType.DXA },
    margins: { top: 0, bottom: 40, left: 0, right: 0 },
    borders: noBorders, verticalAlign: VerticalAlign.BOTTOM,
    children: [new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 0, line: 240 },
      children: [new TextRun({ text: String(s), font: "Times New Roman", size: 24 })] })],
  })) });
  const boxesRow = new TableRow({ children: syllables.map(() => new TableCell({
    width: { size: CELLW, type: WidthType.DXA },
    margins: { top: 0, bottom: 0, left: 0, right: 0 },
    borders: noBorders, verticalAlign: VerticalAlign.CENTER,
    children: [makeTianzige(), new Paragraph({ children: [], spacing: { after: 0, line: 1 } })],
  })) });
  return new Table({
    width: { size: CELLW * n, type: WidthType.DXA },
    columnWidths: Array(n).fill(CELLW),
    alignment: AlignmentType.CENTER, borders: noBorders,
    rows: [pinyinRow, boxesRow],
  });
}

// perRow 个词一行的分组表格
function buildSection(group, perRow) {
  const COLW = Math.floor(CONTENT / perRow);
  const rows = [];
  for (let i = 0; i < group.length; i += perRow) {
    const cells = [];
    for (let j = 0; j < perRow; j++) {
      const w = group[i + j];
      cells.push(new TableCell({
        width: { size: COLW, type: WidthType.DXA },
        margins: { top: 100, bottom: 240, left: 40, right: 40 },
        borders: noBorders, verticalAlign: VerticalAlign.TOP,
        children: w ? [wordBlock(w.pinyin), new Paragraph({ children: [], spacing: { after: 0, line: 1 } })]
                    : [new Paragraph({ children: [] })],
      }));
    }
    rows.push(new TableRow({ cantSplit: true, children: cells }));
  }
  return new Table({
    width: { size: COLW * perRow, type: WidthType.DXA },
    columnWidths: Array(perRow).fill(COLW), borders: noBorders, rows,
  });
}

// 按词长分组并升序排列（省纸）
const groups = new Map();
for (const w of words) {
  const len = w.pinyin.length;
  if (!groups.has(len)) groups.set(len, []);
  groups.get(len).push(w);
}
const lengths = [...groups.keys()].sort((a, b) => a - b);

const spacer = (h) => new Paragraph({ children: [], spacing: { after: h } });
const children = [];

const title = cfg.title || "看拼音，写词语";
children.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 120 },
  children: [new TextRun({ text: title, font: "SimSun", size: 44, bold: true })] }));
if (cfg.show_name_line !== false) {
  children.push(new Paragraph({ spacing: { after: 200 }, children: [
    new TextRun({ text: "班级：__________   ", font: "SimSun", size: 22 }),
    new TextRun({ text: "姓名：__________   ", font: "SimSun", size: 22 }),
    new TextRun({ text: "得分：__________", font: "SimSun", size: 22 }),
  ] }));
}

lengths.forEach((len, idx) => {
  const perRow = PERROW[String(len)] || Math.min(6, Math.max(1, Math.floor(MAXCOLS / len)));
  if (idx > 0) children.push(spacer(120));
  children.push(buildSection(groups.get(len), perRow));
});

const doc = new Document({
  styles: { default: { document: { run: { font: "SimSun", size: 22 } } } },
  sections: [{
    properties: { page: {
      size: { width: 11906, height: 16838 },
      margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 },
    } },
    children,
  }],
});

Packer.toBuffer(doc).then((buf) => {
  fs.writeFileSync(outPath, buf);
  console.log("Wrote " + outPath + " (" + words.length + " words)");
});
