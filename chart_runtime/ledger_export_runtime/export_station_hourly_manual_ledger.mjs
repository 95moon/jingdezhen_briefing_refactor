import fs from "node:fs/promises";
import path from "node:path";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const ledgerPath = process.env.STATION_HOURLY_LEDGER_JSON;
const outputPath = process.env.STATION_HOURLY_LEDGER_XLSX;
const targetYear = Number(process.env.STATION_HOURLY_LEDGER_YEAR);
const previewPath = process.env.STATION_HOURLY_LEDGER_PREVIEW;
if (!ledgerPath || !outputPath || !targetYear) {
  throw new Error("STATION_HOURLY_LEDGER_JSON, STATION_HOURLY_LEDGER_XLSX and STATION_HOURLY_LEDGER_YEAR are required");
}

const ledger = JSON.parse(await fs.readFile(ledgerPath, "utf8"));
const stationOrder = ["部陶研所", "老干部活动中心", "青少年活动中心", "兽医站"];
const pollutantOrder = ["PM2.5", "PM10", "SO2", "NO2", "CO", "O3"];

// [BEGINNER-GUIDE] 函数 finiteNumber()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 数字、原始观测、人工动作与备注展示。注明空值显示 ──
function finiteNumber(value) {
  if (typeof value === "number" && Number.isFinite(value)) return value;
  if (typeof value === "string" && value.trim() !== "") {
    const parsed = Number(value.trim());
    if (Number.isFinite(parsed)) return parsed;
  }
  return null;
}

// [BEGINNER-GUIDE] 函数 displayRaw()
// 关键输入：cell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function displayRaw(cell) {
  const numeric = finiteNumber(cell?.raw_numeric ?? cell?.heatmap_value);
  return numeric === null ? String(cell?.raw_text ?? "") : numeric;
}

// [BEGINNER-GUIDE] 函数 displayAction()
// 关键输入：cell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function displayAction(cell) {
  const action = String(cell?.manual_action ?? "normal").trim().toLowerCase() || "normal";
  const note = String(cell?.manual_note ?? "").trim();
  const manualValue = finiteNumber(cell?.manual_value);
  return action === "normal" && !note && manualValue === null ? "" : action;
}

// [BEGINNER-GUIDE] 函数 displayRowNote()
// 关键输入：record；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function displayRowNote(record) {
  const notes = [];
  for (const pollutant of pollutantOrder) {
    const cell = record.pollutants?.[pollutant] ?? {};
    if (!displayAction(cell)) continue;
    const note = String(cell.manual_note ?? "").trim();
    if (note) notes.push([pollutant, note]);
  }
  const unique = [...new Set(notes.map((item) => item[1]))];
  if (unique.length <= 1) return unique[0] ?? "";
  return notes.map(([pollutant, note]) => `${pollutant}：${note}`).join("；");
}

// [BEGINNER-GUIDE] 函数 displayObservationTime()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function displayObservationTime(value) {
  return String(value).replace("T", " ").slice(0, 16);
}

const headers = ["站点", "观测时间"];
for (const pollutant of pollutantOrder) {
  headers.push(`${pollutant}原始`, `${pollutant}操作`, `${pollutant}替换值`);
}
headers.push("人工备注");

const rowRecords = [];
for (const [stationIndex, station] of stationOrder.entries()) {
  const stationRecords = ledger.records?.[station] ?? {};
  for (const observationTime of Object.keys(stationRecords).sort()) {
    if (Number(observationTime.slice(0, 4)) !== targetYear) continue;
    rowRecords.push({ station, stationIndex, observationTime, record: stationRecords[observationTime] });
  }
}
rowRecords.sort((left, right) =>
  left.observationTime.localeCompare(right.observationTime)
  || left.stationIndex - right.stationIndex
);

const rows = [];
for (const { station, observationTime, record } of rowRecords) {
    const stationHourRow = [station, displayObservationTime(observationTime)];
    for (const pollutant of pollutantOrder) {
      const cell = record.pollutants?.[pollutant] ?? {};
      const action = displayAction(cell);
      stationHourRow.push(
        displayRaw(cell),
        action,
        action === "replace" ? finiteNumber(cell.manual_value) : null,
      );
    }
    stationHourRow.push(displayRowNote(record));
    rows.push(stationHourRow);
}

const workbook = Workbook.create();
const sheet = workbook.worksheets.add("四国控站小时人工质控");
sheet.showGridLines = false;
sheet.getRangeByIndexes(0, 0, 1, headers.length).values = [headers];
if (rows.length) sheet.getRangeByIndexes(1, 0, rows.length, headers.length).values = rows;
const usedRows = Math.max(2, rows.length + 1);
const usedCols = headers.length;
const used = sheet.getRangeByIndexes(0, 0, usedRows, usedCols);
used.format.font = { name: "Microsoft YaHei", size: 10, color: "#222222" };
used.format.borders = {
  insideHorizontal: { style: "thin", color: "#D9E2F3" },
  insideVertical: { style: "thin", color: "#E8EEF7" },
  bottom: { style: "thin", color: "#A6B8CE" },
};
sheet.getRangeByIndexes(0, 0, 1, usedCols).format = {
  fill: "#1F4E78",
  font: { name: "Microsoft YaHei", size: 10, bold: true, color: "#FFFFFF" },
  horizontalAlignment: "center",
  verticalAlignment: "center",
  wrapText: true,
};
sheet.getRangeByIndexes(0, 0, usedRows, 1).format.columnWidth = 20;
sheet.getRangeByIndexes(0, 1, usedRows, 1).format.columnWidth = 19;
sheet.getRangeByIndexes(0, usedCols - 1, usedRows, 1).format.columnWidth = 32;
for (let pollutantIndex = 0; pollutantIndex < pollutantOrder.length; pollutantIndex += 1) {
  const rawColumn = 2 + pollutantIndex * 3;
  const actionColumn = rawColumn + 1;
  const replaceColumn = rawColumn + 2;
  sheet.getRangeByIndexes(0, rawColumn, usedRows, 1).format.columnWidth = 12;
  sheet.getRangeByIndexes(0, actionColumn, usedRows, 1).format.columnWidth = 12;
  sheet.getRangeByIndexes(0, replaceColumn, usedRows, 1).format.columnWidth = 13;
  sheet.getRangeByIndexes(1, rawColumn, Math.max(1, rows.length), 1).format.fill = "#E7E6E6";
  const actionRange = sheet.getRangeByIndexes(1, actionColumn, Math.max(1, rows.length), 1);
  const replaceRange = sheet.getRangeByIndexes(1, replaceColumn, Math.max(1, rows.length), 1);
  actionRange.format.fill = "#FFF2CC";
  replaceRange.format.fill = "#FFF2CC";
  replaceRange.format.numberFormat = "0.000";
  actionRange.dataValidation = {
    rule: { type: "list", values: ["exclude", "replace", "normal"] },
  };
  actionRange.conditionalFormats.add("containsText", {
    text: "exclude", format: { fill: "#F4CCCC", font: { color: "#9C0006", bold: true } },
  });
  actionRange.conditionalFormats.add("containsText", {
    text: "replace", format: { fill: "#FCE5CD", font: { color: "#9C5700", bold: true } },
  });
  actionRange.conditionalFormats.add("containsText", {
    text: "normal", format: { fill: "#D9EAD3", font: { color: "#274E13", bold: true } },
  });
  if (pollutantIndex > 0) {
    sheet.getRangeByIndexes(0, rawColumn, usedRows, 1).format.borders = {
      left: { style: "medium", color: "#9FBAD0" },
    };
  }
}
sheet.getRangeByIndexes(1, usedCols - 1, Math.max(1, rows.length), 1).format.fill = "#FFF2CC";
sheet.freezePanes.freezeRows(1);
sheet.freezePanes.freezeColumns(2);
if (rows.length) {
  const table = sheet.tables.add(`A1:U${rows.length + 1}`, true, "StationHourlyManualQC");
  table.style = "TableStyleMedium2";
  table.showFilterButton = true;
  table.showBandedColumns = false;
}

const guide = workbook.worksheets.add("填写说明");
guide.showGridLines = false;
const guideRows = [
  ["项目", "说明"],
  ["每行含义", "一行对应一个站点和一个实际观测小时；六污染物在同一行维护。"],
  ["排列与追加", "按观测时间排列，同一小时四个站点连续；平台新增小时进入台账后，会自然追加到工作表末尾。"],
  ["可编辑区域", "仅编辑黄色的各污染物“操作/替换值”和末列“人工备注”。灰色raw列只读展示。"],
  ["空白操作", "无人工干预，使用平台raw；这是绝大多数记录的默认状态。"],
  ["exclude", "人工剔除该污染物该小时，热力图对应值留空。"],
  ["replace", "使用人工替换值；必须在同一污染物的“替换值”列填写有效数字。"],
  ["normal", "仅用于人工明确确认可疑值有效并保留审计说明；对普通raw与空白操作的数值效果相同。"],
  ["平台带标值", "现有业务规则保持不变：带标raw不会因normal进入热力图；如确认采用数值，请选replace并填写数值。"],
  ["人工备注", "一行共用一条备注；填写时应说明异常原因、核实依据或人工确认结论。"],
  ["计算权", "Excel不计算effective。保存并关闭后，由Python读取人工列，统一形成最终effective hourly。"],
];
guide.getRangeByIndexes(0, 0, guideRows.length, 2).values = guideRows;
guide.getRange("A1:B1").format = {
  fill: "#1F4E78", font: { name: "Microsoft YaHei", bold: true, color: "#FFFFFF" },
};
guide.getRange(`A2:A${guideRows.length}`).format = { fill: "#D9EAF7", font: { bold: true } };
guide.getRange(`A1:B${guideRows.length}`).format.borders = { preset: "all", style: "thin", color: "#D9E2F3" };
guide.getRange(`A1:B${guideRows.length}`).format.wrapText = true;
guide.getRange(`A1:A${guideRows.length}`).format.columnWidth = 18;
guide.getRange(`B1:B${guideRows.length}`).format.columnWidth = 84;
guide.freezePanes.freezeRows(1);

const keyCheck = await workbook.inspect({
  kind: "table",
  range: `四国控站小时人工质控!A1:U${Math.min(8, usedRows)}`,
  include: "values,formulas",
  tableMaxRows: 8,
  tableMaxCols: 21,
  maxChars: 8000,
});
console.log(keyCheck.ndjson);
const errors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 100 },
  summary: "station hourly wide manual ledger formula error scan",
});
if (errors.ndjson?.trim()) console.log(errors.ndjson);
if (previewPath) {
  const mainPreview = await workbook.render({
    sheetName: "四国控站小时人工质控",
    range: `A1:U${Math.min(14, usedRows)}`,
    scale: 1.1,
    format: "png",
  });
  await fs.mkdir(path.dirname(previewPath), { recursive: true });
  await fs.writeFile(previewPath, new Uint8Array(await mainPreview.arrayBuffer()));
  const parsedPreview = path.parse(previewPath);
  const guidePreviewPath = path.join(parsedPreview.dir, `${parsedPreview.name}_guide${parsedPreview.ext}`);
  const guidePreview = await workbook.render({
    sheetName: "填写说明",
    range: `A1:B${guideRows.length}`,
    scale: 1.2,
    format: "png",
  });
  await fs.writeFile(guidePreviewPath, new Uint8Array(await guidePreview.arrayBuffer()));
}
await fs.mkdir(path.dirname(outputPath), { recursive: true });
const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(outputPath);
console.log(JSON.stringify({ outputPath, rowCount: rows.length, year: targetYear, layout: "wide_time_first" }));
