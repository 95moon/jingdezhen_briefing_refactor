import fs from "node:fs/promises";
import path from "node:path";
import { FileBlob, SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const ROOT = "C:/Users/HASEE/Documents/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_login";
const AUDIT_PATH = "C:/Users/HASEE/Desktop/噪声审核前后对比分析表-lxj.xlsx";
const SUMMARY_PATH = "C:/Users/HASEE/Desktop/噪声数据累计达标率汇总(3).xlsx";
const YEAR = 2026;
const OUTPUT_DIR = path.join(ROOT, "噪声源人工确认", String(YEAR));
const OUTPUT_PATH = path.join(OUTPUT_DIR, `景德镇市噪声全年历史台账_${YEAR}.xlsx`);
const QA_DIR = path.join(ROOT, "chart_runtime", "noise_calendar_builder", "full_year_history_qa");

const stations = [
  { name: "昌江区高新区", header: "昌江区\n高新区\n（3类功能区）" },
  { name: "珠山区新厂街道", header: "珠山区\n新厂街道\n（2类功能区）" },
  { name: "景兴大道", header: "景兴大道\n（4a类功能区）" },
  { name: "珠山区新村街道", header: "珠山区\n新村街道\n（2类功能区）" },
  { name: "珠山区里村街道", header: "珠山区\n里村街道\n（2类功能区）" },
  { name: "昌江区新枫街道", header: "昌江区\n新枫街道\n（2类功能区）" },
  { name: "昌江区西郊街道", header: "昌江区\n西郊街道\n（1类功能区）" },
];

const COLORS = {
  navy: "#1F4E78",
  blue: "#4472C4",
  lightBlue: "#D9EAF7",
  paleBlue: "#EDF4FA",
  white: "#FFFFFF",
  text: "#1F2933",
  border: "#7F8C99",
  monthBorder: "#1F4E78",
  red: "#F4CCCC",
  redText: "#9C0006",
  green: "#E2F0D9",
  greenText: "#375623",
  gray: "#E7E6E6",
  grayText: "#666666",
  amber: "#FFF2CC",
  amberText: "#9C6500",
};

// [BEGINNER-GUIDE] 函数 normalize()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 日期、星期和列坐标转换 ──
function normalize(value) {
  return String(value ?? "").replace(/\s+/g, "").trim();
}

// [BEGINNER-GUIDE] 函数 isoFromExcelSerial()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function isoFromExcelSerial(value) {
  const date = new Date(Date.UTC(1899, 11, 30) + Number(value) * 86400000);
  return date.toISOString().slice(0, 10);
}

// [BEGINNER-GUIDE] 函数 isoFromSource()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function isoFromSource(value) {
  const match = String(value ?? "").match(/(\d{4})-(\d{2})-(\d{2})/);
  return match ? `${match[1]}-${match[2]}-${match[3]}` : "";
}

// [BEGINNER-GUIDE] 函数 isoDate()
// 关键输入：date；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function isoDate(date) {
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`;
}

// [BEGINNER-GUIDE] 函数 weekday()
// 关键输入：date；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function weekday(date) {
  return ["周日", "周一", "周二", "周三", "周四", "周五", "周六"][date.getDay()];
}

// [BEGINNER-GUIDE] 函数 columnName()
// 关键输入：index；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function columnName(index) {
  let value = index + 1;
  let name = "";
  while (value > 0) {
    value -= 1;
    name = String.fromCharCode(65 + (value % 26)) + name;
    value = Math.floor(value / 26);
  }
  return name;
}

// [BEGINNER-GUIDE] 函数 loadAuditData()
// 用途：从文件或运行环境读取已有数据。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 载入核查和汇总两类来源 ──
async function loadAuditData() {
  const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(AUDIT_PATH));
  const auditSheetCells = workbook.worksheets.getItemAt(0).getUsedRange().values;
  const headers = auditSheetCells[0].map(normalize);
  const index = Object.fromEntries(headers.map((header, idx) => [header, idx]));
  const records = new Map();
  for (const row of auditSheetCells.slice(1)) {
    const date = isoFromSource(row[index["数据时间"]]);
    const station = normalize(row[index["站点"]]);
    if (!date || !station) continue;
    records.set(`${date}|${station}`, {
      status: normalize(row[index["审核后夜间"]]),
      source: String(row[index["噪声源"]] ?? "").trim(),
    });
  }
  return records;
}

// [BEGINNER-GUIDE] 函数 loadSummaryData()
// 用途：从文件或运行环境读取已有数据。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
async function loadSummaryData() {
  const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(SUMMARY_PATH));
  const values = workbook.worksheets.getItemAt(0).getRange("A1:N400").values;
  const names = [1, 3, 5, 7, 9, 11, 13].map((column) => normalize(values[0][column]));
  const records = new Map();
  for (const row of values.slice(2)) {
    if (!Number.isFinite(Number(row[0]))) continue;
    const date = isoFromExcelSerial(row[0]);
    for (let stationIndex = 0; stationIndex < names.length; stationIndex += 1) {
      const station = names[stationIndex];
      const status = normalize(row[1 + stationIndex * 2]);
      if (station && status) records.set(`${date}|${station}`, status);
    }
  }
  return records;
}

const [auditRecords, summaryRecords] = await Promise.all([loadAuditData(), loadSummaryData()]);
const mergedRecords = new Map();
for (const [key, status] of summaryRecords) mergedRecords.set(key, { status, source: "", statusOrigin: "累计汇总表" });
for (const [key, record] of auditRecords) mergedRecords.set(key, { ...record, statusOrigin: "审核前后对比表" });

const workbook = Workbook.create();
const ledger = workbook.worksheets.add("全年历史台账");
const notes = workbook.worksheets.add("数据说明");
ledger.showGridLines = false;
notes.showGridLines = false;

ledger.mergeCells("A1:A2");
ledger.mergeCells("B1:B2");
ledger.getRange("A1:B2").format = {
  fill: COLORS.navy,
  font: { name: "方正小标宋简体", size: 12, bold: true, color: COLORS.white },
  horizontalAlignment: "center",
  verticalAlignment: "center",
  wrapText: true,
};
ledger.getRange("A1:B2").format.borders = { preset: "all", style: "thin", color: COLORS.white };
ledger.getRange("A1").values = [["日期"]];
ledger.getRange("B1").values = [["星期"]];

stations.forEach((station, stationIndex) => {
  const statusCol = 2 + stationIndex * 2;
  const sourceCol = statusCol + 1;
  const start = columnName(statusCol);
  const end = columnName(sourceCol);
  ledger.mergeCells(`${start}1:${end}1`);
  ledger.getRange(`${start}1:${end}1`).format = {
    fill: stationIndex % 2 === 0 ? COLORS.navy : COLORS.blue,
    font: { name: "方正小标宋简体", size: 11, bold: true, color: COLORS.white },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    wrapText: true,
  };
  ledger.getRange(`${start}1:${end}1`).format.borders = { preset: "all", style: "thin", color: COLORS.white };
  ledger.getRange(`${start}1`).values = [[station.header]];
  ledger.getRange(`${start}2:${end}2`).values = [["是否达标", "噪声源"]];
});

ledger.getRange("C2:P2").format = {
  fill: COLORS.lightBlue,
  font: { name: "方正小标宋简体", size: 10, bold: true, color: COLORS.navy },
  horizontalAlignment: "center",
  verticalAlignment: "center",
  wrapText: true,
};
ledger.getRange("C2:P2").format.borders = { preset: "all", style: "thin", color: COLORS.border };

const startDate = new Date(YEAR, 0, 1);
const endDate = new Date(YEAR, 11, 31);
const rows = [];
const rowOrigins = [];
for (let date = new Date(startDate); date <= endDate; date.setDate(date.getDate() + 1)) {
  const keyDate = isoDate(date);
  const row = [`${YEAR}年${date.getMonth() + 1}月${date.getDate()}日`, weekday(date)];
  const origins = [];
  for (const station of stations) {
    const record = mergedRecords.get(`${keyDate}|${station.name}`);
    const status = record?.status ?? "";
    let source = "";
    if (record?.source) {
      source = record.source;
    } else if (status === "达标" || status === "—" || status === "无效") {
      source = "——";
    } else if (status === "不达标") {
      source = record?.source || "待人工确认";
    }
    row.push(status, source);
    origins.push(record?.statusOrigin ?? "");
  }
  rows.push(row);
  rowOrigins.push(origins);
}

const firstDataRow = 3;
const lastDataRow = firstDataRow + rows.length - 1;
ledger.getRange(`A${firstDataRow}:P${lastDataRow}`).values = rows;
ledger.getRange(`A${firstDataRow}:P${lastDataRow}`).format = {
  font: { name: "宋体", size: 9, color: COLORS.text },
  verticalAlignment: "center",
};
ledger.getRange(`A${firstDataRow}:P${lastDataRow}`).format.borders = { preset: "all", style: "thin", color: COLORS.border };
ledger.getRange(`A${firstDataRow}:B${lastDataRow}`).format.horizontalAlignment = "center";
ledger.getRange(`A${firstDataRow}:A${lastDataRow}`).format.fill = COLORS.paleBlue;
ledger.getRange(`B${firstDataRow}:B${lastDataRow}`).format.fill = COLORS.paleBlue;

for (let stationIndex = 0; stationIndex < stations.length; stationIndex += 1) {
  const statusCol = columnName(2 + stationIndex * 2);
  const sourceCol = columnName(3 + stationIndex * 2);
  const statusRange = ledger.getRange(`${statusCol}${firstDataRow}:${statusCol}${lastDataRow}`);
  const sourceRange = ledger.getRange(`${sourceCol}${firstDataRow}:${sourceCol}${lastDataRow}`);
  statusRange.format.horizontalAlignment = "center";
  statusRange.format.wrapText = true;
  sourceRange.format.horizontalAlignment = "left";
  sourceRange.format.wrapText = true;
  statusRange.dataValidation = { rule: { type: "list", values: ["达标", "不达标", "—", "无效"] } };
  statusRange.conditionalFormats.addCustom(`=${statusCol}${firstDataRow}="不达标"`, {
    fill: COLORS.red,
    font: { color: COLORS.redText, bold: true },
  });
  statusRange.conditionalFormats.addCustom(`=${statusCol}${firstDataRow}="达标"`, {
    fill: COLORS.green,
    font: { color: COLORS.greenText },
  });
  statusRange.conditionalFormats.addCustom(`=OR(${statusCol}${firstDataRow}="无效",${statusCol}${firstDataRow}="—")`, {
    fill: COLORS.gray,
    font: { color: COLORS.grayText, bold: true },
  });
  sourceRange.conditionalFormats.add("containsText", {
    text: "待人工确认",
    format: { fill: COLORS.amber, font: { color: COLORS.amberText, bold: true } },
  });
}

for (let rowIndex = 0; rowIndex < rows.length; rowIndex += 1) {
  const date = new Date(YEAR, 0, 1 + rowIndex);
  if (date.getDate() === 1) {
    const excelRow = firstDataRow + rowIndex;
    ledger.getRange(`A${excelRow}:B${excelRow}`).format = {
      fill: COLORS.lightBlue,
      font: { name: "宋体", size: 9, color: COLORS.navy, bold: true },
      horizontalAlignment: "center",
      verticalAlignment: "center",
    };
    ledger.getRange(`A${excelRow}:P${excelRow}`).format.borders = { preset: "all", style: "medium", color: COLORS.monthBorder };
  }
}

ledger.getRange("A:A").format.columnWidth = 15;
ledger.getRange("B:B").format.columnWidth = 7;
for (let stationIndex = 0; stationIndex < stations.length; stationIndex += 1) {
  const statusCol = columnName(2 + stationIndex * 2);
  const sourceCol = columnName(3 + stationIndex * 2);
  ledger.getRange(`${statusCol}1:${statusCol}${lastDataRow}`).format.columnWidth = 10;
  ledger.getRange(`${sourceCol}1:${sourceCol}${lastDataRow}`).format.columnWidth = 20;
}
ledger.getRange("1:1").format.rowHeight = 58;
ledger.getRange("2:2").format.rowHeight = 26;
ledger.getRange(`${firstDataRow}:${lastDataRow}`).format.rowHeight = 30;
ledger.freezePanes.freezeRows(2);
ledger.freezePanes.freezeColumns(2);

notes.mergeCells("A1:D1");
notes.getRange("A1:D1").values = [[`${YEAR}年景德镇市噪声全年历史台账—数据说明`]];
notes.getRange("A1:D1").format = {
  fill: COLORS.navy,
  font: { name: "方正小标宋简体", size: 16, bold: true, color: COLORS.white },
  horizontalAlignment: "center",
  verticalAlignment: "center",
};
notes.getRange("A1:D1").format.borders = { preset: "all", style: "thin", color: COLORS.navy };
notes.getRange("A3:D3").values = [["项目", "内容", "日期范围", "处理规则"]];
notes.getRange("A3:D3").format = {
  fill: COLORS.blue,
  font: { name: "方正小标宋简体", size: 11, bold: true, color: COLORS.white },
  horizontalAlignment: "center",
  verticalAlignment: "center",
};
notes.getRange("A3:D3").format.borders = { preset: "all", style: "thin", color: COLORS.border };
notes.getRange("A4:D9").values = [
  ["台账结构", "参照《噪声数据累计达标率汇总(3)》的横向站点结构，改为每站“是否达标+噪声源”两列。", `${YEAR}-01-01至${YEAR}-12-31`, "不设置累计达标率、每日达标率或其他累计公式。"],
  ["状态来源1", "噪声审核前后对比分析表-lxj.xlsx（审核后夜间）", "2026-01-01至2026-08-07", "重叠日期优先采用审核后状态。"],
  ["状态来源2", "噪声数据累计达标率汇总(3).xlsx（各站是否达标列）", "2026-01-01至2026-08-08", "用于补充审核对比表缺失记录及8月8日状态。"],
  ["噪声源来源", "噪声审核前后对比分析表-lxj.xlsx（噪声源列）", "2026-01-01至2026-08-07", "原样保留；不达标但无声源记录时标记“待人工确认”。"],
  ["空白含义", "8月9日以后未在两份源表中出现的记录保留空白。", "2026-08-09至2026-12-31", "空白仅表示尚未补入数据，不代表达标。"],
  ["后续维护", "可直接在“全年历史台账”中修改状态和噪声源。", "全年", "人工修改内容用于后续月日历统计时应优先保留。"],
];
notes.getRange("A4:D9").format = {
  font: { name: "宋体", size: 10, color: COLORS.text },
  verticalAlignment: "center",
  wrapText: true,
};
notes.getRange("A4:D9").format.borders = { preset: "all", style: "thin", color: COLORS.border };
notes.getRange("A4:A9").format = { fill: COLORS.lightBlue, font: { name: "宋体", size: 10, bold: true, color: COLORS.navy }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true };
notes.getRange("A4:A9").format.borders = { preset: "all", style: "thin", color: COLORS.border };
notes.getRange("A:A").format.columnWidth = 15;
notes.getRange("B:B").format.columnWidth = 48;
notes.getRange("C:C").format.columnWidth = 23;
notes.getRange("D:D").format.columnWidth = 45;
notes.getRange("1:1").format.rowHeight = 32;
notes.getRange("3:3").format.rowHeight = 25;
notes.getRange("4:9").format.rowHeight = 42;
notes.freezePanes.freezeRows(3);

await fs.mkdir(OUTPUT_DIR, { recursive: true });
await fs.mkdir(QA_DIR, { recursive: true });

const checks = {
  start: (await workbook.inspect({ kind: "table", range: "全年历史台账!A1:P12", include: "values,formulas", tableMaxRows: 15, tableMaxCols: 18 })).ndjson,
  august: (await workbook.inspect({ kind: "table", range: "全年历史台账!A215:P225", include: "values,formulas", tableMaxRows: 15, tableMaxCols: 18 })).ndjson,
  errors: (await workbook.inspect({ kind: "match", searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A", options: { useRegex: true, maxResults: 100 }, summary: "全年台账公式错误扫描" })).ndjson,
};
console.log(JSON.stringify(checks, null, 2));

const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(OUTPUT_PATH);

const savedWorkbook = await SpreadsheetFile.importXlsx(await FileBlob.load(OUTPUT_PATH));
const savedLedger = savedWorkbook.worksheets.getItem("全年历史台账");
const savedValues = savedLedger.getRange(`A${firstDataRow}:P${lastDataRow}`).values;
const savedFormulas = savedLedger.getRange(`A1:P${lastDataRow}`).formulas;
const validationErrors = [];
const stationIndexByName = new Map(stations.map((station, index) => [station.name, index]));
for (const [key, expected] of mergedRecords) {
  const separator = key.indexOf("|");
  const date = key.slice(0, separator);
  const station = key.slice(separator + 1);
  const stationIndex = stationIndexByName.get(station);
  if (stationIndex === undefined || !date.startsWith(`${YEAR}-`)) continue;
  const [year, month, day] = date.split("-").map(Number);
  const rowIndex = Math.round((new Date(year, month - 1, day) - startDate) / 86400000);
  const actualStatus = normalize(savedValues[rowIndex]?.[2 + stationIndex * 2]);
  const actualSource = String(savedValues[rowIndex]?.[3 + stationIndex * 2] ?? "").trim();
  if (actualStatus !== expected.status) validationErrors.push(`${key} 状态：${actualStatus} != ${expected.status}`);
  const auditSource = auditRecords.get(key)?.source || "";
  if (auditSource && actualSource !== auditSource) validationErrors.push(`${key} 噪声源：${actualSource} != ${auditSource}`);
}
const formulaCount = savedFormulas.flat().filter((value) => String(value ?? "").trim()).length;
if (formulaCount) validationErrors.push(`全年历史台账存在${formulaCount}个公式，不符合“不计算累计”的要求。`);
if (validationErrors.length) {
  throw new Error(`全年历史台账验证失败：\n${validationErrors.slice(0, 30).join("\n")}`);
}
const qaSpecs = [
  ["01_一月", "全年历史台账", "A1:P34", 0.55],
  ["02_二月", "全年历史台账", "A32:P62", 0.55],
  ["03_七月至八月", "全年历史台账", "A181:P225", 0.52],
  ["04_九月至十二月空白区", "全年历史台账", "A245:P367", 0.42],
  ["05_数据说明", "数据说明", "A1:D9", 0.8],
];
for (const [fileName, sheetName, range, scale] of qaSpecs) {
  const preview = await savedWorkbook.render({ sheetName, range, scale, format: "png" });
  await fs.writeFile(path.join(QA_DIR, `${fileName}.png`), new Uint8Array(await preview.arrayBuffer()));
}

const statusCounts = {};
let awaitingSource = 0;
for (const row of rows) {
  for (let index = 2; index < row.length; index += 2) {
    const status = row[index];
    if (status) statusCounts[status] = (statusCounts[status] ?? 0) + 1;
    if (row[index + 1] === "待人工确认") awaitingSource += 1;
  }
}
console.log(JSON.stringify({ output: OUTPUT_PATH, qaDir: QA_DIR, sourceRecords: auditRecords.size, summaryRecords: summaryRecords.size, statusCounts, awaitingSource, formulaCount, validationErrors: validationErrors.length }, null, 2));
console.log(`OUTPUT=${OUTPUT_PATH}`);
