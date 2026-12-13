import fs from "node:fs/promises";
import path from "node:path";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const [annualPath, weeklyPath, previewDir] = process.argv.slice(2);
if (!annualPath || !weeklyPath || !previewDir) throw new Error("需要全年台账、周表和预览目录路径。");

const expected = [
  "昌江区高新区",
  "珠山区新厂街道",
  "景兴大道",
  "珠山区新村街道",
  "珠山区里村街道",
  "昌江区新枫街道",
  "昌江区西郊街道",
];

// [BEGINNER-GUIDE] 函数 text()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 归一表头和日期后断言列序 ──
const text = (value) => String(value ?? "").replace(/\s+/gu, "").trim();
const isoDate = (value) => {
  if (value instanceof Date && !Number.isNaN(value.valueOf())) {
    return `${value.getFullYear()}-${String(value.getMonth() + 1).padStart(2, "0")}-${String(value.getDate()).padStart(2, "0")}`;
  }
  if (typeof value === "number" && Number.isFinite(value)) {
    return new Date(Date.UTC(1899, 11, 30) + Math.floor(value) * 86400000).toISOString().slice(0, 10);
  }
  const match = /^(\d{4})年(\d{1,2})月(\d{1,2})日$/u.exec(String(value ?? "").trim());
  if (match) return `${match[1]}-${String(Number(match[2])).padStart(2, "0")}-${String(Number(match[3])).padStart(2, "0")}`;
  return String(value ?? "").slice(0, 10);
};

// [BEGINNER-GUIDE] 函数 headerColumns()
// 关键输入：values、rowIndex；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function headerColumns(values, rowIndex) {
  const columnsBySite = new Map();
  for (let column = 2; column < values[rowIndex].length; column += 1) {
    const site = expected.find((name) => text(values[rowIndex][column]).includes(name));
    if (site) columnsBySite.set(site, { statusColumn: column, sourceColumn: column + 1 });
  }
  return columnsBySite;
}

// [BEGINNER-GUIDE] 函数 assertOrder()
// 关键输入：columns、label；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function assertOrder(columns, label) {
  const actual = [...columns.keys()];
  if (actual.length !== expected.length || actual.some((site, index) => site !== expected[index])) {
    throw new Error(`${label}顺序不正确：${actual.join("、")}`);
  }
}

await fs.mkdir(previewDir, { recursive: true });
const annual = await SpreadsheetFile.importXlsx(await FileBlob.load(annualPath));
const annualSheet = annual.worksheets.getItem("全年历史台账");
const annualValues = annualSheet.getUsedRange().values;
const annualColumns = headerColumns(annualValues, 0);
assertOrder(annualColumns, "全年台账");
const annualRow = annualValues.findIndex((row, index) => index >= 2 && isoDate(row?.[0]) === "2026-08-12");
if (annualValues[annualRow][annualColumns.get("景兴大道").sourceColumn] !== "全年直填测试声源") {
  throw new Error("全年台账重排后，景兴大道人工声源没有按站点名称保留。");
}
const transferredRow = annualValues.findIndex((row, index) => index >= 2 && isoDate(row?.[0]) === "2026-08-15");
if (annualValues[transferredRow][annualColumns.get("珠山区新村街道").sourceColumn] !== "周表转入测试声源") {
  throw new Error("周表重排后，珠山区新村街道人工声源没有正确转入全年台账。");
}

const weekly = await SpreadsheetFile.importXlsx(await FileBlob.load(weeklyPath));
const weeklySheet = weekly.worksheets.getItem("每日确认周表");
const weeklyValues = weeklySheet.getUsedRange().values;
const weeklyColumns = headerColumns(weeklyValues, 1);
assertOrder(weeklyColumns, "周表");
if (weeklyValues.find((row, index) => index >= 3 && isoDate(row?.[0]) === "2026-08-15")?.[weeklyColumns.get("珠山区新村街道").sourceColumn] !== "周表转入测试声源") {
  throw new Error("周表重排后，珠山区新村街道人工声源位置错误。");
}

const formulaPattern = "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A";
for (const [label, workbook] of [["全年台账", annual], ["周表", weekly]]) {
  const errors = await workbook.inspect({ kind: "match", searchTerm: formulaPattern, options: { useRegex: true, maxResults: 100 }, summary: `${label}公式错误扫描` });
  if (!String(errors.ndjson || "").includes("matched 0")) throw new Error(`${label}公式错误扫描未通过：${errors.ndjson}`);
}

const annualPreview = await annual.render({ sheetName: "全年历史台账", range: "A1:P8", scale: 0.7, format: "png" });
await fs.writeFile(path.join(previewDir, "全年台账_统一顺序.png"), new Uint8Array(await annualPreview.arrayBuffer()));
const weeklyPreview = await weekly.render({ sheetName: "每日确认周表", range: "A1:P10", scale: 0.7, format: "png" });
await fs.writeFile(path.join(previewDir, "周表_统一顺序.png"), new Uint8Array(await weeklyPreview.arrayBuffer()));

console.log(`ORDER=${expected.join("、")}`);
console.log("ANNUAL_DIRECT_SOURCE=全年直填测试声源");
console.log("WEEKLY_TRANSFER_SOURCE=周表转入测试声源");
console.log(`PREVIEW=${previewDir}`);
