import fs from "node:fs/promises";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const [mode, workbookPath, city, day, header, valueText, previewPath] = process.argv.slice(2);
if (!mode || !workbookPath || !city || !day || !header) {
  throw new Error("mode, workbookPath, city, day and header are required");
}

// [BEGINNER-GUIDE] 函数 isoDate()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 测试日期和列位置。标注仅用于验证副本 ──
function isoDate(value) {
  if (typeof value === "string") {
    const match = value.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (match) return `${match[1]}-${match[2]}-${match[3]}`;
  }
  if (value instanceof Date && !Number.isNaN(value.valueOf())) {
    return value.toISOString().slice(0, 10);
  }
  if (typeof value === "number" && Number.isFinite(value)) {
    return new Date(Date.UTC(1899, 11, 30) + Math.round(value) * 86400000)
      .toISOString()
      .slice(0, 10);
  }
  return null;
}

// [BEGINNER-GUIDE] 函数 columnName()
// 关键输入：index；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function columnName(index) {
  let excelColumnName = "";
  for (let current = index + 1; current > 0; current = Math.floor((current - 1) / 26)) {
    excelColumnName = String.fromCharCode(65 + ((current - 1) % 26)) + excelColumnName;
  }
  return excelColumnName;
}

const input = await FileBlob.load(workbookPath);
const workbook = await SpreadsheetFile.importXlsx(input);
const sheet = workbook.worksheets.getItem("所有地市日数据更新");
const used = sheet.getUsedRange(true);
const values = used.values;
const headers = values[0].map((item) => String(item ?? "").trim());
const cityColumn = headers.indexOf("城市");
const dateColumn = headers.indexOf("日期");
const targetColumn = headers.indexOf(header);
if (cityColumn < 0 || dateColumn < 0 || targetColumn < 0) {
  throw new Error(`target columns not found: ${header}`);
}
const dataIndex = values.slice(1).findIndex(
  (row) => String(row[cityColumn] ?? "").trim() === city && isoDate(row[dateColumn]) === day,
);
if (dataIndex < 0) throw new Error(`target row not found: ${city}/${day}`);
const rowNumber = dataIndex + 2;
const cellAddress = `${columnName(targetColumn)}${rowNumber}`;
const before = sheet.getRange(cellAddress).values[0][0];
const rangeStart = Math.max(1, rowNumber - 1);
const rangeEnd = Math.min(values.length, rowNumber + 1);
const inspected = await workbook.inspect({
  kind: "table",
  sheetId: "所有地市日数据更新",
  range: `A${rangeStart}:L${rangeEnd}`,
  include: "values,formulas",
  tableMaxRows: 4,
  tableMaxCols: 12,
  maxChars: 5000,
});
const formulaErrors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 50 },
  summary: "stage2 test workbook formula error scan",
  maxChars: 3000,
});

if (mode === "edit") {
  const next = Number(valueText);
  if (!Number.isFinite(next)) throw new Error(`invalid numeric value: ${valueText}`);
  sheet.getRange(cellAddress).values = [[next]];
  const output = await SpreadsheetFile.exportXlsx(workbook);
  await output.save(workbookPath);
}
if (previewPath) {
  const preview = await workbook.render({
    sheetName: "所有地市日数据更新",
    range: `A${rangeStart}:L${rangeEnd}`,
    scale: 1.5,
    format: "png",
  });
  await fs.writeFile(previewPath, new Uint8Array(await preview.arrayBuffer()));
}
const after = sheet.getRange(cellAddress).values[0][0];
console.log(JSON.stringify({ mode, city, day, header, cellAddress, before, after }));
console.log(JSON.stringify({ headers }));
console.log(inspected.ndjson);
console.log(formulaErrors.ndjson);
