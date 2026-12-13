import fs from "node:fs/promises";
import path from "node:path";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const [workbookPath, previewDir] = process.argv.slice(2);
if (!workbookPath || !previewDir) throw new Error("需要噪声日报工作簿和预览目录。");

const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(workbookPath));
const sheet = workbook.worksheets.getItem("噪声情况表（手动）");
const weeklyStatusCells = sheet.getRange("B4:Q13").values;
const headers = weeklyStatusCells[0].map((value) => String(value ?? "").replace(/\s+/gu, ""));
const siteColumn = headers.findIndex((value) => value.includes("珠山区新村街道"));
if (siteColumn < 0) throw new Error("图1工作表未找到珠山区新村街道列。");

const rowIndex = weeklyStatusCells.findIndex((row) => {
  const value = row[0];
  if (value instanceof Date) return value.getFullYear() === 2026 && value.getMonth() === 7 && value.getDate() === 15;
  if (typeof value === "number") return Math.floor(value) === 46249;
  return String(value ?? "").includes("August 15") || String(value ?? "").startsWith("2026-08-15");
});
if (rowIndex < 0) throw new Error("图1工作表未找到2026-08-15行。");
const status = String(weeklyStatusCells[rowIndex][siteColumn] ?? "").trim();
const source = String(weeklyStatusCells[rowIndex][siteColumn + 1] ?? "").trim();
if (status !== "不达标" || source !== "周表转入测试声源") {
  throw new Error(`图1声源写入不正确：状态=${status}，声源=${source}`);
}

const errors = await workbook.inspect({
  kind: "match",
  sheetId: sheet.id,
  range: "B4:Q13",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 100 },
  summary: "噪声日报公式错误扫描",
});
if (!String(errors.ndjson || "").includes("matched 0")) throw new Error(errors.ndjson);

await fs.mkdir(previewDir, { recursive: true });
const preview = await workbook.render({ sheetName: "噪声情况表（手动）", range: "B4:Q13", scale: 0.8, format: "png" });
await fs.writeFile(path.join(previewDir, "图1工作表_台账声源回填.png"), new Uint8Array(await preview.arrayBuffer()));
console.log(`STATUS=${status}`);
console.log(`SOURCE=${source}`);
console.log(`PREVIEW=${previewDir}`);
