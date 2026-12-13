import fs from "node:fs/promises";
import path from "node:path";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const files = process.argv.includes("--summary-only")
  ? ["C:/Users/HASEE/Desktop/噪声数据累计达标率汇总(3).xlsx"]
  : [
      "C:/Users/HASEE/Desktop/噪声审核前后对比分析表-lxj.xlsx",
      "C:/Users/HASEE/Desktop/噪声数据累计达标率汇总(3).xlsx",
    ];
const previewRoot = path.resolve("chart_runtime/noise_calendar_builder/history_source_previews");

// [BEGINNER-GUIDE] 函数 compactRows()
// 关键输入：values、limit = 10；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 压缩样本行便于检查。说明输出范围 ──
function compactRows(values, limit = 10) {
  if (values.length <= limit * 2) return values;
  return [...values.slice(0, limit), ["…"], ...values.slice(-limit)];
}

await fs.mkdir(previewRoot, { recursive: true });

for (const file of files) {
  const label = path.basename(file, path.extname(file));
  const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(file));
  const workbookDir = path.join(previewRoot, label);
  await fs.mkdir(workbookDir, { recursive: true });
  console.log(`\n===== ${file} =====`);
  console.log(`SHEETS=${workbook.worksheets.items.map((sheet) => sheet.name).join(" | ")}`);

  for (const sheet of workbook.worksheets.items) {
    const isWideFormattedSummary = label.includes("累计达标率汇总");
    const used = isWideFormattedSummary ? sheet.getRange("A1:T400") : sheet.getUsedRange();
    const usedRangeCells = used?.values ?? [];
    const formulas = used?.formulas ?? [];
    const rowCount = usedRangeCells.length;
    const colCount = usedRangeCells.reduce((max, row) => Math.max(max, row.length), 0);
    console.log(`\n--- SHEET ${sheet.name} (${rowCount} rows x ${colCount} cols) ---`);
    console.log(JSON.stringify(compactRows(usedRangeCells), null, 2));
    const nonEmptyFormulaRows = formulas
      .map((row, index) => ({ row: index + 1, formulas: row }))
      .filter(({ formulas: row }) => row.some((cell) => String(cell ?? "").trim()))
      .slice(0, 20);
    if (nonEmptyFormulaRows.length) {
      console.log("FORMULAS=" + JSON.stringify(nonEmptyFormulaRows, null, 2));
    }
    const preview = await workbook.render(isWideFormattedSummary
      ? { sheetName: sheet.name, range: "A1:P35", scale: 0.35, format: "png" }
      : { sheetName: sheet.name, autoCrop: "all", scale: 0.45, format: "png" });
    const safeName = sheet.name.replace(/[\\/:*?"<>|]/g, "_");
    await fs.writeFile(
      path.join(workbookDir, `${safeName}.png`),
      new Uint8Array(await preview.arrayBuffer()),
    );
  }
}

console.log(`\nPREVIEWS=${previewRoot}`);
