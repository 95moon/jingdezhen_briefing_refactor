import fs from "node:fs/promises";
import path from "node:path";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const root = path.resolve(import.meta.dirname, "..", "..");
const files = [
  {
    label: "噪声图1工作簿",
    file: path.join(root, "噪声每日图表归档", "2026-08-16", "20260816_152327", "噪声每日图表_2026-08-16.xlsx"),
    sheet: "噪声情况表（手动）",
    range: "B4:Q13",
  },
  {
    label: "周表",
    file: path.join(root, "噪声源人工确认", "2026", "景德镇市噪声源人工确认周表.xlsx"),
    sheet: "每日确认周表",
    range: "A1:P10",
  },
  {
    label: "全年台账",
    file: path.join(root, "噪声源人工确认", "2026", "景德镇市噪声全年历史台账_2026.xlsx"),
    sheet: "全年历史台账",
    range: "A1:P8",
  },
];

const outputDir = path.join(import.meta.dirname, "order_previews");
await fs.mkdir(outputDir, { recursive: true });

for (const item of files) {
  const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(item.file));
  const inspection = await workbook.inspect({
    kind: "table",
    range: `${item.sheet}!${item.range}`,
    include: "values,formulas",
    tableMaxRows: 12,
    tableMaxCols: 18,
    maxChars: 14000,
  });
  console.log(`\n===== ${item.label} =====\n${inspection.ndjson}`);
  const preview = await workbook.render({ sheetName: item.sheet, range: item.range, scale: 0.7, format: "png" });
  await fs.writeFile(path.join(outputDir, `${item.label}.png`), new Uint8Array(await preview.arrayBuffer()));
}

console.log(`PREVIEWS=${outputDir}`);
