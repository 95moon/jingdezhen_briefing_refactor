import fs from "node:fs/promises";
import path from "node:path";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const root = "C:/Users/HASEE/Documents/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_login";
const files = [
  ["全年台账", path.join(root, "噪声源人工确认", "2026", "景德镇市噪声全年历史台账_2026.xlsx"), "全年历史台账", "A1:P35"],
  ["周临时台账", path.join(root, "噪声源人工确认", "2026", "景德镇市噪声源人工确认周表.xlsx"), "每日确认周表", "A1:P10"],
];
const outputDir = path.join(root, "chart_runtime", "noise_calendar_builder", "persistent_ledger_previews");
await fs.mkdir(outputDir, { recursive: true });

for (const [label, file, sheetName, range] of files) {
  const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(file));
  const inspection = await workbook.inspect({ kind: "table", range: `${sheetName}!${range}`, include: "values,formulas", tableMaxRows: 40, tableMaxCols: 18, maxChars: 12000 });
  const styles = await workbook.inspect({ kind: "computedStyle", sheetId: workbook.worksheets.getItem(sheetName).id, range: range.split(":")[0] + ":P5", maxChars: 5000 });
  console.log(`\n===== ${label} =====\n${inspection.ndjson}\n${styles.ndjson}`);
  const preview = await workbook.render({ sheetName, range, scale: 0.6, format: "png" });
  await fs.writeFile(path.join(outputDir, `${label}.png`), new Uint8Array(await preview.arrayBuffer()));
  if (label === "全年台账") {
    const latest = await workbook.inspect({ kind: "table", range: "全年历史台账!A215:P232", include: "values,formulas", tableMaxRows: 20, tableMaxCols: 18, maxChars: 12000 });
    const invalidText = await workbook.inspect({ kind: "match", searchTerm: "无效", options: { useRegex: false, maxResults: 100 }, summary: "全年台账无效字样扫描" });
    console.log(`\n===== 全年台账最新日期 =====\n${latest.ndjson}\n${invalidText.ndjson}`);
    const latestPreview = await workbook.render({ sheetName, range: "A215:P232", scale: 0.6, format: "png" });
    await fs.writeFile(path.join(outputDir, "全年台账_最新日期.png"), new Uint8Array(await latestPreview.arrayBuffer()));
    const guidePreview = await workbook.render({ sheetName: "数据说明", range: "A1:D9", scale: 0.8, format: "png" });
    await fs.writeFile(path.join(outputDir, "全年台账_数据说明.png"), new Uint8Array(await guidePreview.arrayBuffer()));
  }
}

console.log(`PREVIEWS=${outputDir}`);
