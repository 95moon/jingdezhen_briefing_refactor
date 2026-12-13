import fs from "node:fs/promises";
import path from "node:path";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const ledgerPath = process.env.STATION_DAILY_LEDGER_JSON;
const outputPath = process.env.STATION_DAILY_LEDGER_XLSX;
const targetYear = Number(process.env.STATION_DAILY_LEDGER_YEAR);
if (!ledgerPath || !outputPath || !targetYear) {
  throw new Error("STATION_DAILY_LEDGER_JSON, STATION_DAILY_LEDGER_XLSX and STATION_DAILY_LEDGER_YEAR are required");
}

const ledger = JSON.parse(await fs.readFile(ledgerPath, "utf8"));
const stationOrder = ["部陶研所", "老干部活动中心", "青少年活动中心", "兽医站"];
const stationDailyRows = [];
for (const station of stationOrder) {
  for (const observationDate of Object.keys(ledger.records?.[station] ?? {}).sort()) {
    if (Number(observationDate.slice(0, 4)) !== targetYear) continue;
    const record = ledger.records[station][observationDate];
    stationDailyRows.push([
      station,
      observationDate,
      record.pm25_raw,
      record.source_kind,
      record.source_query_start,
      record.source_query_end,
      record.source_download_time,
      record.last_updated_at,
      record.source_file,
    ]);
  }
}

const workbook = Workbook.create();
const sheet = workbook.worksheets.add("四国控站官方日均");
sheet.showGridLines = false;
const headers = ["站点", "观测日期", "PM2.5官方日均", "来源状态", "查询起始日", "查询截止日", "下载时间", "最近更新时间", "官方源文件"];
sheet.getRange("A1:I1").values = [headers];
if (stationDailyRows.length) sheet.getRangeByIndexes(1, 0, stationDailyRows.length, headers.length).values = stationDailyRows;
const usedRows = Math.max(2, stationDailyRows.length + 1);
sheet.getRange(`A1:I${usedRows}`).format.font = { name: "Microsoft YaHei", size: 10, color: "#222222" };
sheet.getRange("A1:I1").format = {
  fill: "#1F4E78",
  font: { name: "Microsoft YaHei", size: 10, bold: true, color: "#FFFFFF" },
  horizontalAlignment: "center",
  verticalAlignment: "center",
  wrapText: true,
};
sheet.getRange(`A1:I${usedRows}`).format.borders = { preset: "all", style: "thin", color: "#D9E2F3" };
sheet.getRange(`A2:A${usedRows}`).format.columnWidth = 20;
sheet.getRange(`B2:B${usedRows}`).format.columnWidth = 14;
sheet.getRange(`C2:C${usedRows}`).format.columnWidth = 17;
sheet.getRange(`D2:F${usedRows}`).format.columnWidth = 14;
sheet.getRange(`G2:H${usedRows}`).format.columnWidth = 25;
sheet.getRange(`I2:I${usedRows}`).format.columnWidth = 70;
sheet.getRange(`B2:B${usedRows}`).format.numberFormat = "yyyy-mm-dd";
sheet.getRange(`C2:C${usedRows}`).format.numberFormat = "0.0";
sheet.freezePanes.freezeRows(1);
sheet.freezePanes.freezeColumns(2);
if (stationDailyRows.length) {
  const table = sheet.tables.add(`A1:I${stationDailyRows.length + 1}`, true, "StationOfficialDailyLedger");
  table.style = "TableStyleMedium2";
  table.showFilterButton = true;
}

const guide = workbook.worksheets.add("数据说明");
guide.showGridLines = false;
const guideRows = [
  ["项目", "说明"],
  ["数据性质", "平台“站点监测数据查询→日均值→原始”导出的四国控站PM2.5官方日均。"],
  ["机器数据源", "JSON长期台账是程序稳定读写来源；本Excel仅用于查看、核查和留痕。"],
  ["人工修改", "本阶段Excel不是人工修改入口；直接修改本工作簿不会改变周图。"],
  ["主键", "站点 + 观测日期。"],
  ["小时数据", "周图5、6不使用四站小时台账复算日均。"],
];
guide.getRangeByIndexes(0, 0, guideRows.length, 2).values = guideRows;
guide.getRange("A1:B1").format = { fill: "#1F4E78", font: { bold: true, color: "#FFFFFF" } };
guide.getRange(`A1:B${guideRows.length}`).format.borders = { preset: "all", style: "thin", color: "#D9E2F3" };
guide.getRange(`A1:B${guideRows.length}`).format.wrapText = true;
guide.getRange(`A1:A${guideRows.length}`).format.columnWidth = 18;
guide.getRange(`B1:B${guideRows.length}`).format.columnWidth = 86;
guide.freezePanes.freezeRows(1);

const errors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 100 },
  summary: "station official daily ledger formula error scan",
});
if (errors.ndjson?.trim()) console.log(errors.ndjson);
await fs.mkdir(path.dirname(outputPath), { recursive: true });
const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(outputPath);
console.log(JSON.stringify({ outputPath, rowCount: stationDailyRows.length, year: targetYear }));
