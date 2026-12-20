import fs from "node:fs/promises";
import path from "node:path";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const ledgerPath = process.env.CITY_LEDGER_JSON;
const correctionsPath = process.env.CITY_CORRECTIONS_JSON;
const outputPath = process.env.CITY_LEDGER_XLSX;
const targetYear = Number(process.env.CITY_LEDGER_YEAR);
const previewDir = process.env.CITY_LEDGER_PREVIEW_DIR;
const countyLedgerPath = process.env.COUNTY_LEDGER_JSON;
const manualOverridesPath = process.env.CITY_MANUAL_OVERRIDES_JSON;
if (!ledgerPath || !correctionsPath || !outputPath || !targetYear) {
  throw new Error("CITY_LEDGER_JSON, CITY_CORRECTIONS_JSON, CITY_LEDGER_XLSX and CITY_LEDGER_YEAR are required");
}

const ledger = JSON.parse(await fs.readFile(ledgerPath, "utf8"));
const corrections = JSON.parse(await fs.readFile(correctionsPath, "utf8"));
const countyLedger = countyLedgerPath
  ? JSON.parse(await fs.readFile(countyLedgerPath, "utf8"))
  : { records: {} };
let manualOverrides = { overrides: [] };
if (manualOverridesPath) {
  try {
    manualOverrides = JSON.parse(await fs.readFile(manualOverridesPath, "utf8"));
  } catch (error) {
    if (error?.code !== "ENOENT") throw error;
  }
}
const correctionMap = new Map();
for (const item of corrections.corrections ?? []) {
  if (Number(String(item.date).slice(0, 4)) !== targetYear) continue;
  correctionMap.set(`${item.city}|${item.date}|${item.pollutant}`, item);
}
const manualOverrideMap = new Map(
  (manualOverrides.overrides ?? []).map((item) => [
    `${item.city}|${item.date}|${item.pollutant}`,
    item,
  ]),
);

const cityOrder = [
  "南昌市", "景德镇市", "萍乡市", "九江市", "新余市", "鹰潭市",
  "赣州市", "吉安市", "宜春市", "抚州市", "上饶市",
];
const mainRows = [];
for (const city of cityOrder) {
  const days = ledger.records?.[city] ?? {};
  for (const day of Object.keys(days).sort()) {
    if (Number(day.slice(0, 4)) !== targetYear) continue;
    const monthRecord = ledger.monthly_review_records?.[day.slice(0, 7)];
    const preferredSourceKind = monthRecord?.status === "completed" ? "reviewed" : "raw";
    const versions = days[day];
    const sourceKind = versions[preferredSourceKind] ? preferredSourceKind : versions.raw ? "raw" : "reviewed";
    const selectedDailySource = versions[sourceKind];
    if (!selectedDailySource) continue;
    const rawPollutantValues = days[day].raw?.values ?? {};
    const reviewed = days[day].reviewed?.values ?? {};
    const values = { ...selectedDailySource.values };
    const notes = [];
    for (const pollutant of ["pm25", "o3", "aqi"]) {
      const correction = correctionMap.get(`${city}|${day}|${pollutant}`);
      if (correction) {
        values[pollutant] = Number(correction.corrected_value);
        notes.push(`${pollutant.toUpperCase()}固定确认：${correction.original_value}→${correction.corrected_value}`);
      }
      const override = manualOverrideMap.get(`${city}|${day}|${pollutant}`);
      if (override) {
        values[pollutant] = Number(override.confirmed_value);
        notes.push(`${pollutant.toUpperCase()}台账人工值：${override.source_value}→${override.confirmed_value}${override.note ? `（${override.note}）` : ""}`);
      }
    }
    mainRows.push([
      city,
      day,
      sourceKind === "reviewed" ? "审核" : "原始",
      values.pm25 ?? null,
      values.o3 ?? null,
      values.aqi ?? null,
      rawPollutantValues.pm25 ?? null,
      reviewed.pm25 ?? null,
      notes.join("；"),
      selectedDailySource.source_file ?? "",
    ]);
  }
}

const reviewRows = Object.values(ledger.monthly_review_records ?? {})
  .filter((item) => Number(String(item.month).slice(0, 4)) === targetYear)
  .sort((a, b) => String(a.month).localeCompare(String(b.month)))
  .map((item) => [
    item.month,
    item.status === "completed" ? "已审核完成" : "待审核更新",
    item.refresh_required === true ? "是" : "否",
    item.review_due_date ?? "",
    item.latest_raw_date ?? "",
    item.period_start ?? "",
    item.period_end ?? "",
    item.covered_days ?? null,
    item.city_count ?? null,
    item.completed_at ?? "",
    item.record_origin === "monthly_refresh"
      ? "月度审核刷新"
      : item.record_origin
        ? "历史审核文件初始化"
        : "每日原始数据登记",
    item.source_file ?? item.raw_source_file ?? "",
  ]);

const changeRows = (ledger.change_history ?? [])
  .filter((item) => Number(String(item.date).slice(0, 4)) === targetYear)
  .map((item) => [
    item.city,
    item.date,
    item.source_kind === "reviewed" ? "审核" : "原始",
    item.changed_at,
    item.previous_values?.pm25 ?? null,
    item.new_values?.pm25 ?? null,
    item.previous_values?.o3 ?? null,
    item.new_values?.o3 ?? null,
    item.previous_values?.aqi ?? null,
    item.new_values?.aqi ?? null,
    item.source_file,
  ]);

const countyOrder = ["昌江区", "珠山区", "浮梁县", "乐平市"];
const countyRows = [];
for (const county of countyOrder) {
  for (const [day, item] of Object.entries(countyLedger.records?.[county] ?? {}).sort()) {
    if (Number(day.slice(0, 4)) !== targetYear) continue;
    countyRows.push([
      county,
      day,
      item.pm25 ?? null,
      item.source_kind === "reviewed" ? "审核" : "原始",
      item.downloaded_at ?? "",
      item.source_file ?? "",
    ]);
  }
}

const workbook = Workbook.create();
const headerFormat = {
  fill: "#1F4E78",
  font: { bold: true, color: "#FFFFFF", name: "Microsoft YaHei" },
  horizontalAlignment: "center",
  verticalAlignment: "center",
  wrapText: true,
};
const bodyFont = { name: "Microsoft YaHei", size: 10, color: "#222222" };

// [BEGINNER-GUIDE] 函数 prepareSheet()
// 关键输入：name、headers、rows、widths；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 年度表初始化。标明可编辑确认栏与平台来源栏 ──
function prepareSheet(name, headers, rows, widths) {
  const sheet = workbook.worksheets.add(name);
  sheet.showGridLines = false;
  sheet.getRangeByIndexes(0, 0, 1, headers.length).values = [headers];
  if (rows.length) sheet.getRangeByIndexes(1, 0, rows.length, headers.length).values = rows;
  const usedRows = Math.max(2, rows.length + 1);
  const used = sheet.getRangeByIndexes(0, 0, usedRows, headers.length);
  used.format.font = bodyFont;
  sheet.getRangeByIndexes(0, 0, 1, headers.length).format = headerFormat;
  sheet.getRangeByIndexes(0, 0, usedRows, headers.length).format.borders = {
    preset: "all", style: "thin", color: "#D9E2F3",
  };
  widths.forEach((width, index) => {
    sheet.getRangeByIndexes(0, index, usedRows, 1).format.columnWidth = width;
  });
  sheet.getRangeByIndexes(1, 1, Math.max(1, rows.length), 1).format.numberFormat = "yyyy-mm-dd";
  sheet.freezePanes.freezeRows(1);
  sheet.freezePanes.freezeColumns(2);
  return sheet;
}

const main = prepareSheet(
  "所有地市日数据更新",
  ["城市", "日期", "有效版本", "有效PM2.5", "有效O3", "有效AQI", "平台原始PM2.5", "平台审核PM2.5", "人工修改说明", "来源文件"],
  mainRows,
  [12, 12, 10, 12, 10, 10, 15, 15, 22, 58],
);
main.getRange(`D2:H${Math.max(2, mainRows.length + 1)}`).format.numberFormat = "0.0";
main.getRange(`D2:F${Math.max(2, mainRows.length + 1)}`).format.fill = "#FFF2CC";
main.getRange(`I2:I${Math.max(2, mainRows.length + 1)}`).format.fill = "#FFF2CC";
main.getRange(`G2:H${Math.max(2, mainRows.length + 1)}`).format.fill = "#E7E6E6";

const reviews = prepareSheet(
  "月度审核记录",
  ["月份", "状态", "是否需要更新", "计划更新日", "最新原始日期", "审核起始日", "审核结束日", "覆盖天数", "城市数", "完成时间", "登记来源", "审核文件/原始来源"],
  reviewRows,
  [10, 14, 13, 13, 13, 13, 13, 10, 10, 22, 20, 62],
);
reviews.getRange(`J2:J${Math.max(2, reviewRows.length + 1)}`).format.numberFormat = "yyyy-mm-dd hh:mm:ss";

const counties = prepareSheet(
  "县区日值更新",
  ["县区", "日期", "PM2.5", "版本", "下载时间", "来源文件"],
  countyRows,
  [12, 12, 12, 10, 22, 62],
);
counties.getRange(`C2:C${Math.max(2, countyRows.length + 1)}`).format.numberFormat = "0.0";
counties.getRange(`E2:E${Math.max(2, countyRows.length + 1)}`).format.numberFormat = "yyyy-mm-dd hh:mm:ss";

prepareSheet(
  "来源变更记录",
  ["城市", "日期", "版本", "变更时间", "原PM2.5", "新PM2.5", "原O3", "新O3", "原AQI", "新AQI", "来源文件"],
  changeRows,
  [12, 12, 10, 22, 11, 11, 10, 10, 10, 10, 62],
);

const errors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 100 },
  summary: "ledger formula error scan",
});
if (errors.ndjson?.trim()) console.log(errors.ndjson);
const ganzhouIndex = mainRows.findIndex(
  (row) => row[0] === "赣州市" && row[1] === "2026-08-26",
);
if (ganzhouIndex >= 0) {
  const keyCheck = await workbook.inspect({
    kind: "table",
    range: `所有地市日数据更新!A${ganzhouIndex + 2}:J${ganzhouIndex + 3}`,
    include: "values,formulas",
    tableMaxRows: 3,
    tableMaxCols: 10,
  });
  console.log(keyCheck.ndjson);
}

if (previewDir) {
  await fs.mkdir(previewDir, { recursive: true });
  for (const [sheetName, range] of [
    ["所有地市日数据更新", "A1:J25"],
    ["月度审核记录", `A1:L${Math.max(2, reviewRows.length + 1)}`],
    ["县区日值更新", `A1:F${Math.max(2, Math.min(25, countyRows.length + 1))}`],
    ["来源变更记录", `A1:K${Math.max(2, Math.min(25, changeRows.length + 1))}`],
  ]) {
    const preview = await workbook.render({ sheetName, range, scale: 1.2, format: "png" });
    await fs.writeFile(
      path.join(previewDir, `${sheetName}.png`),
      new Uint8Array(await preview.arrayBuffer()),
    );
  }
}

await fs.mkdir(path.dirname(outputPath), { recursive: true });
const output = await SpreadsheetFile.exportXlsx(workbook);
const temporaryOutput = `${outputPath}.${process.pid}.tmp.xlsx`;
try {
  await output.save(temporaryOutput);
  await fs.rename(temporaryOutput, outputPath);
  // 导出工具会附带检查记录，随工作簿恢复原来的文件名。
  try {
    await fs.rename(`${temporaryOutput}.inspect.ndjson`, `${outputPath}.inspect.ndjson`);
  } catch (error) {
    if (error?.code !== "ENOENT") console.warn(`无法更新工作簿检查记录：${error.message}`);
  }
} finally {
  await fs.rm(temporaryOutput, { force: true });
  await fs.rm(`${temporaryOutput}.inspect.ndjson`, { force: true });
}
console.log(JSON.stringify({
  outputPath,
  rowCount: mainRows.length,
  reviewCount: reviewRows.length,
  changeCount: changeRows.length,
  countyRowCount: countyRows.length,
  ganzhou20260826: mainRows.find((row) => row[0] === "赣州市" && row[1] === "2026-08-26") ?? null,
  ganzhou20260827: mainRows.find((row) => row[0] === "赣州市" && row[1] === "2026-08-27") ?? null,
}));
