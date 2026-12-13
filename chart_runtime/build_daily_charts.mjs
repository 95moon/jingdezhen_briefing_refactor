import fs from "node:fs/promises";
import path from "node:path";
import { FileBlob, SpreadsheetFile, Workbook } from "@oai/artifact-tool";

process.on("uncaughtException", (error) => {
  console.error(`BUILD_ERROR: ${error?.message ?? error}`);
  process.exit(1);
});
process.on("unhandledRejection", (error) => {
  console.error(`BUILD_ERROR: ${error?.message ?? error}`);
  process.exit(1);
});

const payloadPath = process.env.CHART_PAYLOAD;
const outputDir = process.env.CHART_OUTPUT_DIR;
if (!payloadPath || !outputDir) {
  throw new Error("CHART_PAYLOAD and CHART_OUTPUT_DIR are required");
}

const payload = JSON.parse(await fs.readFile(payloadPath, "utf8"));
await fs.mkdir(outputDir, { recursive: true });
const debugCheckpoints = process.env.CHART_DEBUG_CHECKPOINTS === "1";

const workbook = Workbook.create();
workbook.setColorScheme({
  name: "Jingdezhen Air Quality",
  themeColors: {
    dk1: "#000000",
    lt1: "#FFFFFF",
    lt2: "#F2F2F2",
    accent1: "#00B050",
    accent2: "#FFF200",
    accent3: "#F4B183",
    accent4: "#FF0000",
    accent5: "#7030A0",
    accent6: "#9C6500",
  },
});

const FONT = "SimSun";
const BORDER = { preset: "all", style: "thin", color: "#000000" };
const CITY_COUNT = 11;
const COLORS = {
  excellent: "#00B050",
  good: "#FFF200",
  light: "#F4A300",
  moderate: "#FF0000",
  heavy: "#7030A0",
  severe: "#9C6500",
};

// [BEGINNER-GUIDE] 函数 isoToChinese()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 日期、标题及工作表基础 ──
function isoToChinese(value) {
  const [year, month, day] = value.split("-").map(Number);
  return `${year}年${month}月${day}日`;
}

// [BEGINNER-GUIDE] 函数 periodTitle()
// 关键输入：startDate、endDate；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function periodTitle(startDate, endDate) {
  return `${isoToChinese(startDate)}~${isoToChinese(endDate)}`;
}

// [BEGINNER-GUIDE] 函数 monthLabel()
// 关键输入：dateValue；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function monthLabel(dateValue) {
  const [year, month] = dateValue.split("-").map(Number);
  return `${year}年${month}月`;
}

// [BEGINNER-GUIDE] 函数 quoteSheet()
// 关键输入：name；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function quoteSheet(name) {
  return `'${String(name).replaceAll("'", "''")}'`;
}

// [BEGINNER-GUIDE] 函数 baseSheet()
// 关键输入：sheet；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function baseSheet(sheet) {
  sheet.showGridLines = false;
  sheet.getRange("A1:AZ200").format.font = {
    name: FONT,
    size: 11,
    color: "#000000",
  };
}

// [BEGINNER-GUIDE] 函数 writeRawAccum()
// 用途：把整理后的内容写入目标位置。
// 关键输入：sheet、rows、sourceLabel；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 原始累计、小时图与排名表 ──
function writeRawAccum(sheet, rows, sourceLabel) {
  baseSheet(sheet);
  sheet.getRange("A1:G1").values = [[
    "设区城市",
    "本期PM2.5",
    "同期PM2.5",
    "本期优良天数比例",
    "同期优良天数比例",
    "污染天数",
    "数据来源",
  ]];
  sheet.getRange("A2").write(
    rows.map((row) => [
      row.city,
      row.pm25_current,
      row.pm25_prior,
      row.good_current,
      row.good_prior,
      row.pollution_days,
      sourceLabel,
    ]),
  );
  sheet.getRange(`A1:G${rows.length + 1}`).format.borders = BORDER;
  sheet.getRange("A1:G1").format = {
    fill: "#D9EAF7",
    font: { name: FONT, size: 11, bold: true },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    borders: BORDER,
  };
  sheet.getRange(`B2:F${rows.length + 1}`).format.numberFormat = "0.0";
  sheet.getRange("A:A").format.columnWidthPx = 95;
  sheet.getRange("B:F").format.columnWidthPx = 110;
  sheet.getRange("G:G").format.columnWidthPx = 250;
  sheet.freezePanes.freezeRows(1);
}

function buildAccumSheet({
  sheetName,
  rawSheetName,
  rows,
  startDate,
  endDate,
  currentHeader,
  priorHeader,
}) {
  const sheet = workbook.worksheets.add(sheetName);
  baseSheet(sheet);
  const title = periodTitle(startDate, endDate);
  const orderedCities = rows
    .filter((row) => row.city !== "江西省")
    .sort((left, right) => left.pm25_current - right.pm25_current)
    .map((row) => row.city);

  sheet.mergeCells("A1:L1");
  sheet.getRange("A1").values = [[title]];
  sheet.getRange("A1:L1").format = {
    font: { name: FONT, size: 14, bold: true },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    borders: { preset: "outside", style: "medium", color: "#000000" },
  };
  sheet.getRange("1:1").format.rowHeightPx = 30;

  sheet.mergeCells("A2:A3");
  sheet.mergeCells("B2:F2");
  sheet.mergeCells("G2:K2");
  sheet.mergeCells("L2:L3");
  sheet.getRange("A2:L3").format = {
    font: { name: FONT, size: 12, bold: true },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    wrapText: true,
    borders: BORDER,
  };
  sheet.getRange("A2").values = [["设区城市"]];
  sheet.getRange("B2").values = [["PM₂.₅(剔沙)(μg/m³)"]];
  sheet.getRange("G2").values = [["优良天数比例（%）"]];
  sheet.getRange("L2").values = [["污染天数"]];
  sheet.getRange("B3:K3").values = [[
    currentHeader,
    "排名",
    priorHeader,
    "增幅（%）",
    "变化率\n排名",
    currentHeader,
    "排名",
    priorHeader,
    "增幅（%）",
    "变化率\n排名",
  ]];
  sheet.getRange("2:3").format.rowHeightPx = 34;

  const firstRow = 4;
  const lastCityRow = firstRow + CITY_COUNT - 1;
  const provinceRow = lastCityRow + 1;
  const noteRow = provinceRow + 1;
  const lookupRange = `${quoteSheet(rawSheetName)}!$A$2:$F$${rows.length + 1}`;

  sheet.getRange(`A${firstRow}:A${lastCityRow}`).write(orderedCities.map((city) => [city]));
  for (let row = firstRow; row <= lastCityRow; row += 1) {
    sheet.getRange(`B${row}`).formulas = [[`=VLOOKUP($A${row},${lookupRange},2,FALSE)`]];
    sheet.getRange(`C${row}`).formulas = [[`=RANK.EQ(B${row},$B$${firstRow}:$B$${lastCityRow},1)`]];
    sheet.getRange(`D${row}`).formulas = [[`=VLOOKUP($A${row},${lookupRange},3,FALSE)`]];
    sheet.getRange(`E${row}`).formulas = [[`=ROUND((B${row}-D${row})/D${row}*100,1)`]];
    sheet.getRange(`F${row}`).formulas = [[`=RANK.EQ(E${row},$E$${firstRow}:$E$${lastCityRow},1)`]];
    sheet.getRange(`G${row}`).formulas = [[`=VLOOKUP($A${row},${lookupRange},4,FALSE)`]];
    sheet.getRange(`H${row}`).formulas = [[`=RANK.EQ(G${row},$G$${firstRow}:$G$${lastCityRow},0)`]];
    sheet.getRange(`I${row}`).formulas = [[`=VLOOKUP($A${row},${lookupRange},5,FALSE)`]];
    sheet.getRange(`J${row}`).formulas = [[`=ROUND(G${row}-I${row},1)`]];
    sheet.getRange(`K${row}`).formulas = [[`=RANK.EQ(J${row},$J$${firstRow}:$J$${lastCityRow},0)`]];
    sheet.getRange(`L${row}`).formulas = [[`=VLOOKUP($A${row},${lookupRange},6,FALSE)`]];
  }
  sheet.getRange(`A${provinceRow}`).values = [["江西省"]];
  for (const [column, index] of [["B", 2], ["D", 3], ["G", 4], ["I", 5], ["L", 6]]) {
    sheet.getRange(`${column}${provinceRow}`).formulas = [[
      `=VLOOKUP($A${provinceRow},${lookupRange},${index},FALSE)`,
    ]];
  }
  sheet.getRange(`E${provinceRow}`).formulas = [[
    `=ROUND((B${provinceRow}-D${provinceRow})/D${provinceRow}*100,1)`,
  ]];
  sheet.getRange(`J${provinceRow}`).formulas = [[
    `=ROUND(G${provinceRow}-I${provinceRow},1)`,
  ]];

  sheet.getRange(`A${firstRow}:L${provinceRow}`).format = {
    font: { name: FONT, size: 11 },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    borders: BORDER,
  };
  sheet.getRange(`B${firstRow}:B${provinceRow}`).format.numberFormat = "0.0";
  sheet.getRange(`D${firstRow}:D${provinceRow}`).format.numberFormat = "0.0";
  sheet.getRange(`E${firstRow}:E${provinceRow}`).format.numberFormat = "0.0";
  sheet.getRange(`G${firstRow}:G${provinceRow}`).format.numberFormat = "0.0";
  sheet.getRange(`I${firstRow}:I${provinceRow}`).format.numberFormat = "0.0";
  sheet.getRange(`J${firstRow}:J${provinceRow}`).format.numberFormat = "0.0";
  sheet.getRange(`L${firstRow}:L${provinceRow}`).format.numberFormat = "0";
  sheet.getRange(`${firstRow}:${provinceRow}`).format.rowHeightPx = 28;

  const targetRow = firstRow + orderedCities.indexOf("景德镇市");
  if (targetRow >= firstRow) {
    sheet.getRange(`A${targetRow}:L${targetRow}`).format = {
      fill: "#FFFF00",
      font: { name: FONT, size: 11, bold: true, color: "#FF0000" },
      horizontalAlignment: "center",
      verticalAlignment: "center",
      borders: BORDER,
    };
  }

  sheet.mergeCells(`A${noteRow}:L${noteRow}`);
  sheet.getRange(`A${noteRow}`).values = [[
    `备注：当前累计数据来自审核（实况）剔沙报表，${startDate.slice(0, 4)}年1月1日起优良天数比例按新标准执行。`,
  ]];
  sheet.getRange(`A${noteRow}:L${noteRow}`).format = {
    font: { name: FONT, size: 10 },
    horizontalAlignment: "left",
    verticalAlignment: "center",
    borders: { preset: "outside", style: "medium", color: "#000000" },
  };
  sheet.getRange(`${noteRow}:${noteRow}`).format.rowHeightPx = 25;

  sheet.getRange("A:A").format.columnWidthPx = 105;
  sheet.getRange("B:L").format.columnWidthPx = 105;
  sheet.freezePanes.freezeRows(3);
  return { sheet, renderRange: `A1:L${noteRow}` };
}

// [BEGINNER-GUIDE] 函数 buildHourlySheet()
// 用途：根据输入数据构建 Excel、图表或中间数据结构。
// 关键输入：hourly；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function buildHourlySheet(hourly) {
  const hourlyHeatmapSheet = workbook.worksheets.add("小时热力图");
  baseSheet(hourlyHeatmapSheet);
  const hours = hourly.hours;
  if (hours.length !== 31) {
    throw new Error(`小时热力图必须包含31个小时，当前为${hours.length}个。`);
  }

  hourlyHeatmapSheet.mergeCells("A1:A2");
  hourlyHeatmapSheet.mergeCells("B1:B2");
  hourlyHeatmapSheet.mergeCells("C1:Z1");
  hourlyHeatmapSheet.mergeCells("AA1:AG1");
  hourlyHeatmapSheet.getRange("A1").values = [["值"]];
  hourlyHeatmapSheet.getRange("B1").values = [["站点"]];
  hourlyHeatmapSheet.getRange("C1").values = [[isoToChinese(hourly.start_date)]];
  hourlyHeatmapSheet.getRange("AA1").values = [[isoToChinese(hourly.end_date)]];
  hourlyHeatmapSheet.getRange("C2:AG2").values = [hours.map((item) => item.label)];
  hourlyHeatmapSheet.getRange("A1:AG2").format = {
    font: { name: FONT, size: 10 },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    borders: BORDER,
  };

  const blocks = [
    ["PM₂.₅", "PM2.5"],
    ["PM₁₀", "PM10"],
    ["SO₂", "SO2"],
    ["NO₂", "NO2"],
    ["CO", "CO"],
    ["O₃", "O3"],
  ];
  const rawStartColumn = 38; // AL
  const blockRows = [];
  let row = 3;
  for (const [displayName, key] of blocks) {
    const records = hourly.pollutants[key];
    if (!Array.isArray(records) || records.length !== 4) {
      throw new Error(`${key}必须包含4个国控站。`);
    }
    const startRow = row;
    const endRow = row + 3;
    blockRows.push([startRow, endRow]);
    hourlyHeatmapSheet.mergeCells(`A${startRow}:A${endRow}`);
    hourlyHeatmapSheet.getRange(`A${startRow}`).values = [[displayName]];
    hourlyHeatmapSheet.getRange(`B${startRow}:B${endRow}`).write(records.map((item) => [item.station]));

    for (let stationIndex = 0; stationIndex < 4; stationIndex += 1) {
      const sourceRow = startRow + stationIndex;
      const values = records[stationIndex].values;
      if (!Array.isArray(values) || values.length !== 31) {
        throw new Error(`${key}/${records[stationIndex].station}必须包含31个小时值。`);
      }
      const rawRange = hourlyHeatmapSheet.getRangeByIndexes(sourceRow - 1, rawStartColumn - 1, 1, 31);
      rawRange.values = [values];
      const formulas = values.map((_, index) => {
        const sourceCell = workbook.utils.toA1String(sourceRow, rawStartColumn + index);
        return `=IF(${sourceCell}="","",IF(${sourceCell}=0,"",${sourceCell}))`;
      });
      hourlyHeatmapSheet.getRange(`C${sourceRow}:AG${sourceRow}`).formulas = [formulas];
    }

    const colorRange = hourlyHeatmapSheet.getRange(`C${startRow}:AG${endRow}`);
    colorRange.conditionalFormats.add("colorScale", {
      criteria: [
        { type: "lowestValue", color: "#63BE7B" },
        { type: "percentile", value: 50, color: "#FFEB84" },
        { type: "highestValue", color: "#F8696B" },
      ],
    });
    hourlyHeatmapSheet.getRange(`A${startRow}:AG${endRow}`).format = {
      font: { name: FONT, size: 10 },
      horizontalAlignment: "center",
      verticalAlignment: "center",
    };
    hourlyHeatmapSheet.getRange(`A${startRow}:B${endRow}`).format.borders = {
      preset: "outside",
      style: "thin",
      color: "#000000",
    };
    row = endRow + 2;
  }

  hourlyHeatmapSheet.getRange("AA1:AA32").format.borders = {
    left: { style: "medium", color: "#000000" },
  };
  hourlyHeatmapSheet.getRange("A:A").format.columnWidthPx = 70;
  hourlyHeatmapSheet.getRange("B:B").format.columnWidthPx = 145;
  hourlyHeatmapSheet.getRange("C:AG").format.columnWidthPx = 38;
  hourlyHeatmapSheet.getRange("1:2").format.rowHeightPx = 25;
  for (const [startRow, endRow] of blockRows) {
    hourlyHeatmapSheet.getRange(`${startRow}:${endRow}`).format.rowHeightPx = 23;
  }
  hourlyHeatmapSheet.freezePanes.freezeRows(2);
  hourlyHeatmapSheet.freezePanes.freezeColumns(2);
  return { sheet: hourlyHeatmapSheet, renderRange: "A1:AG31" };
}

// [BEGINNER-GUIDE] 函数 classifyPollutantLevel()
// 关键输入：pollutant、value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function classifyPollutantLevel(pollutant, value) {
  const limits = pollutant === "PM2.5"
    ? [35, 60, 115, 150, 250]
    : [100, 160, 215, 265, 800];
  if (value <= limits[0]) return "优";
  if (value <= limits[1]) return "良";
  if (value <= limits[2]) return "轻度污染";
  if (value <= limits[3]) return "中度污染";
  if (value <= limits[4]) return "重度污染";
  return "严重污染";
}

function buildRankingSheet({
  sheetName,
  pollutant,
  displayPollutant,
  dateValue,
  rows,
  unit,
}) {
  const sheet = workbook.worksheets.add(sheetName);
  baseSheet(sheet);
  const sorted = [...rows].sort(
    (left, right) => left.value - right.value,
  );
  const values = sorted.map((item) => item.value);
  const ranks = values.map((value) => 1 + values.filter((peer) => peer < value).length);
  const headers = ["严重污染", "重度污染", "中度污染", "轻度污染", "良", "优"];
  const fills = [
    COLORS.severe,
    COLORS.heavy,
    COLORS.moderate,
    COLORS.light,
    COLORS.good,
    COLORS.excellent,
  ];

  sheet.getRange("P2:V2").values = [["城市", ...headers]];
  for (let index = 0; index < sorted.length; index += 1) {
    const row = 3 + index;
    const value = sorted[index].value;
    const currentClass = classifyPollutantLevel(pollutant, value);
    sheet.getRange(`P${row}`).values = [[sorted[index].city]];
    sheet.getRange(`Q${row}:V${row}`).values = [[
      currentClass === "严重污染" ? value : 0,
      currentClass === "重度污染" ? value : 0,
      currentClass === "中度污染" ? value : 0,
      currentClass === "轻度污染" ? value : 0,
      currentClass === "良" ? value : 0,
      currentClass === "优" ? value : 0,
    ]];
  }
  sheet.getRange("P2:V13").format.borders = BORDER;
  sheet.getRange("P2:V2").format.font = { name: FONT, size: 10, bold: true };

  const maximum = pollutant === "PM2.5"
    ? Math.max(25, Math.ceil(Math.max(...values) * 1.25 / 5) * 5)
    : Math.max(110, Math.ceil(Math.max(...values) * 1.15 / 10) * 10);
  const chart = sheet.charts.add("bar", sheet.getRange("P2:V13"));
  chart.title = `${isoToChinese(dateValue)}全省${displayPollutant}排名`;
  chart.titleTextStyle.fontSize = 13;
  chart.hasLegend = true;
  chart.legend.position = "right";
  chart.legend.textStyle.fontSize = 10;
  chart.barOptions.direction = "column";
  chart.barOptions.grouping = "stacked";
  chart.barOptions.gapWidth = 85;
  chart.barOptions.overlap = 100;
  chart.xAxis.axisType = "textAxis";
  chart.xAxis.textStyle.fontSize = 9;
  chart.yAxis.min = 0;
  chart.yAxis.max = maximum;
  chart.yAxis.numberFormatCode = "0";
  chart.yAxis.title.text = `${displayPollutant}（${unit}）`;
  chart.yAxis.title.textStyle.fontSize = 10;
  chart.yAxis.textStyle.fontSize = 9;
  chart.dataLabels.showValue = false;
  chart.setPosition("A1", "N20");
  for (let index = 0; index < chart.series.items.length && index < fills.length; index += 1) {
    chart.series.items[index].fill = fills[index];
  }

  sheet.getRange("A22").values = [["排名"]];
  sheet.getRange("A23").values = [[displayPollutant]];
  sheet.getRange("B21:L21").values = [sorted.map((item) => item.city)];
  sheet.getRange("B22:L22").values = [ranks];
  sheet.getRange("B23:L23").values = [values];
  sheet.getRange("A21:L23").format = {
    font: { name: FONT, size: 10 },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    borders: {
      top: { style: "thin", color: "#000000" },
      bottom: { style: "thin", color: "#000000" },
    },
  };
  sheet.getRange("B21:L21").format.wrapText = true;
  sheet.getRange("A:A").format.columnWidthPx = 55;
  sheet.getRange("B:L").format.columnWidthPx = 64;
  sheet.getRange("21:23").format.rowHeightPx = 24;
  return { sheet, renderRange: "A1:N24" };
}

const rawYear = workbook.worksheets.add("RawYear");
const rawMonth = workbook.worksheets.add("RawMonth");
writeRawAccum(rawYear, payload.year.rows, payload.year.source);
writeRawAccum(rawMonth, payload.month.rows, payload.month.source);
console.log("BUILD_STAGE: raw");
if (debugCheckpoints) await SpreadsheetFile.exportXlsx(workbook);

const yearResult = buildAccumSheet({
  sheetName: "年累计",
  rawSheetName: "RawYear",
  rows: payload.year.rows,
  startDate: payload.year.start_date,
  endDate: payload.year.end_date,
  currentHeader: `${payload.year.current_year}年\n累计`,
  priorHeader: `${payload.year.prior_year}年\n同期`,
});
const monthResult = buildAccumSheet({
  sheetName: "月累计",
  rawSheetName: "RawMonth",
  rows: payload.month.rows,
  startDate: payload.month.start_date,
  endDate: payload.month.end_date,
  currentHeader: `${monthLabel(payload.month.start_date)}\n累计`,
  priorHeader: `${payload.month.prior_year}年${Number(payload.month.start_date.slice(5, 7))}月\n同期`,
});
console.log("BUILD_STAGE: accum");
if (debugCheckpoints) await SpreadsheetFile.exportXlsx(workbook);
const hourlyResult = buildHourlySheet(payload.hourly);
console.log("BUILD_STAGE: hourly");
if (debugCheckpoints) await SpreadsheetFile.exportXlsx(workbook);
const pm25Result = buildRankingSheet({
  sheetName: "PM2.5全省排名",
  pollutant: "PM2.5",
  displayPollutant: "PM₂.₅",
  dateValue: payload.daily.date,
  rows: payload.daily.rows.map((row) => ({ city: row.city, value: row.pm25 })),
  unit: "μg/m³",
});
console.log("BUILD_STAGE: pm25");
if (debugCheckpoints) await SpreadsheetFile.exportXlsx(workbook);
const o3Result = buildRankingSheet({
  sheetName: "O3全省排名",
  pollutant: "O3",
  displayPollutant: "O₃",
  dateValue: payload.daily.date,
  rows: payload.daily.rows.map((row) => ({ city: row.city, value: row.o3 })),
  unit: "μg/m³",
});
console.log("BUILD_STAGE: o3");
if (debugCheckpoints) await SpreadsheetFile.exportXlsx(workbook);

const metadata = workbook.worksheets.add("说明");
baseSheet(metadata);
metadata.getRange("A1:B11").values = [
  ["项目", "景德镇市空气质量每日一键出图"],
  ["统计日期", payload.daily.date],
  ["年累计来源", payload.year.source],
  ["月累计来源", payload.month.source],
  ["城市日均来源", payload.daily.source],
  ["站点小时来源", payload.hourly.source],
  ["小时窗口", `${payload.hourly.start_date} 01:00—${payload.hourly.end_date} 07:00`],
  ["小时站点范围", payload.hourly.stations.join("、")],
  ["累计排名", "PM2.5及同比变化率升序；优良率及同比增幅降序；并列采用RANK.EQ"],
  ["小时色阶", "各污染物四站×31小时分别采用最小值—50百分位—最大值绿黄红色阶"],
  ["生成时间", payload.generated_at || new Date().toISOString()],
];
metadata.getRange("A1:B11").format.borders = BORDER;
metadata.getRange("A1:A11").format = {
  fill: "#D9EAF7",
  font: { name: FONT, size: 11, bold: true },
  borders: BORDER,
};
metadata.getRange("A:A").format.columnWidthPx = 130;
metadata.getRange("B:B").format.columnWidthPx = 680;
metadata.getRange("A1:B11").format.wrapText = true;
metadata.freezePanes.freezeRows(1);
console.log("BUILD_STAGE: metadata");

const results = [
  ["年累计", yearResult],
  ["月累计", monthResult],
  ["小时热力图", hourlyResult],
  ["PM2.5全省排名", pm25Result],
  ["O3全省排名", o3Result],
];

const outputName = `景德镇空气质量每日图表_${payload.daily.date}.xlsx`;
console.log("BUILD_STAGE: export");
const exported = await SpreadsheetFile.exportXlsx(workbook);
await exported.save(path.join(outputDir, outputName));

for (const [label, result] of results) {
  const preview = await workbook.render({
    sheetName: result.sheet.name,
    range: result.renderRange,
    scale: label === "小时热力图" ? 1.2 : 1.5,
    format: "png",
  });
  await fs.writeFile(
    path.join(outputDir, `${label}_${payload.daily.date}.png`),
    new Uint8Array(await preview.arrayBuffer()),
  );
}

const formulaErrors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 200 },
  maxChars: 20000,
});
await fs.writeFile(
  path.join(outputDir, "公式错误检查.ndjson"),
  formulaErrors.ndjson,
  "utf8",
);
await fs.rm(path.join(outputDir, `${outputName}.inspect.ndjson`), { force: true });

console.log(JSON.stringify({
  workbook: path.join(outputDir, outputName),
  images: results.map(([label]) => path.join(outputDir, `${label}_${payload.daily.date}.png`)),
}));
