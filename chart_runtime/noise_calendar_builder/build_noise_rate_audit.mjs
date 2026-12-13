import fs from "node:fs/promises";
import path from "node:path";
import { FileBlob, SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const root = "C:/Users/HASEE/Documents/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_login";
const sourceRoot = `${root}/噪声达标率口径抽查/20260807_165503`;
const outputPath = `${sourceRoot}/噪声达标率算法核对_2026-07抽样.xlsx`;
const previewDir = `${root}/chart_runtime/noise_calendar_builder/rate_audit_previews`;
const samples = [
  ["2026-07-03", "2026-07-05"],
  ["2026-07-17", "2026-07-19"],
  ["2026-07-22", "2026-07-24"],
];

// [BEGINNER-GUIDE] 函数 excelDate()
// 关键输入：day；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 时间、数值和工作表样式。核查表与正式出图区分标注 ──
function excelDate(day) {
  const [year, month, date] = day.split("-").map(Number);
  return new Date(year, month - 1, date);
}

// [BEGINNER-GUIDE] 函数 numericOrText()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function numericOrText(value) {
  const number = Number(value);
  return value !== "" && Number.isFinite(number) ? number : value;
}

// [BEGINNER-GUIDE] 函数 readValues()
// 用途：读取并解析目标内容。
// 关键输入：filePath；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
async function readValues(filePath) {
  const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(filePath));
  return workbook.worksheets.getItemAt(0).getUsedRange().values;
}

const sourceData = [];
for (const [start, end] of samples) {
  const label = `${start}至${end}`;
  const folder = `${sourceRoot}/${label}`;
  const stationFile = `站点日报_审核_${label}.xlsx`;
  const functionalFile = `功能区日统计_审核_${label}.xlsx`;
  const station = await readValues(`${folder}/${stationFile}`);
  const functional = await readValues(`${folder}/${functionalFile}`);
  const cityRow = functional.find((row) => String(row[0] || "").trim() === "景德镇市");
  sourceData.push({
    start,
    end,
    label,
    folder,
    stationFile,
    functionalFile,
    station,
    functional,
    cityRow,
  });
}

const workbook = Workbook.create();
const comparison = workbook.worksheets.add("算法对照");
const daily = workbook.worksheets.add("逐日汇总");
const stationSummary = workbook.worksheets.add("按站汇总");
const rawDataSheet = workbook.worksheets.add("原始数据");
const systemRaw = workbook.worksheets.add("系统区间原始");

for (const sheet of [comparison, daily, stationSummary, rawDataSheet, systemRaw]) {
  sheet.showGridLines = false;
}

const colors = {
  navy: "#1F4E78",
  blue: "#4472C4",
  lightBlue: "#D9EAF7",
  paleBlue: "#EAF3F8",
  cream: "#FFFBEA",
  red: "#FCE8E6",
  green: "#DDF4E7",
  border: "#B8C4CE",
  gray: "#F2F2F2",
  dark: "#1F2933",
  white: "#FFFFFF",
};

// [BEGINNER-GUIDE] 函数 styleTitle()
// 关键输入：sheet、range、text；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function styleTitle(sheet, range, text) {
  range.merge();
  range.values = [[text]];
  range.format = {
    fill: colors.navy,
    font: { bold: true, color: colors.white, size: 16 },
    horizontalAlignment: "center",
    verticalAlignment: "center",
  };
  range.format.rowHeight = 30;
}

// [BEGINNER-GUIDE] 函数 styleHeader()
// 关键输入：range；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function styleHeader(range) {
  range.format = {
    fill: colors.blue,
    font: { bold: true, color: colors.white },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    wrapText: true,
    borders: { preset: "all", style: "thin", color: colors.border },
  };
}

// 原始数据
styleTitle(rawDataSheet, rawDataSheet.getRange("A1:O1"), "平台重新下载的景德镇7站审核原始数据（夜间口径核对）");
rawDataSheet.getRange("A2:O2").values = [[
  "抽样区间",
  "城市",
  "区县",
  "站点",
  "站点类型",
  "唯一编码",
  "日期",
  "Ld(dB)",
  "昼间是否达标",
  "Ln(dB)",
  "夜间是否达标",
  "夜间有效标记",
  "夜间达标标记",
  "夜间不达标标记",
  "来源文件",
]];
styleHeader(rawDataSheet.getRange("A2:O2"));

const rawRows = [];
for (const sample of sourceData) {
  for (const row of sample.station.slice(1)) {
    const day = String(row[5] || "").slice(0, 10);
    rawRows.push([
      sample.label,
      row[0],
      row[1],
      row[2],
      row[3],
      numericOrText(row[4]),
      excelDate(day),
      numericOrText(row[6]),
      row[7],
      numericOrText(row[8]),
      row[9],
      null,
      null,
      null,
      sample.stationFile,
    ]);
  }
}
const rawEnd = rawRows.length + 2;
rawDataSheet.getRange(`A3:O${rawEnd}`).values = rawRows;
rawDataSheet.getRange("L3").formulas = [[`=IF(OR(K3="达标",K3="不达标"),1,0)`]];
rawDataSheet.getRange(`L3:L${rawEnd}`).fillDown();
rawDataSheet.getRange("M3").formulas = [[`=IF(K3="达标",1,IF(K3="不达标",0,""))`]];
rawDataSheet.getRange(`M3:M${rawEnd}`).fillDown();
rawDataSheet.getRange("N3").formulas = [[`=IF(K3="不达标",1,IF(K3="达标",0,""))`]];
rawDataSheet.getRange(`N3:N${rawEnd}`).fillDown();
rawDataSheet.getRange(`A3:O${rawEnd}`).format.borders = {
  preset: "inside",
  style: "thin",
  color: "#D9E1E8",
};
rawDataSheet.getRange(`G3:G${rawEnd}`).format.numberFormat = "yyyy-mm-dd";
rawDataSheet.getRange(`F3:F${rawEnd}`).format.numberFormat = "0";
rawDataSheet.getRange(`H3:H${rawEnd}`).format.numberFormat = "0.0";
rawDataSheet.getRange(`J3:J${rawEnd}`).format.numberFormat = "0.0";
rawDataSheet.getRange(`L3:N${rawEnd}`).format.fill = colors.paleBlue;
rawDataSheet.freezePanes.freezeRows(2);

// 逐日汇总，按截图样式分成三个区间块。
styleTitle(daily, daily.getRange("A1:H1"), "逐日汇总（审核数据，夜间）");
daily.getRange("A2:H2").merge();
daily.getRange("A2").values = [["有效站点仅统计夜间状态为“达标/不达标”的记录；“—”不进入分母。F列为每日先修约到0.1%后的累计平均，G列为总池子累计。"]];
daily.getRange("A2:H2").format = { fill: colors.gray, font: { color: colors.dark }, wrapText: true };

const dailyBlocks = [];
let dailyRow = 4;
for (const sample of sourceData) {
  const titleRow = dailyRow;
  daily.getRange(`A${titleRow}:H${titleRow}`).merge();
  daily.getRange(`A${titleRow}`).values = [[sample.label]];
  daily.getRange(`A${titleRow}:H${titleRow}`).format = {
    fill: colors.lightBlue,
    font: { bold: true, color: colors.navy },
    horizontalAlignment: "left",
  };
  const headerRow = titleRow + 1;
  daily.getRange(`A${headerRow}:H${headerRow}`).values = [[
    "日期",
    "有效站点数",
    "不达标站点数",
    "达标站点数",
    "当天达标率",
    "按系统显示精度累计",
    "总池子累计",
    "数据完整性",
  ]];
  styleHeader(daily.getRange(`A${headerRow}:H${headerRow}`));
  const startRow = headerRow + 1;
  const days = [sample.start];
  let cursor = excelDate(sample.start);
  const endDate = excelDate(sample.end);
  while (cursor < endDate) {
    cursor = new Date(cursor.getFullYear(), cursor.getMonth(), cursor.getDate() + 1);
    days.push(`${cursor.getFullYear()}-${String(cursor.getMonth() + 1).padStart(2, "0")}-${String(cursor.getDate()).padStart(2, "0")}`);
  }
  daily.getRange(`A${startRow}:A${startRow + days.length - 1}`).values = days.map((day) => [excelDate(day)]);
  for (let index = 0; index < days.length; index += 1) {
    const row = startRow + index;
    const roundedDailyTerms = [];
    for (let sourceRow = startRow; sourceRow <= row; sourceRow += 1) {
      roundedDailyTerms.push(`ROUND(E${sourceRow},3)`);
    }
    daily.getRange(`B${row}:H${row}`).formulas = [[
      `=SUMIFS('原始数据'!$L$3:$L$${rawEnd},'原始数据'!$A$3:$A$${rawEnd},$A$${titleRow},'原始数据'!$G$3:$G$${rawEnd},A${row})`,
      `=SUMIFS('原始数据'!$N$3:$N$${rawEnd},'原始数据'!$A$3:$A$${rawEnd},$A$${titleRow},'原始数据'!$G$3:$G$${rawEnd},A${row})`,
      `=SUMIFS('原始数据'!$M$3:$M$${rawEnd},'原始数据'!$A$3:$A$${rawEnd},$A$${titleRow},'原始数据'!$G$3:$G$${rawEnd},A${row})`,
      `=IF(B${row}=0,"",D${row}/B${row})`,
      `=IF(B${row}=0,"",SUM(${roundedDailyTerms.join(",")})/COUNT(E$${startRow}:E${row}))`,
      `=IF(SUM(B$${startRow}:B${row})=0,"",SUM(D$${startRow}:D${row})/SUM(B$${startRow}:B${row}))`,
      `=IF(B${row}=7,"完整7站",IF(B${row}=0,"无有效夜间数据","仅"&B${row}&"站有效"))`,
    ]];
  }
  const endRow = startRow + days.length - 1;
  daily.getRange(`A${startRow}:H${endRow}`).format = {
    borders: { preset: "all", style: "thin", color: colors.border },
    verticalAlignment: "center",
  };
  daily.getRange(`A${startRow}:A${endRow}`).format.numberFormat = "yyyy-mm-dd";
  daily.getRange(`B${startRow}:D${endRow}`).format.horizontalAlignment = "center";
  daily.getRange(`E${startRow}:G${endRow}`).format.numberFormat = "0.0%";
  daily.getRange(`A${startRow}:E${endRow}`).format.fill = colors.cream;
  daily.getRange(`F${startRow}:G${endRow}`).format.fill = colors.paleBlue;
  daily.getRange(`C${startRow}:C${endRow}`).conditionalFormats.add("cellIs", {
    operator: "greaterThan",
    formula: 0,
    format: { fill: colors.red, font: { color: "#C00000", bold: true } },
  });
  daily.getRange(`C${startRow}:C${endRow}`).conditionalFormats.add("cellIs", {
    operator: "equal",
    formula: 0,
    format: { fill: colors.green, font: { color: "#107C41" } },
  });
  dailyBlocks.push({ sample, titleRow, startRow, endRow });
  dailyRow = endRow + 2;
}
daily.freezePanes.freezeRows(2);

// 按站汇总。
styleTitle(stationSummary, stationSummary.getRange("A1:F1"), "各站分别累计后平均（夜间）");
stationSummary.getRange("A2:F2").values = [["抽样区间", "站点", "有效天数", "达标天数", "不达标天数", "站点累计达标率"]];
styleHeader(stationSummary.getRange("A2:F2"));
const sites = [...new Set(rawRows.map((row) => row[3]))].sort((a, b) => a.localeCompare(b, "zh-CN"));
const stationRows = [];
for (const sample of sourceData) {
  for (const site of sites) stationRows.push([sample.label, site, null, null, null, null]);
}
const stationEnd = stationRows.length + 2;
stationSummary.getRange(`A3:F${stationEnd}`).values = stationRows;
for (let row = 3; row <= stationEnd; row += 1) {
  stationSummary.getRange(`C${row}:F${row}`).formulas = [[
    `=SUMIFS('原始数据'!$L$3:$L$${rawEnd},'原始数据'!$A$3:$A$${rawEnd},A${row},'原始数据'!$D$3:$D$${rawEnd},B${row})`,
    `=SUMIFS('原始数据'!$M$3:$M$${rawEnd},'原始数据'!$A$3:$A$${rawEnd},A${row},'原始数据'!$D$3:$D$${rawEnd},B${row})`,
    `=SUMIFS('原始数据'!$N$3:$N$${rawEnd},'原始数据'!$A$3:$A$${rawEnd},A${row},'原始数据'!$D$3:$D$${rawEnd},B${row})`,
    `=IF(C${row}=0,"",D${row}/C${row})`,
  ]];
}
stationSummary.getRange(`A3:F${stationEnd}`).format.borders = { preset: "all", style: "thin", color: colors.border };
stationSummary.getRange(`F3:F${stationEnd}`).format.numberFormat = "0.0%";
stationSummary.freezePanes.freezeRows(2);

// 系统区间原始报表，保留平台导出的两层表头和全省行。
let systemRow = 1;
const systemBlocks = [];
for (const sample of sourceData) {
  systemRaw.getRange(`A${systemRow}:V${systemRow}`).merge();
  systemRaw.getRange(`A${systemRow}`).values = [[`${sample.label}｜${sample.functionalFile}`]];
  systemRaw.getRange(`A${systemRow}:V${systemRow}`).format = { fill: colors.navy, font: { bold: true, color: colors.white } };
  const startRow = systemRow + 1;
  const endRow = startRow + sample.functional.length - 1;
  systemRaw.getRange(`A${startRow}:V${endRow}`).values = sample.functional.map((row) => {
    const output = Array(22).fill(null);
    row.slice(0, 22).forEach((value, index) => { output[index] = value; });
    return output;
  });
  styleHeader(systemRaw.getRange(`A${startRow}:V${startRow + 1}`));
  systemRaw.getRange(`A${startRow}:V${endRow}`).format.borders = { preset: "all", style: "thin", color: colors.border };
  systemBlocks.push({ sample, startRow, endRow });
  systemRow = endRow + 2;
}

// 算法对照总表。
styleTitle(comparison, comparison.getRange("A1:H1"), "噪声夜间达标率算法核对（平台实时抽样下载）");
comparison.getRange("A2:H2").values = [[
  "抽样区间",
  "系统区间结果",
  "不同天精确平均",
  "每日先修约0.1%再平均",
  "总池子计算",
  "各站累计后平均",
  "与系统相同",
  "说明",
]];
styleHeader(comparison.getRange("A2:H2"));

for (let index = 0; index < sourceData.length; index += 1) {
  const row = 3 + index;
  const block = dailyBlocks[index];
  const stationStart = 3 + index * sites.length;
  const stationBlockEnd = stationStart + sites.length - 1;
  const sample = sourceData[index];
  comparison.getRange(`A${row}:B${row}`).values = [[sample.label, Number(sample.cityRow[20]) / 100]];
  comparison.getRange(`C${row}:H${row}`).formulas = [[
    `=AVERAGE('逐日汇总'!$E$${block.startRow}:$E$${block.endRow})`,
    `='逐日汇总'!$F$${block.endRow}`,
    `=SUM('逐日汇总'!$D$${block.startRow}:$D$${block.endRow})/SUM('逐日汇总'!$B$${block.startRow}:$B$${block.endRow})`,
    `=AVERAGE('按站汇总'!$F$${stationStart}:$F$${stationBlockEnd})`,
    `=IF(ABS(B${row}-D${row})<0.0005,"每日修约后平均",IF(ABS(B${row}-C${row})<0.0005,"不同天精确平均",IF(ABS(B${row}-E${row})<0.0005,"总池子",IF(ABS(B${row}-F${row})<0.0005,"各站平均","均不完全一致"))))`,
    `=IF(COUNTIF('逐日汇总'!$H$${block.startRow}:$H$${block.endRow},"<>完整7站")>0,"区间存在缺站/无效夜间记录","区间每天完整7站")`,
  ]];
}
comparison.getRange("A3:H5").format = { borders: { preset: "all", style: "thin", color: colors.border }, verticalAlignment: "center" };
comparison.getRange("B3:F5").format.numberFormat = "0.0%";
comparison.getRange("B3:B5").format.fill = colors.lightBlue;
comparison.getRange("C3:F5").format.fill = colors.cream;
comparison.getRange("G3:G5").format = { fill: colors.green, font: { bold: true, color: "#107C41" }, horizontalAlignment: "center" };
comparison.getRange("A7:H7").merge();
comparison.getRange("A7").values = [["重要：7月18日新下载审核原始表中仅3个站点有夜间有效值，另外4个站点为“—”；您截图中则为7个有效、5个不达标，说明两者不是同一版数据。本工作簿不会把“—”算作不达标。平台80.9%与“每日先修约到0.1%再平均”一致；仅凭这三个区间还不能区分平台是先修约还是最终截断。"]];
comparison.getRange("A7:H7").format = { fill: colors.red, font: { color: "#9C0006", bold: true }, wrapText: true };
comparison.getRange("A7:H7").format.rowHeight = 42;

// 宽度与对齐。
comparison.getRange("A1:H7").format.wrapText = true;
comparison.getRange("A:A").format.columnWidth = 24;
comparison.getRange("B:F").format.columnWidth = 18;
comparison.getRange("G:G").format.columnWidth = 20;
comparison.getRange("H:H").format.columnWidth = 32;
daily.getRange("A:A").format.columnWidth = 15;
daily.getRange("B:D").format.columnWidth = 13;
daily.getRange("E:G").format.columnWidth = 16;
daily.getRange("H:H").format.columnWidth = 18;
stationSummary.getRange("A:A").format.columnWidth = 24;
stationSummary.getRange("B:B").format.columnWidth = 24;
stationSummary.getRange("C:F").format.columnWidth = 16;
rawDataSheet.getRange("A:A").format.columnWidth = 24;
rawDataSheet.getRange("B:C").format.columnWidth = 12;
rawDataSheet.getRange("D:D").format.columnWidth = 24;
rawDataSheet.getRange("E:E").format.columnWidth = 14;
rawDataSheet.getRange("F:F").format.columnWidth = 18;
rawDataSheet.getRange("G:G").format.columnWidth = 14;
rawDataSheet.getRange("H:N").format.columnWidth = 16;
rawDataSheet.getRange("O:O").format.columnWidth = 36;
systemRaw.getRange("A:A").format.columnWidth = 14;
systemRaw.getRange("B:B").format.columnWidth = 25;
systemRaw.getRange("C:V").format.columnWidth = 11;

await fs.mkdir(path.dirname(outputPath), { recursive: true });
await fs.mkdir(previewDir, { recursive: true });

const checks = {
  comparison: (await workbook.inspect({ kind: "table", range: "算法对照!A1:H7", include: "values,formulas", tableMaxRows: 10, tableMaxCols: 10 })).ndjson,
  daily: (await workbook.inspect({ kind: "table", range: `逐日汇总!A1:H${dailyRow - 1}`, include: "values,formulas", tableMaxRows: 30, tableMaxCols: 10 })).ndjson,
  errors: (await workbook.inspect({ kind: "match", searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A", options: { useRegex: true, maxResults: 100 }, summary: "formula errors" })).ndjson,
};
console.log(JSON.stringify(checks, null, 2));

for (const sheetName of ["算法对照", "逐日汇总", "按站汇总", "原始数据", "系统区间原始"]) {
  const preview = await workbook.render({ sheetName, autoCrop: "all", scale: 1, format: "png" });
  await fs.writeFile(`${previewDir}/${sheetName}.png`, new Uint8Array(await preview.arrayBuffer()));
}

const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(outputPath);
console.log(`OUTPUT=${outputPath}`);
