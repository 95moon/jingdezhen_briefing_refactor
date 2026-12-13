import fs from "node:fs/promises";
import { FileBlob, SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const root = "C:/Users/HASEE/Documents/Codex/2026-07-11/chatgpt-conversation-6a5202e1-78d0-83ec-bcce-2/outputs/jingdezhen_briefing_login";
const outputPath = `${root}/templates/停用模板/噪声超标日历模板_月历热力图版_2026年7月测试_累计曲线数据.xlsx`;
const previewPath = `${root}/chart_runtime/noise_calendar_builder/方案A_详细日历预览.png`;
const compactPreviewPath = `${root}/chart_runtime/noise_calendar_builder/方案B_简洁汇报预览.png`;
const auditPreviewPath = `${root}/chart_runtime/noise_calendar_builder/方案C_明细核对预览.png`;
const inputPreviewPath = `${root}/chart_runtime/noise_calendar_builder/多方案_数据输入预览.png`;
const guidePreviewPath = `${root}/chart_runtime/noise_calendar_builder/多方案_使用说明预览.png`;
const stationCalendarPreviewPath = `${root}/chart_runtime/noise_calendar_builder/站点色块日历_2026年7月预览.png`;
const stationHeatmapPreviewPath = `${root}/chart_runtime/noise_calendar_builder/日历热力图_2026年7月预览.png`;
const cumulativePreviewPath = `${root}/chart_runtime/noise_calendar_builder/累计统计_2026年7月预览.png`;
const julyRawPath = `${root}/噪声每日图表归档/2026-08-01/20260801_071842/站点日报_原始_本月截至昨日_2026-07-01至2026-07-31.xlsx`;
const mixedYearPath = `${root}/噪声每日图表归档/2026-08-01/20260801_071842/站点日报_混合口径_本年截至昨日_2026-01-01至2026-07-31.xlsx`;

const colors = {
  ink: "#1F2937",
  teal: "#145C63",
  tealLight: "#E6F4F1",
  grid: "#CBD5E1",
  green: "#DCFCE7",
  greenText: "#166534",
  red: "#FEE2E2",
  redText: "#B91C1C",
  gray: "#F3F4F6",
  grayText: "#6B7280",
  amber: "#FFF7ED",
  amberText: "#9A3412",
  blue: "#E0F2FE",
  blueText: "#075985",
};

const reportMonth = new Date(2026, 6, 1);
const inputDates = Array.from({ length: 31 }, (_, index) => new Date(2026, 6, index + 1));
const calendarHeatmapWeekCount = Math.ceil(
  (((new Date(reportMonth.getFullYear(), reportMonth.getMonth(), 1).getDay() + 6) % 7)
    + new Date(reportMonth.getFullYear(), reportMonth.getMonth() + 1, 0).getDate()) / 7,
);
const stationColors = [
  ["昌江区西郊街道", "#F6C177", "#7C2D12"],
  ["昌江区新枫街道", "#8BD3C7", "#134E4A"],
  ["昌江区高新区", "#8EC5E8", "#1E3A5F"],
  ["景兴大道", "#C4A7E7", "#4C1D95"],
  ["珠山区新厂街道", "#F4A6A6", "#7F1D1D"],
  ["珠山区里村街道", "#F8D57E", "#713F12"],
  ["珠山区新村街道", "#9FD6A2", "#14532D"],
];
const sampleByDate = new Map([
  ["2026-08-03", ["超标", 1, null, "珠山区里村街道", "日报原始/审核混合示例"]],
  ["2026-08-04", ["超标", 1, null, "珠山区里村街道", "日报原始/审核混合示例"]],
  ["2026-08-05", ["超标", 2, null, "珠山区新厂街道、珠山区里村街道", "日报原始/审核混合示例"]],
  ["2026-08-06", ["超标", 1, null, "珠山区里村街道", "日报原始/审核混合示例"]],
]);

// [BEGINNER-GUIDE] 函数 style()
// 关键输入：range、value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 基础样式、日期和明细公式 ──
function style(range, value) {
  range.format = value;
}

// [BEGINNER-GUIDE] 函数 setCalendarConditionalFormatting()
// 关键输入：sheet、row；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function setCalendarConditionalFormatting(sheet, row) {
  const range = sheet.getRange(`A${row}:G${row}`);
  range.conditionalFormats.add("containsText", {
    text: "达标",
    format: { fill: colors.green, font: { color: colors.greenText, bold: true } },
  });
  range.conditionalFormats.add("containsText", {
    text: "超标",
    format: { fill: colors.red, font: { color: colors.redText, bold: true } },
  });
  range.conditionalFormats.add("containsText", {
    text: "无数据",
    format: { fill: colors.gray, font: { color: colors.grayText } },
  });
  range.conditionalFormats.add("containsText", {
    text: "待录入",
    format: { fill: colors.amber, font: { color: colors.amberText } },
  });
}

// [BEGINNER-GUIDE] 函数 makeDateFormula()
// 关键输入：offset；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function makeDateFormula(offset) {
  const first = "DATE(YEAR($C$2),MONTH($C$2),1)";
  const monday = `${first}-WEEKDAY(${first},2)+1`;
  const candidate = `${monday}+${offset}`;
  return `=IF(MONTH(${candidate})=MONTH($C$2),${candidate},\"\")`;
}

// [BEGINNER-GUIDE] 函数 columnName()
// 关键输入：index；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function columnName(index) {
  let value = index;
  let name = "";
  while (value > 0) {
    value -= 1;
    name = String.fromCharCode(65 + (value % 26)) + name;
    value = Math.floor(value / 26);
  }
  return name;
}

// [BEGINNER-GUIDE] 函数 makeStatusFormula()
// 关键输入：dateCell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function makeStatusFormula(dateCell) {
  return `=IF(${dateCell}=\"\",\"\",IFERROR(IF(INDEX('数据输入'!$B$5:$B$35,MATCH(${dateCell},'数据输入'!$A$5:$A$35,0))=\"\",\"待录入\",INDEX('数据输入'!$B$5:$B$35,MATCH(${dateCell},'数据输入'!$A$5:$A$35,0))),\"无数据\"))`;
}

// [BEGINNER-GUIDE] 函数 makeDetailFormula()
// 关键输入：dateCell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function makeDetailFormula(dateCell) {
  const match = `MATCH(${dateCell},'数据输入'!$A$5:$A$35,0)`;
  const status = `INDEX('数据输入'!$B$5:$B$35,${match})`;
  const count = `INDEX('数据输入'!$C$5:$C$35,${match})`;
  const level = `INDEX('数据输入'!$D$5:$D$35,${match})`;
  return `=IF(${dateCell}=\"\",\"\",IFERROR(IF(OR(${status}=\"\",${status}=\"无数据\"),\"\",IF(${status}=\"达标\",\"无超标\",\"超标\"&${count}&\"站\")&IF(${level}=\"\",\"\",\" / \"&TEXT(${level},\"0.0\")&\" dB(A)\")),\"\"))`;
}

// [BEGINNER-GUIDE] 函数 buildCalendarSheet()
// 用途：根据输入数据构建 Excel、图表或中间数据结构。
// 关键输入：workbook；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 原有日历、输入表和说明 ──
function buildCalendarSheet(workbook) {
  const exceedanceCalendarSheet = workbook.worksheets.add("超标日历");
  exceedanceCalendarSheet.showGridLines = false;
  exceedanceCalendarSheet.getRange("A1:G1").merge();
  exceedanceCalendarSheet.getRange("A1").values = [["景德镇市功能区噪声超标日历"]];
  style(exceedanceCalendarSheet.getRange("A1:G1"), {
    fill: colors.teal,
    font: { name: "微软雅黑", size: 18, color: "#FFFFFF", bold: true },
    horizontalAlignment: "center",
    verticalAlignment: "center",
  });
  exceedanceCalendarSheet.getRange("A1:G1").format.rowHeight = 34;

  exceedanceCalendarSheet.getRange("A2:G2").values = [["统计月份", "2026年8月", new Date(2026, 7, 1), "统计口径", "夜间等效声级；按功能区标准判定", "", ""]];
  exceedanceCalendarSheet.getRange("A2:A2").format = { fill: colors.tealLight, font: { color: colors.teal, bold: true }, horizontalAlignment: "center" };
  exceedanceCalendarSheet.getRange("D2:D2").format = { fill: colors.tealLight, font: { color: colors.teal, bold: true }, horizontalAlignment: "center" };
  exceedanceCalendarSheet.getRange("E2:G2").merge();
  style(exceedanceCalendarSheet.getRange("B2"), { fill: colors.blue, font: { color: colors.blueText, bold: true }, horizontalAlignment: "center" });
  style(exceedanceCalendarSheet.getRange("C2"), { fill: colors.blue, font: { color: colors.blue }, horizontalAlignment: "center" });
  style(exceedanceCalendarSheet.getRange("E2:G2"), { fill: colors.blue, font: { color: colors.blueText }, horizontalAlignment: "left", wrapText: true });

  exceedanceCalendarSheet.getRange("A3:G3").merge();
  exceedanceCalendarSheet.getRange("A3").values = [["模板预览：已填入 2026 年 8 月 3—6 日示例状态；正式使用时由“数据输入”页驱动日历。"]];
  style(exceedanceCalendarSheet.getRange("A3:G3"), { fill: "#F8FAFC", font: { name: "微软雅黑", size: 10, color: colors.grayText, italic: true }, wrapText: true });
  exceedanceCalendarSheet.getRange("A3:G3").format.rowHeight = 24;

  exceedanceCalendarSheet.getRange("A4:G4").values = [["图例", "达标", "超标", "无数据", "待录入", "", ""]];
  exceedanceCalendarSheet.getRange("A4").format = { fill: colors.tealLight, font: { color: colors.teal, bold: true }, horizontalAlignment: "center" };
  exceedanceCalendarSheet.getRange("B4").format = { fill: colors.green, font: { color: colors.greenText, bold: true }, horizontalAlignment: "center" };
  exceedanceCalendarSheet.getRange("C4").format = { fill: colors.red, font: { color: colors.redText, bold: true }, horizontalAlignment: "center" };
  exceedanceCalendarSheet.getRange("D4").format = { fill: colors.gray, font: { color: colors.grayText }, horizontalAlignment: "center" };
  exceedanceCalendarSheet.getRange("E4").format = { fill: colors.amber, font: { color: colors.amberText }, horizontalAlignment: "center" };
  exceedanceCalendarSheet.getRange("F4:G4").merge();

  exceedanceCalendarSheet.getRange("A5:G5").values = [["周一", "周二", "周三", "周四", "周五", "周六", "周日"]];
  style(exceedanceCalendarSheet.getRange("A5:G5"), { fill: colors.teal, font: { color: "#FFFFFF", bold: true }, horizontalAlignment: "center", verticalAlignment: "center" });
  exceedanceCalendarSheet.getRange("A5:G5").format.rowHeight = 24;

  for (let week = 0; week < 6; week += 1) {
    const dateRow = 6 + week * 3;
    const statusRow = dateRow + 1;
    const detailRow = dateRow + 2;
    const dateFormulas = [];
    const statusFormulas = [];
    const detailFormulas = [];
    for (let day = 0; day < 7; day += 1) {
      const col = String.fromCharCode(65 + day);
      const dateCell = `${col}${dateRow}`;
      dateFormulas.push(makeDateFormula(week * 7 + day));
      statusFormulas.push(makeStatusFormula(dateCell));
      detailFormulas.push(makeDetailFormula(dateCell));
    }
    exceedanceCalendarSheet.getRange(`A${dateRow}:G${dateRow}`).formulas = [dateFormulas];
    exceedanceCalendarSheet.getRange(`A${statusRow}:G${statusRow}`).formulas = [statusFormulas];
    exceedanceCalendarSheet.getRange(`A${detailRow}:G${detailRow}`).formulas = [detailFormulas];
    exceedanceCalendarSheet.getRange(`A${dateRow}:G${dateRow}`).setNumberFormat("d");
    style(exceedanceCalendarSheet.getRange(`A${dateRow}:G${dateRow}`), { fill: "#F8FAFC", font: { color: colors.ink, bold: true, size: 12 }, horizontalAlignment: "left", verticalAlignment: "center" });
    style(exceedanceCalendarSheet.getRange(`A${statusRow}:G${statusRow}`), { font: { color: colors.ink, bold: true, size: 10 }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true });
    style(exceedanceCalendarSheet.getRange(`A${detailRow}:G${detailRow}`), { font: { color: colors.grayText, size: 9 }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true });
    exceedanceCalendarSheet.getRange(`A${dateRow}:G${detailRow}`).format.borders = { preset: "all", style: "thin", color: colors.grid };
    exceedanceCalendarSheet.getRange(`A${dateRow}:G${dateRow}`).format.rowHeight = 20;
    exceedanceCalendarSheet.getRange(`A${statusRow}:G${statusRow}`).format.rowHeight = 22;
    exceedanceCalendarSheet.getRange(`A${detailRow}:G${detailRow}`).format.rowHeight = 28;
    setCalendarConditionalFormatting(exceedanceCalendarSheet, statusRow);
  }

  exceedanceCalendarSheet.getRange("A25:F25").merge();
  exceedanceCalendarSheet.getRange("A25").values = [["本月汇总"]];
  style(exceedanceCalendarSheet.getRange("A25:F25"), { fill: colors.tealLight, font: { color: colors.teal, bold: true, size: 12 }, horizontalAlignment: "left" });
  exceedanceCalendarSheet.getRange("A26:F26").values = [["有效数据日", null, "超标天数", null, "月超标率", null]];
  exceedanceCalendarSheet.getRange("B26").formulas = [["=COUNTIF('数据输入'!$B$5:$B$35,\"达标\")+COUNTIF('数据输入'!$B$5:$B$35,\"超标\")"]];
  exceedanceCalendarSheet.getRange("D26").formulas = [["=COUNTIF('数据输入'!$B$5:$B$35,\"超标\")"]];
  exceedanceCalendarSheet.getRange("F26").formulas = [["=IFERROR(D26/B26,0)"]];
  style(exceedanceCalendarSheet.getRange("A26:F26"), { fill: "#F8FAFC", font: { color: colors.ink, size: 10 }, horizontalAlignment: "center", verticalAlignment: "center" });
  style(exceedanceCalendarSheet.getRange("B26"), { font: { color: colors.teal, bold: true, size: 14 }, horizontalAlignment: "center" });
  style(exceedanceCalendarSheet.getRange("D26"), { font: { color: colors.teal, bold: true, size: 14 }, horizontalAlignment: "center" });
  style(exceedanceCalendarSheet.getRange("F26"), { font: { color: colors.redText, bold: true, size: 14 }, horizontalAlignment: "center" });
  exceedanceCalendarSheet.getRange("F26").setNumberFormat("0.0%");
  exceedanceCalendarSheet.getRange("A28:G29").merge();
  exceedanceCalendarSheet.getRange("A28").values = [["判定说明：夜间等效声级超过对应功能区限值的站点计为“不达标”；当日只要有一个站点不达标，日历标为“超标”。无数据不计入月超标率。"]];
  style(exceedanceCalendarSheet.getRange("A28:G29"), { fill: "#F8FAFC", font: { color: colors.grayText, size: 9 }, wrapText: true, verticalAlignment: "center" });

  exceedanceCalendarSheet.getRange("A:G").format.columnWidth = 16;
  exceedanceCalendarSheet.getRange("A:A").format.columnWidth = 17;
  exceedanceCalendarSheet.getRange("B:G").format.columnWidth = 18;
  exceedanceCalendarSheet.freezePanes.freezeRows(5);
  return exceedanceCalendarSheet;
}

// [BEGINNER-GUIDE] 函数 buildInputSheet()
// 用途：根据输入数据构建 Excel、图表或中间数据结构。
// 关键输入：workbook；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function buildInputSheet(workbook) {
  const sheet = workbook.worksheets.add("数据输入");
  sheet.showGridLines = false;
  sheet.getRange("A1:F1").merge();
  sheet.getRange("A1").values = [["噪声超标日历数据输入"]];
  style(sheet.getRange("A1:F1"), { fill: colors.teal, font: { name: "微软雅黑", size: 16, color: "#FFFFFF", bold: true }, horizontalAlignment: "center", verticalAlignment: "center" });
  sheet.getRange("A1:F1").format.rowHeight = 30;
  sheet.getRange("A2:F2").merge();
  sheet.getRange("A2").values = [["可替换以下示例；程序接入后只需写入本表，日历页会自动更新。日期、状态和站点数是必填的核心字段。"]];
  style(sheet.getRange("A2:F2"), { fill: colors.amber, font: { color: colors.amberText, size: 10 }, wrapText: true });
  sheet.getRange("A2:F2").format.rowHeight = 26;
  sheet.getRange("A4:F4").values = [["日期", "当日状态", "超标站点数", "最高夜间等效声级", "超标站点", "数据来源/备注"]];
  style(sheet.getRange("A4:F4"), { fill: colors.tealLight, font: { color: colors.teal, bold: true }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true });
  sheet.getRange("A4:F4").format.rowHeight = 30;

  const rows = inputDates.map((date) => {
    const iso = `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`;
    const sample = sampleByDate.get(iso) || [null, null, null, null, ""];
    return [date, sample[0], sample[1], sample[2], sample[3], sample[4]];
  });
  sheet.getRange("A5:F35").values = rows;
  sheet.getRange("A5:A35").setNumberFormat("yyyy-mm-dd");
  sheet.getRange("C5:C35").setNumberFormat("0");
  sheet.getRange("D5:D35").setNumberFormat("0.0");
  style(sheet.getRange("A5:F35"), { fill: "#FFFBEB", font: { color: colors.ink, size: 10 }, verticalAlignment: "center", wrapText: true });
  style(sheet.getRange("A5:A35"), { horizontalAlignment: "center" });
  style(sheet.getRange("B5:D35"), { horizontalAlignment: "center" });
  sheet.getRange("A4:F35").format.borders = { preset: "all", style: "thin", color: colors.grid };
  sheet.getRange("B5:B35").dataValidation = { rule: { type: "list", values: ["达标", "超标", "无数据"] } };
  sheet.getRange("B5:B35").conditionalFormats.add("containsText", { text: "达标", format: { fill: colors.green, font: { color: colors.greenText, bold: true } } });
  sheet.getRange("B5:B35").conditionalFormats.add("containsText", { text: "超标", format: { fill: colors.red, font: { color: colors.redText, bold: true } } });
  sheet.getRange("B5:B35").conditionalFormats.add("containsText", { text: "无数据", format: { fill: colors.gray, font: { color: colors.grayText } } });
  sheet.getRange("A:F").format.columnWidth = 18;
  sheet.getRange("E:E").format.columnWidth = 30;
  sheet.getRange("F:F").format.columnWidth = 28;
  sheet.freezePanes.freezeRows(4);
  return sheet;
}

// [BEGINNER-GUIDE] 函数 buildGuideSheet()
// 用途：根据输入数据构建 Excel、图表或中间数据结构。
// 关键输入：workbook；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function buildGuideSheet(workbook) {
  const sheet = workbook.worksheets.add("使用说明");
  sheet.showGridLines = false;
  sheet.getRange("A1:F1").merge();
  sheet.getRange("A1").values = [["噪声超标日历模板说明"]];
  style(sheet.getRange("A1:F1"), { fill: colors.teal, font: { name: "微软雅黑", size: 16, color: "#FFFFFF", bold: true }, horizontalAlignment: "center", verticalAlignment: "center" });
  sheet.getRange("A1:F1").format.rowHeight = 30;
  sheet.getRange("A3:B8").values = [
    ["项目", "说明"],
    ["日历标红", "当日有至少一个功能区站点夜间不达标"],
    ["超标站点数", "当天夜间不达标的站点数量"],
    ["最高夜间等效声级", "当天有效站点中的最高夜间等效声级，单位 dB(A)"],
    ["无数据", "当天没有可用站点数据，不计入月超标率"],
    ["数据口径", "默认沿用噪声日报：最近两日原始，更早日期审核；正式接入时按项目统一口径调整"],
  ];
  style(sheet.getRange("A3:B3"), { fill: colors.tealLight, font: { color: colors.teal, bold: true }, horizontalAlignment: "center" });
  style(sheet.getRange("A4:B8"), { fill: "#F8FAFC", font: { color: colors.ink, size: 10 }, wrapText: true, verticalAlignment: "center" });
  sheet.getRange("A3:B8").format.borders = { preset: "all", style: "thin", color: colors.grid };
  sheet.getRange("A:A").format.columnWidth = 24;
  sheet.getRange("B:B").format.columnWidth = 72;
  sheet.getRange("A3:B8").format.rowHeight = 28;
  sheet.getRange("A8:B8").format.rowHeight = 42;
  return sheet;
}

// [BEGINNER-GUIDE] 函数 loadJulySampleData()
// 用途：从文件或运行环境读取已有数据。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 样例及累计数据 ──
async function loadJulySampleData() {
  const rawWorkbook = await SpreadsheetFile.importXlsx(await FileBlob.load(julyRawPath));
  const rawSheet = rawWorkbook.worksheets.getItemAt(0);
  const rawRows = rawSheet.getRange("A2:J193").values;
  const grouped = new Map();

  for (const row of rawRows) {
    const date = String(row[5] || "").slice(0, 10);
    if (!date.startsWith("2026-07-")) continue;
    if (!grouped.has(date)) grouped.set(date, { valid: 0, failed: [], maxNight: null });
    const item = grouped.get(date);
    const nightStatus = String(row[9] || "").trim();
    const nightLevel = Number.parseFloat(row[8]);
    if (nightStatus === "达标" || nightStatus === "不达标") item.valid += 1;
    if (Number.isFinite(nightLevel)) item.maxNight = item.maxNight === null ? nightLevel : Math.max(item.maxNight, nightLevel);
    if (nightStatus === "不达标") item.failed.push(String(row[2] || "").trim());
  }

  const result = new Map();
  for (const [date, item] of grouped) {
    const failedSites = [...new Set(item.failed.filter(Boolean))];
    result.set(date, [
      item.valid,
      failedSites.length,
      item.maxNight,
      failedSites.join("、"),
      "",
      "2026年7月原始站点日报",
    ]);
  }
  for (const date of inputDates) {
    const key = isoDateValue(date);
    if (!result.has(key)) {
      result.set(key, [0, 0, null, "", "", "2026年7月原始站点日报未返回该日记录"]);
    }
  }
  return result;
}

// [BEGINNER-GUIDE] 函数 loadCumulativeData()
// 用途：从文件或运行环境读取已有数据。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
async function loadCumulativeData() {
  const rawWorkbook = await SpreadsheetFile.importXlsx(await FileBlob.load(mixedYearPath));
  const rawSheet = rawWorkbook.worksheets.getItemAt(0);
  const rawRows = rawSheet.getUsedRange().values;
  const grouped = new Map();
  for (const row of rawRows) {
    const date = String(row[5] || "").slice(0, 10);
    if (!date.startsWith("2026-") || date > "2026-07-31") continue;
    if (!grouped.has(date)) grouped.set(date, { valid: 0, failed: 0 });
    const status = String(row[9] || "").trim();
    if (status === "达标" || status === "不达标") grouped.get(date).valid += 1;
    if (status === "不达标") grouped.get(date).failed += 1;
  }
  const dates = [];
  const cursor = new Date(2026, 0, 1);
  const cutoff = new Date(2026, 6, 31);
  while (cursor <= cutoff) {
    const key = isoDateValue(cursor);
    const item = grouped.get(key) || { valid: 0, failed: 0 };
    dates.push({ date: new Date(cursor), valid: item.valid, failed: item.failed });
    cursor.setDate(cursor.getDate() + 1);
  }
  return dates;
}

const sampleV2 = await loadJulySampleData();
const cumulativeV2 = await loadCumulativeData();
const cumulativeLastRow = 4 + cumulativeV2.length;

// [BEGINNER-GUIDE] 函数 isoDateValue()
// 关键输入：date；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function isoDateValue(date) {
  return `${date.getFullYear()}-${String(date.getMonth() + 1).padStart(2, "0")}-${String(date.getDate()).padStart(2, "0")}`;
}

// [BEGINNER-GUIDE] 函数 inputMatch()
// 关键输入：dateCell、column；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 新版站点、声源和达标率公式 ──
function inputMatch(dateCell, column) {
  return `INDEX('数据输入'!$${column}$5:$${column}$35,MATCH(${dateCell},'数据输入'!$A$5:$A$35,0))`;
}

// [BEGINNER-GUIDE] 函数 statusV2()
// 关键输入：dateCell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function statusV2(dateCell) {
  return `=IF(${dateCell}=\"\",\"\",IFERROR(${inputMatch(dateCell, "E")},\"无数据\"))`;
}

// [BEGINNER-GUIDE] 函数 rateV2()
// 关键输入：dateCell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function rateV2(dateCell) {
  const status = inputMatch(dateCell, "E");
  const rate = inputMatch(dateCell, "D");
  return `=IF(${dateCell}=\"\",\"\",IFERROR(IF(OR(${status}=\"待录入\",${status}=\"无数据\"),\"\",TEXT(${rate},\"0.0%\")),\"\"))`;
}

// [BEGINNER-GUIDE] 函数 rateNumberV2()
// 关键输入：dateCell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function rateNumberV2(dateCell) {
  return `=IF(${dateCell}=\"\",\"\",IFERROR(${inputMatch(dateCell, "D")},\"\"))`;
}

// [BEGINNER-GUIDE] 函数 detailV2()
// 关键输入：dateCell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function detailV2(dateCell) {
  const count = inputMatch(dateCell, "C");
  const names = inputMatch(dateCell, "G");
  const status = inputMatch(dateCell, "E");
  return `=IF(${dateCell}=\"\",\"\",IFERROR(IF(${status}=\"待录入\",\"\",IF(${count}=0,\"无超标\",\"超标\"&${count}&\"站\"&IF(${names}=\"\",\"\",\"：\"&${names}))),\"\"))`;
}

// [BEGINNER-GUIDE] 函数 countDetailV2()
// 关键输入：dateCell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function countDetailV2(dateCell) {
  const count = inputMatch(dateCell, "C");
  const status = inputMatch(dateCell, "E");
  return `=IF(${dateCell}=\"\",\"\",IFERROR(IF(${status}=\"待录入\",\"\",IF(${count}=0,\"无超标\",\"超标\"&${count}&\"站\")),\"\"))`;
}

// [BEGINNER-GUIDE] 函数 sourceV2()
// 关键输入：dateCell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function sourceV2(dateCell) {
  const count = inputMatch(dateCell, "C");
  const source = inputMatch(dateCell, "H");
  const status = inputMatch(dateCell, "E");
  return `=IF(${dateCell}=\"\",\"\",IFERROR(IF(${status}=\"待录入\",\"\",IF(${count}=0,\"主要噪声源：—\",IF(${source}=\"\",\"主要噪声源：未返回\",\"主要噪声源：\"&${source}))),\"\"))`;
}

// [BEGINNER-GUIDE] 函数 countOnlyV2()
// 关键输入：dateCell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function countOnlyV2(dateCell) {
  const count = inputMatch(dateCell, "C");
  const status = inputMatch(dateCell, "E");
  return `=IF(${dateCell}=\"\",\"\",IFERROR(IF(${status}=\"待录入\",\"\",IF(${status}=\"无数据\",\"—\",${count})),\"\"))`;
}

// [BEGINNER-GUIDE] 函数 namesOnlyV2()
// 关键输入：dateCell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function namesOnlyV2(dateCell) {
  const count = inputMatch(dateCell, "C");
  const names = inputMatch(dateCell, "G");
  const status = inputMatch(dateCell, "E");
  return `=IF(${dateCell}=\"\",\"\",IFERROR(IF(${status}=\"待录入\",\"\",IF(${status}=\"无数据\",\"无数据\",IF(${count}=0,\"—\",IF(${names}=\"\",\"未返回\",${names})))),\"\"))`;
}

// [BEGINNER-GUIDE] 函数 sourceOnlyV2()
// 关键输入：dateCell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function sourceOnlyV2(dateCell) {
  const count = inputMatch(dateCell, "C");
  const source = inputMatch(dateCell, "H");
  const status = inputMatch(dateCell, "E");
  return `=IF(${dateCell}=\"\",\"\",IFERROR(IF(${status}=\"待录入\",\"\",IF(${status}=\"无数据\",\"无数据\",IF(${count}=0,\"—\",IF(${source}=\"\",\"未返回\",${source})))),\"\"))`;
}

// [BEGINNER-GUIDE] 函数 statusRateV2()
// 关键输入：dateCell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function statusRateV2(dateCell) {
  const status = inputMatch(dateCell, "E");
  const rate = inputMatch(dateCell, "D");
  return `=IF(${dateCell}=\"\",\"\",IFERROR(${status}&IF(${rate}=\"\",\"\",\"  \"&TEXT(${rate},\"0.0%\")),\"无数据\"))`;
}

// [BEGINNER-GUIDE] 函数 countRateLabelV2()
// 关键输入：dateCell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function countRateLabelV2(dateCell) {
  const count = inputMatch(dateCell, "C");
  const rate = inputMatch(dateCell, "D");
  const status = inputMatch(dateCell, "E");
  return `=IF(${dateCell}=\"\",\"\",IFERROR(IF(${status}=\"待录入\",\"待录入\",IF(${status}=\"无数据\",\"无数据\",\"超标站点数量：\"&${count}&\"｜达标率：\"&TEXT(${rate},\"0.0%\"))),\"无数据\"))`;
}

// [BEGINNER-GUIDE] 函数 namesLabelV2()
// 关键输入：dateCell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function namesLabelV2(dateCell) {
  const count = inputMatch(dateCell, "C");
  const names = inputMatch(dateCell, "G");
  const status = inputMatch(dateCell, "E");
  return `=IF(${dateCell}=\"\",\"\",IFERROR(IF(${status}=\"待录入\",\"\",IF(${status}=\"无数据\",\"无数据\",IF(${count}=0,\"超标站点名称：—\",\"超标站点名称：\"&IF(${names}=\"\",\"未返回\",${names})))),\"无数据\"))`;
}

// [BEGINNER-GUIDE] 函数 weekRateV2()
// 关键输入：week；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function weekRateV2(week) {
  const first = "DATE(YEAR($C$2),MONTH($C$2),1)";
  const monday = `${first}-WEEKDAY(${first},2)+1`;
  const start = `(${monday}+${week * 7})`;
  const end = `(${start}+6)`;
  const valid = `SUMIFS('数据输入'!$B$5:$B$35,'数据输入'!$A$5:$A$35,\">=\"&${start},'数据输入'!$A$5:$A$35,\"<=\"&${end})`;
  const failed = `SUMIFS('数据输入'!$C$5:$C$35,'数据输入'!$A$5:$A$35,\">=\"&${start},'数据输入'!$A$5:$A$35,\"<=\"&${end})`;
  return `=IFERROR((${valid}-${failed})/${valid},\"\")`;
}

// [BEGINNER-GUIDE] 函数 monthRateV2()
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function monthRateV2() {
  return `=IFERROR((SUM('数据输入'!$B$5:$B$35)-SUM('数据输入'!$C$5:$C$35))/SUM('数据输入'!$B$5:$B$35),\"\")`;
}

// [BEGINNER-GUIDE] 函数 weekRateTextV2()
// 关键输入：week、prefix = "周达标率 "；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function weekRateTextV2(week, prefix = "周达标率 ") {
  const rate = weekRateV2(week).slice(1);
  return `=IFERROR(IF(${rate}=\"\",\"\",\"${prefix}\"&TEXT(${rate},\"0.0%\")),\"\")`;
}

// [BEGINNER-GUIDE] 函数 setStatusCFV2()
// 关键输入：sheet、address；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 新版样式、图例、明细和紧凑表 ──
function setStatusCFV2(sheet, address) {
  const range = sheet.getRange(address);
  range.conditionalFormats.add("containsText", { text: "达标", format: { fill: colors.green, font: { color: colors.greenText, bold: true } } });
  range.conditionalFormats.add("containsText", { text: "超标", format: { fill: colors.red, font: { color: colors.redText, bold: true } } });
  range.conditionalFormats.add("containsText", { text: "无数据", format: { fill: colors.gray, font: { color: colors.grayText } } });
  range.conditionalFormats.add("containsText", { text: "待录入", format: { fill: colors.amber, font: { color: colors.amberText } } });
}

// [BEGINNER-GUIDE] 函数 setHeaderV2()
// 关键输入：sheet、title、subtitle、lastCol；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function setHeaderV2(sheet, title, subtitle, lastCol) {
  sheet.showGridLines = false;
  sheet.getRange(`A1:${lastCol}1`).merge();
  sheet.getRange("A1").values = [[title]];
  style(sheet.getRange(`A1:${lastCol}1`), { fill: colors.teal, font: { name: "微软雅黑", size: 18, color: "#FFFFFF", bold: true }, horizontalAlignment: "center", verticalAlignment: "center" });
  sheet.getRange(`A1:${lastCol}1`).format.rowHeight = 34;
  sheet.getRange("A2").values = [["统计月份"]];
  sheet.getRange("B2").values = [["2026年7月"]];
  sheet.getRange("C2").values = [[reportMonth]];
  sheet.getRange("D2").values = [["统计口径"]];
  sheet.getRange(`E2:${lastCol}2`).merge();
  sheet.getRange("E2").values = [["夜间等效声级；日/周/月达标率按有效站点日加权计算"]];
  style(sheet.getRange("A2"), { fill: colors.tealLight, font: { color: colors.teal, bold: true }, horizontalAlignment: "center" });
  style(sheet.getRange("B2"), { fill: colors.blue, font: { color: colors.blueText, bold: true }, horizontalAlignment: "center" });
  style(sheet.getRange("C2"), { fill: colors.blue, font: { color: colors.blue }, horizontalAlignment: "center" });
  style(sheet.getRange("D2"), { fill: colors.tealLight, font: { color: colors.teal, bold: true }, horizontalAlignment: "center" });
  style(sheet.getRange(`E2:${lastCol}2`), { fill: colors.blue, font: { color: colors.blueText }, horizontalAlignment: "left", wrapText: true });
  sheet.getRange(`A3:${lastCol}3`).merge();
  sheet.getRange("A3").values = [[subtitle]];
  style(sheet.getRange(`A3:${lastCol}3`), { fill: "#F8FAFC", font: { name: "微软雅黑", size: 10, color: colors.grayText, italic: true }, wrapText: true });
  sheet.getRange(`A3:${lastCol}3`).format.rowHeight = 24;
}

// [BEGINNER-GUIDE] 函数 writeLegendV2()
// 用途：把整理后的内容写入目标位置。
// 关键输入：sheet、row、lastCol；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function writeLegendV2(sheet, row, lastCol) {
  const values = Array(lastCol.charCodeAt(0) - 64).fill("");
  values.splice(0, 5, "图例", "达标", "超标", "无数据", "待录入");
  sheet.getRange(`A${row}:${lastCol}${row}`).values = [values];
  sheet.getRange(`A${row}`).format = { fill: colors.tealLight, font: { color: colors.teal, bold: true }, horizontalAlignment: "center" };
  sheet.getRange(`B${row}`).format = { fill: colors.green, font: { color: colors.greenText, bold: true }, horizontalAlignment: "center" };
  sheet.getRange(`C${row}`).format = { fill: colors.red, font: { color: colors.redText, bold: true }, horizontalAlignment: "center" };
  sheet.getRange(`D${row}`).format = { fill: colors.gray, font: { color: colors.grayText }, horizontalAlignment: "center" };
  sheet.getRange(`E${row}`).format = { fill: colors.amber, font: { color: colors.amberText }, horizontalAlignment: "center" };
}

// [BEGINNER-GUIDE] 函数 writeMonthSummaryV2()
// 用途：把整理后的内容写入目标位置。
// 关键输入：sheet、row、lastCol；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function writeMonthSummaryV2(sheet, row, lastCol) {
  sheet.getRange(`A${row}:${lastCol}${row}`).merge();
  sheet.getRange(`A${row}`).values = [["月度汇总"]];
  style(sheet.getRange(`A${row}:${lastCol}${row}`), { fill: colors.tealLight, font: { color: colors.teal, bold: true, size: 12 }, horizontalAlignment: "left" });
  const valueRow = row + 1;
  sheet.getRange(`A${valueRow}:F${valueRow}`).values = [["有效数据日", null, "超标天数", null, "月达标率", null]];
  sheet.getRange(`B${valueRow}`).formulas = [["=COUNT('数据输入'!$D$5:$D$35)"]];
  sheet.getRange(`D${valueRow}`).formulas = [["=COUNTIF('数据输入'!$E$5:$E$35,\"超标\")"]];
  sheet.getRange(`F${valueRow}`).formulas = [[monthRateV2()]];
  style(sheet.getRange(`A${valueRow}:F${valueRow}`), { fill: "#F8FAFC", font: { color: colors.ink, size: 10 }, horizontalAlignment: "center", verticalAlignment: "center" });
  style(sheet.getRange(`B${valueRow}`), { font: { color: colors.teal, bold: true, size: 14 }, horizontalAlignment: "center" });
  style(sheet.getRange(`D${valueRow}`), { font: { color: colors.redText, bold: true, size: 14 }, horizontalAlignment: "center" });
  style(sheet.getRange(`F${valueRow}`), { font: { color: colors.greenText, bold: true, size: 14 }, horizontalAlignment: "center" });
  sheet.getRange(`F${valueRow}`).setNumberFormat("0.0%");
}

// [BEGINNER-GUIDE] 函数 buildDetailedV2()
// 用途：根据输入数据构建 Excel、图表或中间数据结构。
// 关键输入：workbook；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function buildDetailedV2(workbook) {
  const sheet = workbook.worksheets.add("方案A_详细日历");
  setHeaderV2(sheet, "景德镇市功能区噪声超标日历｜详细版", "每天同时展示：状态、当天达标率、超标站点个数与名称、主要噪声源；右侧显示每周达标率。", "H");
  writeLegendV2(sheet, 4, "H");
  sheet.getRange("A5:H5").values = [["周一", "周二", "周三", "周四", "周五", "周六", "周日", "周汇总"]];
  style(sheet.getRange("A5:H5"), { fill: colors.teal, font: { color: "#FFFFFF", bold: true }, horizontalAlignment: "center", verticalAlignment: "center" });
  sheet.getRange("A5:H5").format.rowHeight = 24;
  for (let week = 0; week < 6; week += 1) {
    const dateRow = 6 + week * 5;
    const statusRow = dateRow + 1;
    const rateRow = dateRow + 2;
    const detailRow = dateRow + 3;
    const sourceRow = dateRow + 4;
    const dates = [], statuses = [], rates = [], details = [], sources = [];
    for (let day = 0; day < 7; day += 1) {
      const col = String.fromCharCode(65 + day);
      const dateCell = `${col}${dateRow}`;
      dates.push(makeDateFormula(week * 7 + day));
      statuses.push(statusV2(dateCell));
      rates.push(rateV2(dateCell));
      details.push(detailV2(dateCell));
      sources.push(sourceV2(dateCell));
    }
    sheet.getRange(`A${dateRow}:G${dateRow}`).formulas = [dates];
    sheet.getRange(`A${statusRow}:G${statusRow}`).formulas = [statuses];
    sheet.getRange(`A${rateRow}:G${rateRow}`).formulas = [rates];
    sheet.getRange(`A${detailRow}:G${detailRow}`).formulas = [details];
    sheet.getRange(`A${sourceRow}:G${sourceRow}`).formulas = [sources];
    sheet.getRange(`H${dateRow}`).values = [[`第${week + 1}周`]];
    sheet.getRange(`H${statusRow}`).values = [["周达标率"]];
    sheet.getRange(`H${rateRow}`).formulas = [[weekRateTextV2(week, "")]];
    sheet.getRange(`A${dateRow}:G${dateRow}`).setNumberFormat("d");
    style(sheet.getRange(`A${dateRow}:G${dateRow}`), { fill: "#F8FAFC", font: { color: colors.ink, bold: true, size: 12 }, horizontalAlignment: "left", verticalAlignment: "center" });
    style(sheet.getRange(`A${statusRow}:G${statusRow}`), { font: { color: colors.ink, bold: true }, horizontalAlignment: "center", verticalAlignment: "center" });
    style(sheet.getRange(`A${rateRow}:G${rateRow}`), { font: { color: colors.blueText, size: 10 }, horizontalAlignment: "center", verticalAlignment: "center" });
    style(sheet.getRange(`A${detailRow}:G${detailRow}`), { font: { color: colors.ink, size: 9 }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true });
    style(sheet.getRange(`A${sourceRow}:G${sourceRow}`), { font: { color: colors.grayText, size: 9 }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true });
    style(sheet.getRange(`H${dateRow}:H${sourceRow}`), { fill: colors.blue, font: { color: colors.blueText, bold: true, size: 10 }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true });
    sheet.getRange(`A${dateRow}:H${sourceRow}`).format.borders = { preset: "all", style: "thin", color: colors.grid };
    sheet.getRange(`A${dateRow}:G${dateRow}`).format.rowHeight = 20;
    sheet.getRange(`A${statusRow}:G${statusRow}`).format.rowHeight = 22;
    sheet.getRange(`A${rateRow}:G${rateRow}`).format.rowHeight = 20;
    sheet.getRange(`A${detailRow}:G${detailRow}`).format.rowHeight = 42;
    sheet.getRange(`A${sourceRow}:G${sourceRow}`).format.rowHeight = 30;
    setStatusCFV2(sheet, `A${statusRow}:G${statusRow}`);
  }
  writeMonthSummaryV2(sheet, 37, "H");
  sheet.getRange("A40:H41").merge();
  sheet.getRange("A40").values = [["计算口径：当天达标率=(有效站点数-超标站点数)/有效站点数；周/月达标率=所有有效站点日中达标的站点日数/有效站点日总数。主要噪声源未返回时保持“未返回”，不自动猜测。"]];
  style(sheet.getRange("A40:H41"), { fill: "#F8FAFC", font: { color: colors.grayText, size: 9 }, wrapText: true, verticalAlignment: "center" });
  sheet.getRange("A:G").format.columnWidth = 18;
  sheet.getRange("H:H").format.columnWidth = 15;
  sheet.freezePanes.freezeRows(5);
  return sheet;
}

// [BEGINNER-GUIDE] 函数 buildCompactV2()
// 用途：根据输入数据构建 Excel、图表或中间数据结构。
// 关键输入：workbook；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function buildCompactV2(workbook) {
  const sheet = workbook.worksheets.add("方案B_简洁汇报");
  setHeaderV2(sheet, "景德镇市功能区噪声超标日历｜简洁汇报版", "每天四行：日期、状态＋当天达标率、超标站点数＋名称、主要噪声源；右侧显示周达标率。", "H");
  writeLegendV2(sheet, 4, "H");
  sheet.getRange("A5:H5").values = [["周一", "周二", "周三", "周四", "周五", "周六", "周日", "周汇总"]];
  style(sheet.getRange("A5:H5"), { fill: colors.teal, font: { color: "#FFFFFF", bold: true }, horizontalAlignment: "center", verticalAlignment: "center" });
  for (let week = 0; week < 6; week += 1) {
    const dateRow = 6 + week * 4;
    const statusRow = dateRow + 1;
    const detailRow = dateRow + 2;
    const sourceRow = dateRow + 3;
    const dates = [], statuses = [], details = [], sources = [];
    for (let day = 0; day < 7; day += 1) {
      const col = String.fromCharCode(65 + day);
      const dateCell = `${col}${dateRow}`;
      dates.push(makeDateFormula(week * 7 + day));
      statuses.push(countRateLabelV2(dateCell));
      details.push(namesLabelV2(dateCell));
      sources.push(sourceV2(dateCell));
    }
    sheet.getRange(`A${dateRow}:G${dateRow}`).formulas = [dates];
    sheet.getRange(`A${statusRow}:G${statusRow}`).formulas = [statuses];
    sheet.getRange(`A${detailRow}:G${detailRow}`).formulas = [details];
    sheet.getRange(`A${sourceRow}:G${sourceRow}`).formulas = [sources];
    sheet.getRange(`H${dateRow}`).values = [[`第${week + 1}周`]];
    sheet.getRange(`H${statusRow}`).formulas = [[weekRateTextV2(week)]];
    sheet.getRange(`A${dateRow}:G${dateRow}`).setNumberFormat("d");
    style(sheet.getRange(`A${dateRow}:G${dateRow}`), { fill: "#F8FAFC", font: { color: colors.ink, bold: true, size: 12 }, horizontalAlignment: "left" });
    style(sheet.getRange(`A${statusRow}:G${statusRow}`), { font: { color: colors.ink, bold: true, size: 10 }, horizontalAlignment: "center", verticalAlignment: "center" });
    style(sheet.getRange(`A${detailRow}:G${detailRow}`), { font: { color: colors.ink, size: 9 }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true });
    style(sheet.getRange(`A${sourceRow}:G${sourceRow}`), { font: { color: colors.grayText, size: 9 }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true });
    style(sheet.getRange(`H${dateRow}:H${sourceRow}`), { fill: colors.blue, font: { color: colors.blueText, bold: true, size: 10 }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true });
    sheet.getRange(`A${dateRow}:H${sourceRow}`).format.borders = { preset: "all", style: "thin", color: colors.grid };
    sheet.getRange(`A${dateRow}:G${dateRow}`).format.rowHeight = 20;
    sheet.getRange(`A${statusRow}:G${statusRow}`).format.rowHeight = 34;
    sheet.getRange(`A${detailRow}:G${detailRow}`).format.rowHeight = 38;
    sheet.getRange(`A${sourceRow}:G${sourceRow}`).format.rowHeight = 28;
    setStatusCFV2(sheet, `A${statusRow}:G${statusRow}`);
  }
  writeMonthSummaryV2(sheet, 31, "H");
  sheet.getRange("A34:H35").merge();
  sheet.getRange("A34").values = [["四行含义：第1行日期；第2行状态和当天达标率；第3行超标站点数及名称；第4行主要噪声源。声源平台未返回时显示“未返回”，不会自动推测。"]];
  style(sheet.getRange("A34:H35"), { fill: "#F8FAFC", font: { color: colors.grayText, size: 9 }, wrapText: true, verticalAlignment: "center" });
  sheet.getRange("A:G").format.columnWidth = 26;
  sheet.getRange("H:H").format.columnWidth = 15;
  sheet.freezePanes.freezeRows(5);
  return sheet;
}

// [BEGINNER-GUIDE] 函数 buildStationColorCalendarV2()
// 用途：根据输入数据构建 Excel、图表或中间数据结构。
// 关键输入：workbook；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function buildStationColorCalendarV2(workbook) {
  const sheet = workbook.worksheets.add("站点色块日历");
  setHeaderV2(
    sheet,
    "景德镇市功能区噪声超标日历｜站点色块版",
    "按参考模板展示超标站点数、超标站点和噪声源；多站点拆分色块请查看“站点热力图”。",
    "I",
  );
  sheet.getRange("A4:I4").values = [["站点颜色", "西郊街道", "新枫街道", "高新区", "景兴大道", "新厂街道", "里村街道", "新村街道", ""]];
  style(sheet.getRange("A4"), { fill: colors.tealLight, font: { color: colors.teal, bold: true }, horizontalAlignment: "center" });
  stationColors.forEach(([, fill, font], index) => {
    style(sheet.getRange(`${String.fromCharCode(66 + index)}4`), { fill, font: { color: font, bold: true }, horizontalAlignment: "center" });
  });
  sheet.getRange("A5:I5").values = [["", "周一", "周二", "周三", "周四", "周五", "周六", "周日", "周汇总"]];
  style(sheet.getRange("A5:I5"), { fill: colors.teal, font: { color: "#FFFFFF", bold: true }, horizontalAlignment: "center", verticalAlignment: "center" });

  for (let week = 0; week < 6; week += 1) {
    const dateRow = 6 + week * 4;
    const countRow = dateRow + 1;
    const stationRow = dateRow + 2;
    const sourceRow = dateRow + 3;
    const dates = [], counts = [], names = [], sources = [];
    for (let day = 0; day < 7; day += 1) {
      const col = String.fromCharCode(66 + day);
      const dateCell = `${col}${dateRow}`;
      dates.push(makeDateFormula(week * 7 + day));
      counts.push(countOnlyV2(dateCell));
      names.push(namesOnlyV2(dateCell));
      sources.push(sourceOnlyV2(dateCell));
    }
    sheet.getRange(`B${dateRow}:H${dateRow}`).formulas = [dates];
    sheet.getRange(`B${countRow}:H${countRow}`).formulas = [counts];
    sheet.getRange(`B${stationRow}:H${stationRow}`).formulas = [names];
    sheet.getRange(`B${sourceRow}:H${sourceRow}`).formulas = [sources];
    sheet.getRange(`A${countRow}:A${sourceRow}`).values = [["超标站点数"], ["超标站点"], ["噪声源"]];
    sheet.getRange(`I${dateRow}`).values = [[`第${week + 1}周`]];
    sheet.getRange(`I${countRow}`).formulas = [[weekRateTextV2(week)]];
    sheet.getRange(`B${dateRow}:H${dateRow}`).setNumberFormat("d");

    style(sheet.getRange(`A${countRow}:A${sourceRow}`), { fill: colors.teal, font: { color: "#FFFFFF", bold: true, size: 11 }, horizontalAlignment: "center", verticalAlignment: "center" });
    style(sheet.getRange(`B${dateRow}:H${dateRow}`), { fill: "#D1D5DB", font: { color: colors.ink, bold: true, size: 12 }, horizontalAlignment: "center", verticalAlignment: "center" });
    style(sheet.getRange(`B${countRow}:H${countRow}`), { font: { color: colors.ink, bold: true, size: 11 }, horizontalAlignment: "center", verticalAlignment: "center" });
    style(sheet.getRange(`B${stationRow}:H${stationRow}`), { font: { color: colors.ink, size: 9 }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true });
    style(sheet.getRange(`B${sourceRow}:H${sourceRow}`), { font: { color: colors.grayText, size: 9 }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true });
    style(sheet.getRange(`I${dateRow}:I${sourceRow}`), { fill: colors.blue, font: { color: colors.blueText, bold: true, size: 10 }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true });
    sheet.getRange(`A${dateRow}:I${sourceRow}`).format.borders = { preset: "all", style: "thin", color: "#475569" };
    const countRange = sheet.getRange(`B${countRow}:H${countRow}`);
    countRange.conditionalFormats.addCustom(`=AND(ISNUMBER(B${countRow}),B${countRow}=0)`, { fill: colors.green, font: { color: colors.greenText, bold: true } });
    countRange.conditionalFormats.add("cellIs", { operator: "greaterThan", formula: 0, format: { fill: colors.red, font: { color: colors.redText, bold: true } } });
    sheet.getRange(`A${dateRow}:I${dateRow}`).format.rowHeight = 23;
    sheet.getRange(`A${countRow}:I${countRow}`).format.rowHeight = 25;
    sheet.getRange(`A${stationRow}:I${stationRow}`).format.rowHeight = 48;
    sheet.getRange(`A${sourceRow}:I${sourceRow}`).format.rowHeight = 30;
  }

  writeMonthSummaryV2(sheet, 31, "I");
  sheet.getRange("A34:I35").merge();
  sheet.getRange("A34").values = [["说明：主日历保留完整站点名称；“站点热力图”把每个站点拆成独立小格并固定一种颜色，同一天多个站点超标时会同时亮色。"]];
  style(sheet.getRange("A34:I35"), { fill: "#F8FAFC", font: { color: colors.grayText, size: 9 }, wrapText: true, verticalAlignment: "center" });
  sheet.getRange("A:A").format.columnWidth = 18;
  sheet.getRange("B:H").format.columnWidth = 18;
  sheet.getRange("I:I").format.columnWidth = 15;
  sheet.freezePanes.freezeRows(5);
  return sheet;
}

// [BEGINNER-GUIDE] 函数 calendarDateExpression()
// 关键输入：offset；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 热力图公式与核查、输入及说明表。保留 V2 区分既有版本 ──
function calendarDateExpression(offset) {
  const first = "DATE(YEAR($C$2),MONTH($C$2),1)";
  return `${first}-WEEKDAY(${first},2)+1+${offset}`;
}

// [BEGINNER-GUIDE] 函数 stationBlockFormulaV2()
// 关键输入：dateCell、station、shortName、lookupDate = dateCell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function stationBlockFormulaV2(dateCell, station, shortName, lookupDate = dateCell) {
  const status = inputMatch(lookupDate, "E");
  const names = inputMatch(lookupDate, "G");
  return `=IF(${dateCell}=\"\",\"\",IFERROR(IF(OR(${status}=\"待录入\",${status}=\"无数据\"),\"\",IF(ISNUMBER(SEARCH(\"${station}\",${names})),\"${shortName}\",\"\")),\"\"))`;
}

// [BEGINNER-GUIDE] 函数 calendarCountFormulaV2()
// 关键输入：dateCell、lookupDate = dateCell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function calendarCountFormulaV2(dateCell, lookupDate = dateCell) {
  const status = inputMatch(lookupDate, "E");
  const count = inputMatch(lookupDate, "C");
  return `=IF(${dateCell}=\"\",\"\",IFERROR(IF(${status}=\"待录入\",\"待录入\",IF(${status}=\"无数据\",\"无数据\",\"超标 \"&${count}&\"站\")),\"无数据\"))`;
}

// [BEGINNER-GUIDE] 函数 calendarRateFormulaV2()
// 关键输入：dateCell、lookupDate = dateCell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function calendarRateFormulaV2(dateCell, lookupDate = dateCell) {
  const status = inputMatch(lookupDate, "E");
  const rate = inputMatch(lookupDate, "D");
  return `=IF(${dateCell}=\"\",\"\",IFERROR(IF(OR(${status}=\"待录入\",${status}=\"无数据\"),\"\",\"达标 \"&TEXT(${rate},\"0.0%\")),\"\"))`;
}

// [BEGINNER-GUIDE] 函数 calendarTotalFormulaV2()
// 关键输入：dateCell、lookupDate = dateCell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function calendarTotalFormulaV2(dateCell, lookupDate = dateCell) {
  const status = inputMatch(lookupDate, "E");
  const count = inputMatch(lookupDate, "C");
  return `=IF(${dateCell}=\"\",\"\",IFERROR(IF(OR(${status}=\"待录入\",${status}=\"无数据\"),\"\",\"合计\"&${count}),\"\"))`;
}

// [BEGINNER-GUIDE] 函数 calendarSourceFormulaV2()
// 关键输入：dateCell、lookupDate = dateCell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function calendarSourceFormulaV2(dateCell, lookupDate = dateCell) {
  const status = inputMatch(lookupDate, "E");
  const count = inputMatch(lookupDate, "C");
  const source = inputMatch(lookupDate, "H");
  return `=IF(${dateCell}=\"\",\"\",IFERROR(IF(${status}=\"待录入\",\"待录入\",IF(${status}=\"无数据\",\"无数据\",IF(${count}=0,\"噪声源：—\",IF(${source}=\"\",\"噪声源：未返回\",\"噪声源：\"&${source})))),\"\"))`;
}

// [BEGINNER-GUIDE] 函数 weekSummaryFormulaV2()
// 关键输入：week；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function weekSummaryFormulaV2(week) {
  const first = "DATE(YEAR($C$2),MONTH($C$2),1)";
  const monday = `${first}-WEEKDAY(${first},2)+1`;
  const start = `(${monday}+${week * 7})`;
  const end = `(${start}+6)`;
  const valid = `SUMIFS('数据输入'!$B$5:$B$35,'数据输入'!$A$5:$A$35,\">=\"&${start},'数据输入'!$A$5:$A$35,\"<=\"&${end})`;
  const failed = `SUMIFS('数据输入'!$C$5:$C$35,'数据输入'!$A$5:$A$35,\">=\"&${start},'数据输入'!$A$5:$A$35,\"<=\"&${end})`;
  const rate = weekRateV2(week).slice(1);
  return `=IF(${valid}=0,\"本周无有效数据\",\"第${week + 1}周  ｜  有效站点日 \"&${valid}&\"  ｜  超标站点日 \"&${failed}&\"  ｜  周达标率 \"&TEXT(${rate},\"0.0%\"))`;
}

// [BEGINNER-GUIDE] 函数 buildCalendarHeatmapV2()
// 用途：根据输入数据构建 Excel、图表或中间数据结构。
// 关键输入：workbook；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function buildCalendarHeatmapV2(workbook) {
  const sheet = workbook.worksheets.add("日历热力图");
  const weekdayNames = ["周一", "周二", "周三", "周四", "周五", "周六", "周日"];
  const stationShortNames = ["西郊", "新枫", "高新", "景兴", "新厂", "里村", "新村"];
  const weekCount = calendarHeatmapWeekCount;
  const lastCol = "AB";

  setHeaderV2(
    sheet,
    "景德镇市功能区噪声超标日历｜站点热力图（2026年7月）",
    "每一天都是独立日期块：7个小格对应7个固定颜色站点，同一天多个站点超标时会同时亮色。",
    lastCol,
  );
  sheet.getRange("E2:AB2").unmerge();
  sheet.getRange("A2:AB2").clear({ applyTo: "contents" });
  sheet.getRange("A2:B2").merge();
  sheet.getRange("D2:F2").merge();
  sheet.getRange("G2:H2").merge();
  sheet.getRange("I2:AB2").merge();
  sheet.getRange("A2").values = [["统计月份"]];
  sheet.getRange("C2").values = [[reportMonth]];
  sheet.getRange("D2").values = [["2026年7月"]];
  sheet.getRange("G2").values = [["统计口径"]];
  sheet.getRange("I2").values = [["夜间等效声级；日/周/月/累计达标率按有效站点日加权计算"]];
  style(sheet.getRange("A2:B2"), { fill: colors.tealLight, font: { color: colors.teal, bold: true }, horizontalAlignment: "center", verticalAlignment: "center" });
  style(sheet.getRange("C2"), { fill: colors.blue, font: { color: colors.blue }, horizontalAlignment: "center", verticalAlignment: "center" });
  style(sheet.getRange("D2:F2"), { fill: colors.blue, font: { color: colors.blueText, bold: true }, horizontalAlignment: "center", verticalAlignment: "center" });
  style(sheet.getRange("G2:H2"), { fill: colors.tealLight, font: { color: colors.teal, bold: true }, horizontalAlignment: "center", verticalAlignment: "center" });
  style(sheet.getRange("I2:AB2"), { fill: colors.blue, font: { color: colors.blueText }, horizontalAlignment: "left", verticalAlignment: "center" });
  sheet.getRange("A2:AB2").format.rowHeight = 22;

  stationColors.forEach(([, fill, font], day) => {
    const start = columnName(day * 4 + 1);
    const end = columnName(day * 4 + 4);
    sheet.getRange(`${start}4:${end}4`).merge();
    sheet.getRange(`${start}4`).values = [[`${stationShortNames[day]}街道`.replace("高新街道", "高新区").replace("景兴街道", "景兴大道")]];
    style(sheet.getRange(`${start}4:${end}4`), { fill, font: { color: font, bold: true, size: 10 }, horizontalAlignment: "center", verticalAlignment: "center" });
  });
  sheet.getRange("A4:AB4").format.rowHeight = 23;

  weekdayNames.forEach((weekday, day) => {
    const start = columnName(day * 4 + 1);
    const end = columnName(day * 4 + 4);
    sheet.getRange(`${start}5:${end}5`).merge();
    sheet.getRange(`${start}5`).values = [[weekday]];
    style(sheet.getRange(`${start}5:${end}5`), {
      fill: day >= 5 ? "#475569" : colors.teal,
      font: { color: "#FFFFFF", bold: true, size: 11 },
      horizontalAlignment: "center",
      verticalAlignment: "center",
    });
  });
  sheet.getRange("A5:AB5").format.rowHeight = 24;

  for (let week = 0; week < weekCount; week += 1) {
    const dateRow = 6 + week * 5;
    const metricRow = dateRow + 1;
    const stationRow1 = dateRow + 2;
    const stationRow2 = dateRow + 3;
    const summaryRow = dateRow + 4;

    for (let day = 0; day < 7; day += 1) {
      const startIndex = day * 4 + 1;
      const start = columnName(startIndex);
      const end = columnName(startIndex + 3);
      const midLeft = columnName(startIndex + 1);
      const midRight = columnName(startIndex + 2);
      const dateCell = `${start}${dateRow}`;
      const lookupDate = calendarDateExpression(week * 7 + day);

      sheet.getRange(`${start}${dateRow}:${end}${dateRow}`).merge();
      sheet.getRange(dateCell).formulas = [[`=IF(MONTH(${lookupDate})=MONTH($C$2),TEXT(${lookupDate},\"m\")&\"月\"&TEXT(${lookupDate},\"d\")&\"日\",\"\")`]];
      style(sheet.getRange(`${start}${dateRow}:${end}${dateRow}`), {
        fill: "#E2E8F0",
        font: { color: colors.ink, bold: true, size: 11 },
        horizontalAlignment: "left",
        verticalAlignment: "center",
      });

      sheet.getRange(`${start}${metricRow}:${midLeft}${metricRow}`).merge();
      sheet.getRange(`${midRight}${metricRow}:${end}${metricRow}`).merge();
      sheet.getRange(`${start}${metricRow}`).formulas = [[calendarCountFormulaV2(dateCell, lookupDate)]];
      sheet.getRange(`${midRight}${metricRow}`).formulas = [[calendarRateFormulaV2(dateCell, lookupDate)]];
      style(sheet.getRange(`${start}${metricRow}:${midLeft}${metricRow}`), { fill: "#FFFFFF", font: { color: colors.ink, bold: true, size: 9 }, horizontalAlignment: "center", verticalAlignment: "center" });
      style(sheet.getRange(`${midRight}${metricRow}:${end}${metricRow}`), { fill: colors.blue, font: { color: colors.blueText, bold: true, size: 9 }, horizontalAlignment: "center", verticalAlignment: "center" });
      sheet.getRange(`${start}${metricRow}:${midLeft}${metricRow}`).conditionalFormats.add("containsText", { text: "超标 0站", format: { fill: colors.green, font: { color: colors.greenText, bold: true } } });
      sheet.getRange(`${start}${metricRow}:${midLeft}${metricRow}`).conditionalFormats.addCustom(`=IFERROR(${inputMatch(lookupDate, "C")}>0,FALSE)`, { fill: colors.red, font: { color: colors.redText, bold: true } });
      sheet.getRange(`${start}${metricRow}:${end}${metricRow}`).conditionalFormats.add("containsText", { text: "无数据", format: { fill: colors.gray, font: { color: colors.grayText } } });

      stationColors.forEach(([station, fill, font], stationIndex) => {
        const cellCol = columnName(startIndex + (stationIndex % 4));
        const cellRow = stationIndex < 4 ? stationRow1 : stationRow2;
        const cell = sheet.getRange(`${cellCol}${cellRow}`);
        cell.formulas = [[stationBlockFormulaV2(dateCell, station, stationShortNames[stationIndex], lookupDate)]];
        style(cell, { fill: "#F8FAFC", font: { color: colors.grayText, size: 8, bold: true }, horizontalAlignment: "center", verticalAlignment: "center" });
        cell.conditionalFormats.add("containsText", { text: stationShortNames[stationIndex], format: { fill, font: { color: font, bold: true } } });
      });
      const totalCell = sheet.getRange(`${end}${stationRow2}`);
      totalCell.formulas = [[calendarTotalFormulaV2(dateCell, lookupDate)]];
      style(totalCell, { fill: colors.tealLight, font: { color: colors.teal, bold: true, size: 8 }, horizontalAlignment: "center", verticalAlignment: "center" });

      const dayBlock = sheet.getRange(`${start}${dateRow}:${end}${stationRow2}`);
      dayBlock.format.borders = { preset: "all", style: "thin", color: colors.grid };
      dayBlock.conditionalFormats.addCustom(`=${dateCell}=\"\"`, { fill: "#F1F5F9", font: { color: "#94A3B8" } });
    }

    sheet.getRange(`A${summaryRow}:AB${summaryRow}`).merge();
    sheet.getRange(`A${summaryRow}`).formulas = [[weekSummaryFormulaV2(week)]];
    style(sheet.getRange(`A${summaryRow}:AB${summaryRow}`), { fill: colors.tealLight, font: { color: colors.teal, bold: true, size: 10 }, horizontalAlignment: "center", verticalAlignment: "center" });
    sheet.getRange(`A${summaryRow}:AB${summaryRow}`).format.borders = { preset: "outside", style: "thin", color: colors.grid };

    sheet.getRange(`A${dateRow}:AB${dateRow}`).format.rowHeight = 22;
    sheet.getRange(`A${metricRow}:AB${metricRow}`).format.rowHeight = 23;
    sheet.getRange(`A${stationRow1}:AB${stationRow2}`).format.rowHeight = 24;
    sheet.getRange(`A${summaryRow}:AB${summaryRow}`).format.rowHeight = 22;
  }

  const monthSummaryRow = 6 + weekCount * 5 + 1;
  sheet.getRange(`A${monthSummaryRow}:AB${monthSummaryRow}`).merge();
  sheet.getRange(`A${monthSummaryRow}`).values = [["达标率汇总"]];
  style(sheet.getRange(`A${monthSummaryRow}:AB${monthSummaryRow}`), { fill: colors.teal, font: { color: "#FFFFFF", bold: true, size: 11 }, horizontalAlignment: "left", verticalAlignment: "center" });

  const monthMetricRow = monthSummaryRow + 1;
  sheet.getRange(`A${monthMetricRow}:G${monthMetricRow}`).merge();
  sheet.getRange(`H${monthMetricRow}:N${monthMetricRow}`).merge();
  sheet.getRange(`O${monthMetricRow}:U${monthMetricRow}`).merge();
  sheet.getRange(`V${monthMetricRow}:AB${monthMetricRow}`).merge();
  sheet.getRange(`A${monthMetricRow}`).formulas = [[`=\"本月有效站点日  \"&SUM('数据输入'!$B$5:$B$35)`]];
  sheet.getRange(`H${monthMetricRow}`).formulas = [[`=\"本月超标站点日  \"&SUM('数据输入'!$C$5:$C$35)`]];
  sheet.getRange(`O${monthMetricRow}`).formulas = [[`=\"本月达标率  \"&TEXT(${monthRateV2().slice(1)},\"0.0%\")`]];
  sheet.getRange(`V${monthMetricRow}`).formulas = [[`=\"年累计达标率  \"&TEXT('累计统计'!$I$9,\"0.0%\")`]];
  style(sheet.getRange(`A${monthMetricRow}:G${monthMetricRow}`), { fill: colors.blue, font: { color: colors.blueText, bold: true, size: 11 }, horizontalAlignment: "center", verticalAlignment: "center" });
  style(sheet.getRange(`H${monthMetricRow}:N${monthMetricRow}`), { fill: colors.red, font: { color: colors.redText, bold: true, size: 11 }, horizontalAlignment: "center", verticalAlignment: "center" });
  style(sheet.getRange(`O${monthMetricRow}:U${monthMetricRow}`), { fill: colors.green, font: { color: colors.greenText, bold: true, size: 11 }, horizontalAlignment: "center", verticalAlignment: "center" });
  style(sheet.getRange(`V${monthMetricRow}:AB${monthMetricRow}`), { fill: colors.amber, font: { color: colors.amberText, bold: true, size: 11 }, horizontalAlignment: "center", verticalAlignment: "center" });
  sheet.getRange(`A${monthMetricRow}:AB${monthMetricRow}`).format.borders = { preset: "all", style: "thin", color: colors.grid };
  sheet.getRange(`A${monthMetricRow}:AB${monthMetricRow}`).format.rowHeight = 30;

  const noteRow = monthSummaryRow + 3;
  sheet.getRange(`A${noteRow}:AB${noteRow + 1}`).merge();
  sheet.getRange(`A${noteRow}`).values = [["口径：每天显示超标站点数；周/月达标率按当期有效站点日加权计算。年累计达标率读取噪声日报的本年混合口径站点日报（更早审核＋最近日期原始）；无数据不计入分母。新增一天的影响取决于该日达标率与当前累计率的高低，详见“累计统计”。"]];
  style(sheet.getRange(`A${noteRow}:AB${noteRow + 1}`), { fill: "#F8FAFC", font: { color: colors.grayText, size: 9 }, wrapText: true, verticalAlignment: "center" });

  sheet.getRange("A:AB").format.columnWidth = 5.2;
  sheet.freezePanes.freezeRows(5);
  return sheet;
}

// [BEGINNER-GUIDE] 函数 buildAuditV2()
// 用途：根据输入数据构建 Excel、图表或中间数据结构。
// 关键输入：workbook；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function buildAuditV2(workbook) {
  const sheet = workbook.worksheets.add("方案C_明细核对");
  setHeaderV2(sheet, "景德镇市功能区噪声超标日历｜明细核对版", "上方看日历趋势，下方逐日核对有效站点数、超标站点、达标率和主要噪声源；右侧列出周/月加权达标率。", "K");
  writeLegendV2(sheet, 4, "K");
  sheet.getRange("A5:H5").values = [["周一", "周二", "周三", "周四", "周五", "周六", "周日", "周汇总"]];
  style(sheet.getRange("A5:H5"), { fill: colors.teal, font: { color: "#FFFFFF", bold: true }, horizontalAlignment: "center" });
  for (let week = 0; week < 6; week += 1) {
    const dateRow = 6 + week * 3;
    const statusRow = dateRow + 1;
    const detailRow = dateRow + 2;
    const dates = [], statuses = [], details = [];
    for (let day = 0; day < 7; day += 1) {
      const col = String.fromCharCode(65 + day);
      const dateCell = `${col}${dateRow}`;
      dates.push(makeDateFormula(week * 7 + day));
      statuses.push(statusRateV2(dateCell));
      details.push(countDetailV2(dateCell));
    }
    sheet.getRange(`A${dateRow}:G${dateRow}`).formulas = [dates];
    sheet.getRange(`A${statusRow}:G${statusRow}`).formulas = [statuses];
    sheet.getRange(`A${detailRow}:G${detailRow}`).formulas = [details];
    sheet.getRange(`H${dateRow}`).values = [[`第${week + 1}周`]];
    sheet.getRange(`H${statusRow}`).formulas = [[weekRateTextV2(week)]];
    sheet.getRange(`A${dateRow}:G${dateRow}`).setNumberFormat("d");
    style(sheet.getRange(`A${dateRow}:G${dateRow}`), { fill: "#F8FAFC", font: { color: colors.ink, bold: true, size: 12 }, horizontalAlignment: "left" });
    style(sheet.getRange(`A${statusRow}:G${statusRow}`), { font: { color: colors.ink, bold: true, size: 10 }, horizontalAlignment: "center" });
    style(sheet.getRange(`A${detailRow}:G${detailRow}`), { font: { color: colors.grayText, size: 9 }, horizontalAlignment: "center", wrapText: true });
    style(sheet.getRange(`H${dateRow}:H${detailRow}`), { fill: colors.blue, font: { color: colors.blueText, bold: true, size: 10 }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true });
    sheet.getRange(`A${dateRow}:H${detailRow}`).format.borders = { preset: "all", style: "thin", color: colors.grid };
    sheet.getRange(`A${dateRow}:G${dateRow}`).format.rowHeight = 20;
    sheet.getRange(`A${statusRow}:G${statusRow}`).format.rowHeight = 24;
    sheet.getRange(`A${detailRow}:G${detailRow}`).format.rowHeight = 30;
    setStatusCFV2(sheet, `A${statusRow}:G${statusRow}`);
  }

  sheet.getRange("A26:H26").merge();
  sheet.getRange("A26").values = [["逐日核对明细"]];
  style(sheet.getRange("A26:H26"), { fill: colors.tealLight, font: { color: colors.teal, bold: true, size: 12 }, horizontalAlignment: "left" });
  sheet.getRange("A27:H27").values = [["日期", "状态", "有效站点数", "超标站点数", "当天达标率", "超标站点名称", "主要噪声源", "数据来源/备注"]];
  style(sheet.getRange("A27:H27"), { fill: colors.tealLight, font: { color: colors.teal, bold: true }, horizontalAlignment: "center", wrapText: true });
  const rowFormulas = [];
  for (let i = 0; i < 31; i += 1) {
    const sourceRow = 5 + i;
    rowFormulas.push([
      `='数据输入'!A${sourceRow}`,
      `='数据输入'!E${sourceRow}`,
      `=IF('数据输入'!B${sourceRow}=\"\",\"\",'数据输入'!B${sourceRow})`,
      `=IF('数据输入'!C${sourceRow}=\"\",\"\",'数据输入'!C${sourceRow})`,
      `=IF('数据输入'!D${sourceRow}=\"\",\"\",'数据输入'!D${sourceRow})`,
      `=IF('数据输入'!G${sourceRow}=\"\",\"\",'数据输入'!G${sourceRow})`,
      `=IF('数据输入'!H${sourceRow}=\"\",\"\",'数据输入'!H${sourceRow})`,
      `=IF('数据输入'!I${sourceRow}=\"\",\"\",'数据输入'!I${sourceRow})`,
    ]);
  }
  sheet.getRange("A28:H58").formulas = rowFormulas;
  sheet.getRange("A28:A58").setNumberFormat("yyyy-mm-dd");
  sheet.getRange("E28:E58").setNumberFormat("0.0%");
  style(sheet.getRange("A28:H58"), { fill: "#FFFBEB", font: { color: colors.ink, size: 9 }, verticalAlignment: "center", wrapText: true });
  sheet.getRange("A27:H58").format.borders = { preset: "all", style: "thin", color: colors.grid };
  setStatusCFV2(sheet, "B28:B58");
  sheet.getRange("J26:K26").merge();
  sheet.getRange("J26").values = [["周/月汇总"]];
  style(sheet.getRange("J26:K26"), { fill: colors.tealLight, font: { color: colors.teal, bold: true, size: 12 }, horizontalAlignment: "center" });
  sheet.getRange("J27:K27").values = [["统计周期", "达标率"]];
  style(sheet.getRange("J27:K27"), { fill: colors.tealLight, font: { color: colors.teal, bold: true }, horizontalAlignment: "center" });
  const periodRows = [];
  for (let week = 0; week < 6; week += 1) periodRows.push([`第${week + 1}周`, null]);
  periodRows.push(["本月", null]);
  sheet.getRange("J28:K34").values = periodRows;
  for (let week = 0; week < 6; week += 1) sheet.getRange(`K${28 + week}`).formulas = [[weekRateV2(week)]];
  sheet.getRange("K34").formulas = [[monthRateV2()]];
  sheet.getRange("K28:K34").setNumberFormat("0.0%");
  style(sheet.getRange("J28:K34"), { fill: "#F8FAFC", font: { color: colors.ink, size: 10 }, horizontalAlignment: "center" });
  sheet.getRange("J27:K34").format.borders = { preset: "all", style: "thin", color: colors.grid };
  sheet.getRange("A:A").format.columnWidth = 14;
  sheet.getRange("B:E").format.columnWidth = 13;
  sheet.getRange("F:F").format.columnWidth = 30;
  sheet.getRange("G:H").format.columnWidth = 25;
  sheet.getRange("J:J").format.columnWidth = 14;
  sheet.getRange("K:K").format.columnWidth = 14;
  sheet.freezePanes.freezeRows(27);
  return sheet;
}

// [BEGINNER-GUIDE] 函数 buildInputV2()
// 用途：根据输入数据构建 Excel、图表或中间数据结构。
// 关键输入：workbook；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function buildInputV2(workbook) {
  const sheet = workbook.worksheets.add("数据输入");
  sheet.showGridLines = false;
  sheet.getRange("A1:H1").merge();
  sheet.getRange("A1").values = [["噪声超标日历统一数据输入"]];
  style(sheet.getRange("A1:H1"), { fill: colors.teal, font: { name: "微软雅黑", size: 16, color: "#FFFFFF", bold: true }, horizontalAlignment: "center", verticalAlignment: "center" });
  sheet.getRange("A1:H1").format.rowHeight = 30;
  sheet.getRange("A2:H2").merge();
  sheet.getRange("A2").values = [["日历只使用有效站点数、超标站点数和超标站点名称；当天状态和当天达标率由公式生成，不再统计或展示噪声源。"]];
  style(sheet.getRange("A2:H2"), { fill: colors.amber, font: { color: colors.amberText, size: 10 }, wrapText: true });
  sheet.getRange("A2:H2").format.rowHeight = 28;
  sheet.getRange("A4:H4").values = [["日期", "有效站点数", "超标站点数", "当天达标率", "当日状态", "最高夜间等效声级", "超标站点名称", "数据来源/备注"]];
  style(sheet.getRange("A4:H4"), { fill: colors.tealLight, font: { color: colors.teal, bold: true }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true });
  sheet.getRange("A4:H4").format.rowHeight = 32;
  const rows = inputDates.map((date) => {
    const sample = sampleV2.get(isoDateValue(date)) || [null, null, null, "", "", ""];
    return [date, sample[0], sample[1], null, null, sample[2], sample[3], sample[5]];
  });
  sheet.getRange("A5:H35").values = rows;
  const rateFormulas = [], statusFormulas = [];
  for (let row = 5; row <= 35; row += 1) {
    rateFormulas.push([`=IFERROR((B${row}-C${row})/B${row},\"\")`]);
    statusFormulas.push([`=IF(B${row}=0,\"无数据\",IF(B${row}=\"\",\"待录入\",IF(C${row}=0,\"达标\",\"超标\")))`]);
  }
  sheet.getRange("D5:D35").formulas = rateFormulas;
  sheet.getRange("E5:E35").formulas = statusFormulas;
  sheet.getRange("A5:A35").setNumberFormat("yyyy-mm-dd");
  sheet.getRange("D5:D35").setNumberFormat("0.0%");
  sheet.getRange("F5:F35").setNumberFormat("0.0");
  style(sheet.getRange("A5:H35"), { fill: "#FFFBEB", font: { color: colors.ink, size: 10 }, verticalAlignment: "center", wrapText: true });
  style(sheet.getRange("A5:F35"), { horizontalAlignment: "center" });
  sheet.getRange("A4:H35").format.borders = { preset: "all", style: "thin", color: colors.grid };
  sheet.getRange("B5:C35").dataValidation = { rule: { type: "whole", operator: "between", formula1: 0, formula2: 7 } };
  setStatusCFV2(sheet, "E5:E35");
  sheet.getRange("A:A").format.columnWidth = 14;
  sheet.getRange("B:E").format.columnWidth = 14;
  sheet.getRange("F:F").format.columnWidth = 18;
  sheet.getRange("G:G").format.columnWidth = 32;
  sheet.getRange("H:H").format.columnWidth = 30;
  sheet.freezePanes.freezeRows(4);
  return sheet;
}

// [BEGINNER-GUIDE] 函数 buildCumulativeV2()
// 用途：根据输入数据构建 Excel、图表或中间数据结构。
// 关键输入：workbook；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function buildCumulativeV2(workbook) {
  const sheet = workbook.worksheets.add("累计统计");
  sheet.showGridLines = false;
  sheet.getRange("A1:I1").merge();
  sheet.getRange("A1").values = [["景德镇市功能区噪声年累计达标率核算"]];
  style(sheet.getRange("A1:I1"), { fill: colors.teal, font: { name: "微软雅黑", size: 16, color: "#FFFFFF", bold: true }, horizontalAlignment: "center", verticalAlignment: "center" });
  sheet.getRange("A1:I1").format.rowHeight = 30;
  sheet.getRange("A2:I2").merge();
  sheet.getRange("A2").values = [["数据来源：噪声日报已下载的本年混合口径站点日报（更早日期审核＋最近日期原始），统计截止2026年7月31日。"]];
  style(sheet.getRange("A2:I2"), { fill: colors.amber, font: { color: colors.amberText, size: 10 }, wrapText: true });
  sheet.getRange("A2:I2").format.rowHeight = 26;

  sheet.getRange("A4:F4").values = [["日期", "有效站点数", "超标站点数", "达标站点数", "当天达标率", "累计达标率"]];
  style(sheet.getRange("A4:F4"), { fill: colors.tealLight, font: { color: colors.teal, bold: true }, horizontalAlignment: "center", verticalAlignment: "center" });
  const values = cumulativeV2.map((item) => [item.date, item.valid, item.failed, null, null, null]);
  sheet.getRange(`A5:F${cumulativeLastRow}`).values = values;
  const formulas = cumulativeV2.map((_, index) => {
    const row = 5 + index;
    return [
      `=B${row}-C${row}`,
      `=IFERROR(D${row}/B${row},\"\")`,
      `=IFERROR(SUM($D$5:D${row})/SUM($B$5:B${row}),\"\")`,
    ];
  });
  sheet.getRange(`D5:F${cumulativeLastRow}`).formulas = formulas;
  sheet.getRange(`A5:A${cumulativeLastRow}`).setNumberFormat("yyyy-mm-dd");
  sheet.getRange(`B5:D${cumulativeLastRow}`).setNumberFormat("0");
  sheet.getRange(`E5:F${cumulativeLastRow}`).setNumberFormat("0.0%");
  style(sheet.getRange(`A5:F${cumulativeLastRow}`), { fill: "#FFFBEB", font: { color: colors.ink, size: 9 }, horizontalAlignment: "center", verticalAlignment: "center" });
  style(sheet.getRange(`F5:F${cumulativeLastRow}`), { fill: colors.blue, font: { color: colors.blueText, bold: true, size: 9 }, horizontalAlignment: "center", verticalAlignment: "center" });
  sheet.getRange(`A4:F${cumulativeLastRow}`).format.borders = { preset: "all", style: "thin", color: colors.grid };
  sheet.getRange(`C5:C${cumulativeLastRow}`).conditionalFormats.add("cellIs", { operator: "greaterThan", formula: 0, format: { fill: colors.red, font: { color: colors.redText, bold: true } } });
  sheet.getRange(`C5:C${cumulativeLastRow}`).conditionalFormats.add("cellIs", { operator: "equal", formula: 0, format: { fill: colors.green, font: { color: colors.greenText } } });

  sheet.getRange("H4:I4").merge();
  sheet.getRange("H4").values = [["累计汇总"]];
  style(sheet.getRange("H4:I4"), { fill: colors.teal, font: { color: "#FFFFFF", bold: true }, horizontalAlignment: "center" });
  sheet.getRange("H5:I9").values = [
    ["累计截止日期", new Date(2026, 6, 31)],
    ["累计有效站点日", null],
    ["累计超标站点日", null],
    ["累计达标站点日", null],
    ["累计达标率", null],
  ];
  sheet.getRange("I6").formulas = [[`=SUM(B5:B${cumulativeLastRow})`]];
  sheet.getRange("I7").formulas = [[`=SUM(C5:C${cumulativeLastRow})`]];
  sheet.getRange("I8").formulas = [[`=SUM(D5:D${cumulativeLastRow})`]];
  sheet.getRange("I9").formulas = [["=IFERROR(I8/I6,\"\")"]];
  sheet.getRange("I5").setNumberFormat("yyyy-mm-dd");
  sheet.getRange("I6:I8").setNumberFormat("0");
  sheet.getRange("I9").setNumberFormat("0.0%");
  style(sheet.getRange("H5:H9"), { fill: colors.tealLight, font: { color: colors.teal, bold: true }, horizontalAlignment: "left" });
  style(sheet.getRange("I5:I9"), { fill: "#F8FAFC", font: { color: colors.ink, bold: true }, horizontalAlignment: "center" });
  style(sheet.getRange("I9"), { fill: colors.green, font: { color: colors.greenText, bold: true, size: 12 }, horizontalAlignment: "center" });
  sheet.getRange("H4:I9").format.borders = { preset: "all", style: "thin", color: colors.grid };

  sheet.getRange("H11").values = [["每日站点数"]];
  sheet.getRange("I11").values = [[7]];
  style(sheet.getRange("H11"), { fill: colors.tealLight, font: { color: colors.teal, bold: true }, horizontalAlignment: "left" });
  style(sheet.getRange("I11"), { fill: colors.blue, font: { color: colors.blueText, bold: true }, horizontalAlignment: "center" });
  sheet.getRange("H11:I11").format.borders = { preset: "all", style: "thin", color: colors.grid };
  sheet.getRange("H13:I13").values = [["新增一天超标站点数", "累计达标率变化"]];
  style(sheet.getRange("H13:I13"), { fill: colors.teal, font: { color: "#FFFFFF", bold: true }, horizontalAlignment: "center", wrapText: true });
  sheet.getRange("H14:H21").values = Array.from({ length: 8 }, (_, index) => [index]);
  const impactFormulas = Array.from({ length: 8 }, (_, index) => {
    const row = 14 + index;
    return [`=($I$8+($I$11-H${row}))/($I$6+$I$11)-$I$9`];
  });
  sheet.getRange("I14:I21").formulas = impactFormulas;
  sheet.getRange("I14:I21").setNumberFormat("+0.000%;-0.000%;0.000%");
  style(sheet.getRange("H14:I21"), { fill: "#F8FAFC", font: { color: colors.ink, size: 10 }, horizontalAlignment: "center" });
  sheet.getRange("H13:I21").format.borders = { preset: "all", style: "thin", color: colors.grid };
  sheet.getRange("I14:I21").conditionalFormats.add("cellIs", { operator: "lessThan", formula: 0, format: { fill: colors.red, font: { color: colors.redText, bold: true } } });
  sheet.getRange("I14:I21").conditionalFormats.add("cellIs", { operator: "greaterThan", formula: 0, format: { fill: colors.green, font: { color: colors.greenText, bold: true } } });

  sheet.getRange("A:A").format.columnWidth = 14;
  sheet.getRange("B:F").format.columnWidth = 14;
  sheet.getRange("G:G").format.columnWidth = 3;
  sheet.getRange("H:H").format.columnWidth = 24;
  sheet.getRange("I:I").format.columnWidth = 18;
  sheet.freezePanes.freezeRows(4);
  return sheet;
}

// [BEGINNER-GUIDE] 函数 buildGuideV2()
// 用途：根据输入数据构建 Excel、图表或中间数据结构。
// 关键输入：workbook；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function buildGuideV2(workbook) {
  const sheet = workbook.worksheets.add("使用说明");
  sheet.showGridLines = false;
  sheet.getRange("A1:F1").merge();
  sheet.getRange("A1").values = [["噪声超标日历统计说明"]];
  style(sheet.getRange("A1:F1"), { fill: colors.teal, font: { name: "微软雅黑", size: 16, color: "#FFFFFF", bold: true }, horizontalAlignment: "center", verticalAlignment: "center" });
  sheet.getRange("A1:F1").format.rowHeight = 30;
  sheet.getRange("A3:B7").values = [
    ["版本", "适用场景"],
    ["日历热力图", "按自然周排成七列月历；每天显示超标站点数和当天达标率，色格标出具体超标站点"],
    ["累计统计", "读取噪声日报的本年混合口径站点日报，逐日核算年累计达标率和新增一天的影响"],
    ["数据输入", "填写本月有效站点数、超标站点数和超标站点名称；不再使用或展示噪声源"],
    ["统一计算规则", "日/周/月/累计达标率均为达标站点日数÷有效站点日总数；无数据不计入分母"],
  ];
  style(sheet.getRange("A3:B3"), { fill: colors.tealLight, font: { color: colors.teal, bold: true }, horizontalAlignment: "center" });
  style(sheet.getRange("A4:B7"), { fill: "#F8FAFC", font: { color: colors.ink, size: 10 }, wrapText: true, verticalAlignment: "center" });
  sheet.getRange("A3:B7").format.borders = { preset: "all", style: "thin", color: colors.grid };
  sheet.getRange("A:A").format.columnWidth = 24;
  sheet.getRange("B:B").format.columnWidth = 88;
  sheet.getRange("A3:B6").format.rowHeight = 32;
  sheet.getRange("A7:B7").format.rowHeight = 52;
  sheet.getRange("A9:B12").values = [
    ["字段", "说明"],
    ["有效站点数", "只统计当天有有效夜间等效声级的站点；“—”不计入分母"],
    ["超标站点数", "当天夜间不达标的有效站点数量；一个站点超标记1个超标站点日"],
    ["累计达标率", "本年累计达标站点日数÷本年累计有效站点日总数；采用日报混合口径数据"],
  ];
  style(sheet.getRange("A9:B9"), { fill: colors.tealLight, font: { color: colors.teal, bold: true }, horizontalAlignment: "center" });
  style(sheet.getRange("A10:B12"), { fill: "#F8FAFC", font: { color: colors.ink, size: 10 }, wrapText: true, verticalAlignment: "center" });
  sheet.getRange("A9:B12").format.borders = { preset: "all", style: "thin", color: colors.grid };
  sheet.getRange("A9:B12").format.rowHeight = 30;
  return sheet;
}

const workbook = Workbook.create();
const inputSheetV2 = buildInputV2(workbook);
const cumulativeSheetV2 = buildCumulativeV2(workbook);
const stationHeatmapSheetV2 = buildCalendarHeatmapV2(workbook);
buildGuideV2(workbook);

await fs.mkdir(`${root}/templates`, { recursive: true });
const stationHeatmapPreview = await workbook.render({ sheetName: "日历热力图", range: `A1:AB${6 + calendarHeatmapWeekCount * 5 + 5}`, scale: 1.0, format: "png" });
await fs.writeFile(stationHeatmapPreviewPath, new Uint8Array(await stationHeatmapPreview.arrayBuffer()));
const inputPreview = await workbook.render({ sheetName: "数据输入", range: "A1:H16", scale: 1.0, format: "png" });
await fs.writeFile(inputPreviewPath, new Uint8Array(await inputPreview.arrayBuffer()));
const cumulativePreview = await workbook.render({ sheetName: "累计统计", range: "A1:I25", scale: 1.0, format: "png" });
await fs.writeFile(cumulativePreviewPath, new Uint8Array(await cumulativePreview.arrayBuffer()));
const guidePreview = await workbook.render({ sheetName: "使用说明", range: "A1:F12", scale: 1.0, format: "png" });
await fs.writeFile(guidePreviewPath, new Uint8Array(await guidePreview.arrayBuffer()));
const errors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 50 },
  summary: "final formula error scan",
  maxChars: 2000,
});
const keyCheck = await workbook.inspect({
  kind: "table",
  sheetId: cumulativeSheetV2.id,
  range: "H4:I21",
  include: "values,formulas",
  tableMaxRows: 18,
  tableMaxCols: 2,
  maxChars: 5000,
});
const heatmapCheck = await workbook.inspect({
  kind: "table",
  sheetId: stationHeatmapSheetV2.id,
  range: "Q6:X14",
  include: "values,formulas",
  tableMaxRows: 9,
  tableMaxCols: 8,
  maxChars: 4000,
});
const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(outputPath);
await fs.rm(`${outputPath}.inspect.ndjson`, { force: true });
const savedWorkbook = await SpreadsheetFile.importXlsx(await FileBlob.load(outputPath));
const savedHeatmapSheet = savedWorkbook.worksheets.getItem("日历热力图");
const savedCumulativeSheet = savedWorkbook.worksheets.getItem("累计统计");
const savedKeyDates = await savedWorkbook.inspect({
  kind: "table",
  sheetId: savedHeatmapSheet.id,
  range: "A6:X24",
  include: "values,formulas",
  tableMaxRows: 19,
  tableMaxCols: 24,
  maxChars: 8000,
});
const savedSummary = await savedWorkbook.inspect({
  kind: "table",
  sheetId: savedHeatmapSheet.id,
  range: "A32:AB33",
  include: "values,formulas",
  tableMaxRows: 2,
  tableMaxCols: 28,
  maxChars: 3000,
});
const savedCumulative = await savedWorkbook.inspect({
  kind: "table",
  sheetId: savedCumulativeSheet.id,
  range: "H4:I21",
  include: "values,formulas",
  tableMaxRows: 18,
  tableMaxCols: 2,
  maxChars: 5000,
});
const savedCurveEnd = await savedWorkbook.inspect({
  kind: "table",
  sheetId: savedCumulativeSheet.id,
  range: `A${cumulativeLastRow - 2}:F${cumulativeLastRow}`,
  include: "values,formulas",
  tableMaxRows: 3,
  tableMaxCols: 6,
  maxChars: 3000,
});
const savedErrors = await savedWorkbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 50 },
  summary: "saved workbook formula error scan",
  maxChars: 2000,
});

console.log(`OUTPUT=${outputPath}`);
console.log(`HEATMAP_PREVIEW=${stationHeatmapPreviewPath}`);
console.log(`CUMULATIVE_PREVIEW=${cumulativePreviewPath}`);
console.log(`FORMULA_ERRORS=${errors.ndjson}`);
console.log(`KEY_CHECK=${keyCheck.ndjson}`);
console.log(`HEATMAP_CHECK=${heatmapCheck.ndjson}`);
console.log(`SAVED_KEY_DATES=${savedKeyDates.ndjson}`);
console.log(`SAVED_SUMMARY=${savedSummary.ndjson}`);
console.log(`SAVED_CUMULATIVE=${savedCumulative.ndjson}`);
console.log(`SAVED_CURVE_END=${savedCurveEnd.ndjson}`);
console.log(`SAVED_FORMULA_ERRORS=${savedErrors.ndjson}`);
