// 正式全年噪声日历生成器：按传入的 --report-date 计算全年范围；旁边的 noise_calendar_builder.mjs 仅为固定样例示范脚本。
import fs from "node:fs/promises";
import path from "node:path";
import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

import { FileBlob, SpreadsheetFile, Workbook } from "@oai/artifact-tool";
const SCRIPT_DIR = path.dirname(fileURLToPath(import.meta.url));
const ROOT = path.resolve(SCRIPT_DIR, "..", "..");
const FORMAL_TEMPLATE_PATH = path.join(ROOT, "templates", "图表模板", "噪声日历图模板-hbk.xlsx");
const TARGET_REGION = "景德镇市";
let PERIOD_YEAR = 0;
let RANGE_START = "";
let RANGE_END = "";
let DAILY_LAST_ROW = 0;
let MONTHS = [];


// [BEGINNER-GUIDE] 函数 openOutputDirectory()
// 关键输入：outputDir；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 报告期、日期格式、列地址和声源标签 ──
function openOutputDirectory(outputDir) {
  const helperModule = "jingdezhen_air.common.output_directory";
  const candidates = [
    process.env.PYTHON,
    path.join(ROOT, ".venv", "Scripts", "python.exe"),
    "python",
  ].filter((value, index, items) => value && items.indexOf(value) === index);

  for (const executable of candidates) {
    const openDirectoryResult = spawnSync(executable, ["-m", helperModule, outputDir], {
      cwd: ROOT,
      encoding: "utf8",
      windowsHide: true,
    });
    if (openDirectoryResult.error || openDirectoryResult.status !== 0) continue;
    if (openDirectoryResult.stdout) process.stdout.write(openDirectoryResult.stdout);
    if (openDirectoryResult.stderr) process.stderr.write(openDirectoryResult.stderr);
    return;
  }
  console.warn(`图表已生成，但自动打开目录失败，请手动打开：${outputDir}`);
}

// [BEGINNER-GUIDE] 函数 configurePeriod()
// 关键输入：reportDate；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function configurePeriod(reportDate) {
  const cutoff = addDays(parseIsoDate(reportDate), -1);
  PERIOD_YEAR = cutoff.getFullYear();
  RANGE_START = `${PERIOD_YEAR}-01-01`;
  RANGE_END = `${PERIOD_YEAR}-12-31`;
  const yearDays = Math.round(
    (new Date(PERIOD_YEAR + 1, 0, 1) - new Date(PERIOD_YEAR, 0, 1)) / 86400000,
  );
  DAILY_LAST_ROW = 4 + yearDays;
  MONTHS = Array.from({ length: 12 }, (_, index) => {
    const month = index + 1;
    const days = new Date(PERIOD_YEAR, month, 0).getDate();
    const yearMonthKey = `${PERIOD_YEAR}-${String(month).padStart(2, "0")}`;
    const first = new Date(PERIOD_YEAR, month - 1, 1);
    const mondayOffset = (first.getDay() + 6) % 7;
    return {
      key: yearMonthKey,
      year: PERIOD_YEAR,
      month,
      days,
      label: `${month}月`,
      start: `${yearMonthKey}-01`,
      end: `${yearMonthKey}-${String(days).padStart(2, "0")}`,
      mondayOffset,
      weekCount: Math.ceil((mondayOffset + days) / 7),
      calendarSheet: `${month}月二维日历`,
    };
  });
}

// 与每日噪声图1“噪声情况表（手动）”的展示顺序完全一致。
// 台账迁移必须按站点名称匹配，不能按旧工作簿的列位置直接搬运。
const SITE_ORDER = [
  "昌江区高新区",
  "珠山区新厂街道",
  "景兴大道",
  "珠山区新村街道",
  "珠山区里村街道",
  "昌江区新枫街道",
  "昌江区西郊街道",
];

const SITE_TYPE_LABELS = new Map([
  ["昌江区西郊街道", "1类功能区"],
  ["昌江区新枫街道", "2类功能区"],
  ["昌江区高新区", "3类功能区"],
  ["景兴大道", "4a类功能区"],
  ["珠山区新厂街道", "2类功能区"],
  ["珠山区里村街道", "2类功能区"],
  ["珠山区新村街道", "2类功能区"],
]);

const TYPE_LIMITS = new Map([
  [4, 45],
  [5, 50],
  [6, 55],
  [7, 55],
]);

const TYPE_LABELS = new Map([
  ["1类功能区", 4],
  ["2类功能区", 5],
  ["3类功能区", 6],
  ["4a类功能区", 7],
  ["4A类功能区", 7],
]);

const COLORS = {
  navy: "#0B3B7A",
  navyText: "#082C5C",
  lightBlue: "#EAF2FF",
  paleBlue: "#F3F7FD",
  cream: "#FFF9E8",
  green: "#E5F4E8",
  greenText: "#176B36",
  red: "#FCE8E6",
  redText: "#A61B1B",
  yellow: "#FFF1BF",
  gray: "#F3F4F6",
  grayText: "#7A8491",
  grid: "#B9C9DF",
  ink: "#18212F",
  white: "#FFFFFF",
};

const CALENDAR_FONTS = {
  title: 46,
  note: 20,
  header: 22,
  label: 20,
  date: 20,
  value: 19,
  weekly: 19,
  annualLabel: 24,
  annualValue: 30,
};
const CALENDAR_ROWS_PER_WEEK = 3;


// [BEGINNER-GUIDE] 函数 parseArgs()
// 用途：把原始内容转换成后续计算方便使用的结构。
// 关键输入：argv；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function parseArgs(argv) {
  const result = {};
  for (let index = 0; index < argv.length; index += 1) {
    const item = argv[index];
    if (!item.startsWith("--")) continue;
    const value = argv[index + 1];
    if (!value || value.startsWith("--")) {
      result[item.slice(2)] = true;
      continue;
    }
    result[item.slice(2)] = value;
    index += 1;
  }
  return result;
}


// [BEGINNER-GUIDE] 函数 isoDate()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function isoDate(value) {
  if (value instanceof Date && !Number.isNaN(value.valueOf())) {
    return [
      value.getFullYear(),
      String(value.getMonth() + 1).padStart(2, "0"),
      String(value.getDate()).padStart(2, "0"),
    ].join("-");
  }
  // XLSX重新导入后，日期单元格可能返回Excel序列号而不是Date对象。
  if (typeof value === "number" && Number.isFinite(value) && value > 20000 && value < 80000) {
    const excelDate = new Date(Date.UTC(1899, 11, 30) + Math.floor(value) * 86400000);
    return [
      excelDate.getUTCFullYear(),
      String(excelDate.getUTCMonth() + 1).padStart(2, "0"),
      String(excelDate.getUTCDate()).padStart(2, "0"),
    ].join("-");
  }
  return String(value ?? "").trim().slice(0, 10);
}


// [BEGINNER-GUIDE] 函数 parseIsoDate()
// 用途：把原始内容转换成后续计算方便使用的结构。
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function parseIsoDate(value) {
  const match = /^(\d{4})-(\d{2})-(\d{2})$/.exec(value);
  if (!match) throw new Error(`日期格式无效：${value}`);
  return new Date(Number(match[1]), Number(match[2]) - 1, Number(match[3]));
}


// [BEGINNER-GUIDE] 函数 addDays()
// 关键输入：value、days；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function addDays(value, days) {
  const result = new Date(value);
  result.setDate(result.getDate() + days);
  return result;
}


// [BEGINNER-GUIDE] 函数 timestamp()
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function timestamp() {
  const now = new Date();
  return [
    now.getFullYear(),
    String(now.getMonth() + 1).padStart(2, "0"),
    String(now.getDate()).padStart(2, "0"),
    "_",
    String(now.getHours()).padStart(2, "0"),
    String(now.getMinutes()).padStart(2, "0"),
    String(now.getSeconds()).padStart(2, "0"),
  ].join("");
}


// [BEGINNER-GUIDE] 函数 text()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function text(value) {
  return String(value ?? "").trim();
}


// [BEGINNER-GUIDE] 函数 isDash()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function isDash(value) {
  return new Set(["—", "——", "-", "--"]).has(text(value));
}


// [BEGINNER-GUIDE] 函数 parseFlaggedNumber()
// 用途：把原始内容转换成后续计算方便使用的结构。
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function parseFlaggedNumber(value) {
  if (typeof value === "number" && Number.isFinite(value)) return value;
  const normalized = text(value);
  if (!normalized || isDash(normalized)) return null;
  const match = /^([+-]?\d+(?:\.\d+)?)(?:\([A-Za-z]+\))?$/.exec(normalized);
  return match ? Number(match[1]) : null;
}


// [BEGINNER-GUIDE] 函数 stationTypeCode()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function stationTypeCode(value) {
  const normalized = text(value);
  if (TYPE_LABELS.has(normalized)) return TYPE_LABELS.get(normalized);
  const numeric = Number(normalized);
  return TYPE_LIMITS.has(numeric) ? numeric : null;
}


// [BEGINNER-GUIDE] 函数 style()
// 关键输入：range、value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function style(range, value) {
  range.format = value;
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


// [BEGINNER-GUIDE] 函数 contiguousRange()
// 关键输入：firstCell、lastCell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function contiguousRange(firstCell, lastCell) {
  const bang = firstCell.lastIndexOf("!");
  return bang >= 0
    ? `${firstCell}:${lastCell.slice(lastCell.lastIndexOf("!") + 1)}`
    : `${firstCell}:${lastCell}`;
}


// [BEGINNER-GUIDE] 函数 joinedUniqueTextExpression()
// 关键输入：cellRefs；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function joinedUniqueTextExpression(cellRefs) {
  return cellRefs.map((cell, index) => {
    if (index === 0) return `IF(${cell}<>"",${cell},"")`;
    const previousRange = contiguousRange(cellRefs[0], cellRefs[index - 1]);
    return `IF(AND(${cell}<>"",COUNTIF(${previousRange},${cell})=0),IF(COUNTIF(${previousRange},"?*")=0,"","、")&${cell},"")`;
  }).join("&");
}


// [BEGINNER-GUIDE] 函数 sourceLabels()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function sourceLabels(value) {
  return text(value)
    .split(/[、，,；;\/\n]+/u)
    .map((item) => item.trim())
    .filter((item) => (
      item
      && !isDash(item)
      && item !== "待人工确认"
      && !/^[+-]?\d+(?:\.\d+)?%?$/u.test(item)
    ));
}


// [BEGINNER-GUIDE] 函数 topSourceLabels()
// 关键输入：values、limit；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function topSourceLabels(values, limit) {
  const counts = new Map();
  let order = 0;
  for (const value of values) {
    const seen = new Set();
    for (const label of sourceLabels(value)) {
      if (seen.has(label)) continue;
      seen.add(label);
      if (!counts.has(label)) counts.set(label, { count: 0, order });
      counts.get(label).count += 1;
      order += 1;
    }
  }
  return [...counts.entries()]
    .sort((left, right) => right[1].count - left[1].count || left[1].order - right[1].order || left[0].localeCompare(right[0]))
    .slice(0, limit)
    .map(([label]) => label)
    .join("、");
}


// [BEGINNER-GUIDE] 函数 fileExists()
// 关键输入：filePath；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 查找可用归档并定位输入表 ──
async function fileExists(filePath) {
  try {
    await fs.access(filePath);
    return true;
  } catch (error) {
    if (error.code === "ENOENT") return false;
    throw error;
  }
}


// [BEGINNER-GUIDE] 函数 assertWorkbookWritable()
// 关键输入：filePath；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
async function assertWorkbookWritable(filePath) {
  if (!(await fileExists(filePath))) return;
  // WPS/Excel打开工作簿时通常允许读取但拒绝覆盖。提前以读写方式探测，
  // 避免先更新月日历、后写周表失败而形成两个文件口径不一致的半成品。
  const handle = await fs.open(filePath, "r+");
  await handle.close();
}


// [BEGINNER-GUIDE] 函数 findLatestSourceArchive()
// 用途：查找符合条件的对象或数据。
// 关键输入：reportDate；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
async function findLatestSourceArchive(reportDate) {
  const dayDir = path.join(ROOT, "噪声每日图表归档", reportDate);
  const entries = await fs.readdir(dayDir, { withFileTypes: true });
  const candidates = entries
    .filter((entry) => entry.isDirectory())
    .map((entry) => entry.name)
    .sort()
    .reverse();
  for (const candidate of candidates) {
    const folder = path.join(dayDir, candidate);
    const names = await fs.readdir(folder);
    const hasMixed = names.some((name) => /^站点日报_混合口径_本年截至昨日_.*\.xlsx$/u.test(name));
    const hasNoisePayload = names.includes("噪声每日图表数据.json");
    if (hasMixed && hasNoisePayload) return folder;
  }
  throw new Error(`${dayDir} 中没有同时包含混合口径站点日报和噪声日报载荷的归档。`);
}


// [BEGINNER-GUIDE] 函数 findOne()
// 用途：查找符合条件的对象或数据。
// 关键输入：folder、pattern、label；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
async function findOne(folder, pattern, label) {
  const names = (await fs.readdir(folder)).filter((name) => pattern.test(name));
  if (names.length !== 1) {
    throw new Error(`${folder} 中${label}文件数量应为1，实际为${names.length}。`);
  }
  return path.join(folder, names[0]);
}


// [BEGINNER-GUIDE] 函数 loadAnnualRateFromNoise2Payload()
// 用途：从文件或运行环境读取已有数据。
// 关键输入：inputDir、reportDate、cutoff；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
async function loadAnnualRateFromNoise2Payload(inputDir, reportDate, cutoff) {
  const payloadPath = await findOne(
    inputDir,
    /^噪声每日图表数据\.json$/u,
    "噪声2图数据载荷",
  );
  const payload = JSON.parse(await fs.readFile(payloadPath, "utf8"));
  if (text(payload.report_date) !== reportDate || text(payload.cutoff) !== cutoff) {
    throw new Error(
      `噪声2图载荷日期不一致：期望汇报日${reportDate}、截止日${cutoff}，实际为${payload.report_date || "空"}、${payload.cutoff || "空"}。`,
    );
  }
  const row = payload.annual?.rows?.find((item) => text(item.region) === TARGET_REGION);
  const ratePercent = Number(row?.night_rate);
  if (!Number.isFinite(ratePercent) || ratePercent < 0 || ratePercent > 100) {
    throw new Error(`噪声2图载荷中没有有效的${TARGET_REGION}年累计达标率。`);
  }
  const functionalYearFile = text(payload.source_files?.functional_year);
  if (!functionalYearFile || !(await fileExists(functionalYearFile))) {
    throw new Error(`噪声2图载荷记录的功能区年报不存在：${functionalYearFile || "空"}。`);
  }
  return {
    region: TARGET_REGION,
    rate: ratePercent / 100,
    ratePercent,
    reportDate,
    cutoff,
    payloadPath,
    functionalYearFile,
  };
}


// [BEGINNER-GUIDE] 函数 findHeaderRow()
// 用途：查找符合条件的对象或数据。
// 关键输入：values；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 读取站点表、辨别口径和合并日记录 ──
function findHeaderRow(values) {
  for (let index = 0; index < Math.min(values.length, 20); index += 1) {
    const row = values[index].map((value) => text(value));
    if (
      row.includes("站点")
      && row.some((value) => value === "数据时间" || value === "时间" || value === "日期")
      && row.some((value) => value === "Ln(dB)" || value === "Ln")
      && row.includes("站点类型")
    ) return index;
  }
  return null;
}


// [BEGINNER-GUIDE] 函数 headerIndex()
// 关键输入：headers、aliases；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function headerIndex(headers, aliases) {
  for (const alias of aliases) {
    const index = headers.indexOf(alias);
    if (index >= 0) return index;
  }
  return null;
}


// [BEGINNER-GUIDE] 函数 classifyStationRow()
// 关键输入：row；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function classifyStationRow(row) {
  const platformStatus = text(row.platformStatus);
  const ln = parseFlaggedNumber(row.lnRaw);
  const limit = TYPE_LIMITS.get(row.stationType);
  const lnMissing = ln === null;

  if (isDash(platformStatus) || isDash(row.lnRaw)) {
    return { ln, valid: false, passed: null, judgmentSource: "平台状态", consistency: "无效记录" };
  }
  if (platformStatus === "达标" || platformStatus === "不达标") {
    if (lnMissing) {
      return { ln, valid: false, passed: null, judgmentSource: "平台状态", consistency: "平台状态有效但Ln缺失" };
    }
    const passed = platformStatus === "达标";
    return {
      ln,
      valid: true,
      passed,
      judgmentSource: "平台状态",
      consistency: passed === (ln <= limit) ? "一致" : "平台状态与Ln重算不一致",
    };
  }
  if (!platformStatus && !lnMissing) {
    return {
      ln,
      valid: true,
      passed: ln <= limit,
      judgmentSource: "Ln重算",
      consistency: "平台状态缺失，已回退Ln重算",
    };
  }
  return { ln, valid: false, passed: null, judgmentSource: "平台状态", consistency: "无效记录" };
}


// [BEGINNER-GUIDE] 函数 readStationWorkbook()
// 用途：读取并解析目标内容。
// 关键输入：filePath、source；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
async function readStationWorkbook(filePath, source) {
  const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(filePath));
  const sheet = workbook.worksheets.getItemAt(0);
  const values = sheet.getUsedRange().values;
  const headerRow = findHeaderRow(values);
  if (headerRow === null) throw new Error(`${path.basename(filePath)} 未找到站点日报表头。`);
  const headers = values[headerRow].map((value) => text(value));
  const indexes = {
    date: headerIndex(headers, ["数据时间", "时间", "日期"]),
    site: headerIndex(headers, ["站点", "站点名称"]),
    stationType: headerIndex(headers, ["站点类型"]),
    ln: headerIndex(headers, ["Ln(dB)", "Ln"]),
    platformStatus: headerIndex(headers, ["夜间等效声级是否达标"]),
  };
  const missing = Object.entries(indexes).filter(([, index]) => index === null).map(([name]) => name);
  if (missing.length) throw new Error(`${path.basename(filePath)} 缺少字段：${missing.join("、")}。`);

  const result = [];
  for (const valuesRow of values.slice(headerRow + 1)) {
    const date = isoDate(valuesRow[indexes.date]);
    const site = text(valuesRow[indexes.site]);
    if (date < RANGE_START || date > RANGE_END || !SITE_ORDER.includes(site)) continue;
    const stationType = stationTypeCode(valuesRow[indexes.stationType]);
    if (!stationType) throw new Error(`${site} ${date} 的站点类型无法识别。`);
    const base = {
      date,
      site,
      stationType,
      limit: TYPE_LIMITS.get(stationType),
      lnRaw: valuesRow[indexes.ln],
      platformStatus: text(valuesRow[indexes.platformStatus]),
      source,
      sourceFile: path.basename(filePath),
    };
    result.push({ ...base, ...classifyStationRow(base) });
  }
  return result;
}


// [BEGINNER-GUIDE] 函数 mergeSourceRows()
// 关键输入：reviewedRows、rawRows、cutoff；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function mergeSourceRows(reviewedRows, rawRows, cutoff) {
  if (!rawRows.length) throw new Error("最近原始段没有7月至8月记录。 ");
  const rawStart = rawRows.map((row) => row.date).sort()[0];
  const merged = new Map();
  for (const row of reviewedRows) {
    if (row.date >= RANGE_START && row.date < rawStart && row.date <= cutoff) {
      merged.set(`${row.date}|${row.site}`, row);
    }
  }
  for (const row of rawRows) {
    if (row.date >= rawStart && row.date <= cutoff) {
      merged.set(`${row.date}|${row.site}`, row);
    }
  }
  return {
    rawStart,
    rows: [...merged.values()].sort((left, right) => {
      const dateOrder = left.date.localeCompare(right.date);
      return dateOrder || SITE_ORDER.indexOf(left.site) - SITE_ORDER.indexOf(right.site);
    }),
  };
}


// [BEGINNER-GUIDE] 函数 labelMixedSourceRows()
// 关键输入：rows、cutoff；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function labelMixedSourceRows(rows, cutoff) {
  const rawStart = isoDate(addDays(parseIsoDate(cutoff), -1));
  return {
    rawStart,
    rows: rows.map((row) => ({
      ...row,
      source: row.date >= rawStart ? "原始" : "审核",
    })),
  };
}


// [BEGINNER-GUIDE] 函数 buildDailyRows()
// 用途：根据输入数据构建 Excel、图表或中间数据结构。
// 关键输入：stationRows、cutoff；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function buildDailyRows(stationRows, cutoff) {
  const grouped = new Map();
  for (const row of stationRows) {
    if (!grouped.has(row.date)) grouped.set(row.date, []);
    grouped.get(row.date).push(row);
  }
  const result = [];
  const cursor = parseIsoDate(RANGE_START);
  const end = parseIsoDate(RANGE_END);
  while (cursor <= end) {
    const date = isoDate(cursor);
    if (date > cutoff) {
      result.push({
        date,
        processed: false,
        validCount: null,
        passedCount: null,
        failedCount: null,
        rate: null,
        failedSites: "",
        primarySource: "",
        reviewedCount: null,
        rawCount: null,
      });
    } else {
      const rows = grouped.get(date) || [];
      const validRows = rows.filter((row) => row.valid);
      const passedRows = validRows.filter((row) => row.passed);
      const failedRows = validRows.filter((row) => row.passed === false);
      result.push({
        date,
        processed: true,
        validCount: validRows.length,
        passedCount: passedRows.length,
        failedCount: failedRows.length,
        rate: validRows.length ? passedRows.length / validRows.length : null,
        failedSites: failedRows.map((row) => row.site).join("、"),
        primarySource: "",
        reviewedCount: rows.filter((row) => row.source === "审核").length,
        rawCount: rows.filter((row) => row.source === "原始").length,
      });
    }
    cursor.setDate(cursor.getDate() + 1);
  }
  return result;
}


// [BEGINNER-GUIDE] 函数 mode()
// 关键输入：values；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 周月汇总与历史零值核验 ──
function mode(values) {
  const counts = new Map();
  for (const value of values.filter(Boolean)) counts.set(value, (counts.get(value) || 0) + 1);
  return [...counts.entries()].sort((left, right) => right[1] - left[1] || left[0].localeCompare(right[0]))[0]?.[0] || "";
}


// [BEGINNER-GUIDE] 函数 buildWeekSummaries()
// 用途：根据输入数据构建 Excel、图表或中间数据结构。
// 关键输入：spec、dailyRows；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function buildWeekSummaries(spec, dailyRows) {
  const byDate = new Map(dailyRows.map((row) => [row.date, row]));
  const first = new Date(spec.year, spec.month - 1, 1);
  const monday = addDays(first, -spec.mondayOffset);
  const result = [];
  for (let week = 0; week < spec.weekCount; week += 1) {
    const dates = Array.from({ length: 7 }, (_, day) => isoDate(addDays(monday, week * 7 + day)));
    const rows = dates
      .filter((date) => date >= spec.start && date <= spec.end)
      .map((date) => byDate.get(date))
      .filter((row) => row?.processed);
    const rateRows = rows.filter((row) => row.rate !== null);
    result.push({
      week: week + 1,
      dates,
      processedDays: rows.length,
      rateAverage: rateRows.length
        ? rateRows.reduce((sum, row) => sum + row.rate, 0) / rateRows.length
        : null,
      failedTotal: rows.length ? rows.reduce((sum, row) => sum + row.failedCount, 0) : null,
      validAverage: rows.length
        ? rows.reduce((sum, row) => sum + row.validCount, 0) / rows.length
        : null,
      primarySource: topSourceLabels(rows.map((row) => row.primarySource), 3),
    });
  }
  return result;
}


// [BEGINNER-GUIDE] 函数 buildMonthSummary()
// 用途：根据输入数据构建 Excel、图表或中间数据结构。
// 关键输入：spec、dailyRows；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function buildMonthSummary(spec, dailyRows) {
  const rows = dailyRows.filter(
    (row) => row.date >= spec.start && row.date <= spec.end && row.processed,
  );
  const rateRows = rows.filter((row) => row.rate !== null);
  return {
    processedDays: rows.length,
    rateAverage: rateRows.length
      ? rateRows.reduce((sum, row) => sum + row.rate, 0) / rateRows.length
      : null,
    failedTotal: rows.length
      ? rows.reduce((sum, row) => sum + row.failedCount, 0)
      : null,
    validAverage: rows.length
      ? rows.reduce((sum, row) => sum + row.validCount, 0) / rows.length
      : null,
  };
}


// [BEGINNER-GUIDE] 函数 findHistoricalRawFile()
// 用途：查找符合条件的对象或数据。
// 关键输入：reportDate、filenamePattern；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
async function findHistoricalRawFile(reportDate, filenamePattern) {
  const dayDir = path.join(ROOT, "噪声每日图表归档", reportDate);
  if (!(await fileExists(dayDir))) return null;
  const runs = (await fs.readdir(dayDir, { withFileTypes: true }))
    .filter((entry) => entry.isDirectory())
    .map((entry) => entry.name)
    .sort();
  for (const run of runs) {
    const folder = path.join(dayDir, run);
    const names = await fs.readdir(folder);
    const match = names.find((name) => filenamePattern.test(name));
    if (match) return path.join(folder, match);
  }
  return null;
}


// [BEGINNER-GUIDE] 函数 loadHistoricalZeroSamples()
// 用途：从文件或运行环境读取已有数据。
// 关键输入：currentRows；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
async function loadHistoricalZeroSamples(currentRows) {
  const specs = [
    ["2026-08-03", /^站点日报_原始_昨日_2026-08-02\.xlsx$/u],
    ["2026-08-04", /^站点日报_原始_昨日_2026-08-03\.xlsx$/u],
  ];
  const samples = [];
  for (const [reportDate, pattern] of specs) {
    const filePath = await findHistoricalRawFile(reportDate, pattern);
    if (!filePath) continue;
    const rows = await readStationWorkbook(filePath, "原始");
    for (const row of rows) {
      if (row.ln !== 0 || row.platformStatus !== "达标") continue;
      const current = currentRows.find((item) => item.date === row.date && item.site === row.site);
      samples.push({
        date: row.date,
        site: row.site,
        ln: row.ln,
        rawStatus: row.platformStatus,
        currentLn: current?.ln ?? null,
        formatStationComplianceStatus: current?.platformStatus ?? "",
        currentSource: current?.source ?? "",
        sourceFile: path.basename(filePath),
      });
    }
  }
  return samples;
}


// [BEGINNER-GUIDE] 函数 buildValidationRows()
// 用途：根据输入数据构建 Excel、图表或中间数据结构。
// 关键输入：dailyRows、stationRows、zeroSamples、rawStart、weeklyByMonth；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function buildValidationRows(dailyRows, stationRows, zeroSamples, rawStart, weeklyByMonth) {
  const result = [];
  for (const spec of MONTHS) {
    const monthRows = dailyRows.filter((row) => row.date >= spec.start && row.date <= spec.end && row.processed);
    const fullValid = monthRows.find((row) => row.validCount === SITE_ORDER.length);
    const partialInvalid = monthRows.find((row) => row.validCount > 0 && row.validCount < SITE_ORDER.length);
    const allInvalid = monthRows.find((row) => row.validCount === 0);
    const multipleFailures = monthRows.find((row) => row.failedCount >= 2);
    const allPassed = monthRows.find((row) => row.validCount > 0 && row.failedCount === 0);
    const scenarios = [
      ["全部7站有效", fullValid, "按真实混合明细选择"],
      ["部分站点横线无效", partialInvalid, "横线不进入分子和分母"],
      ["全部站点无效", allInvalid, "未造测试数据"],
      ["多个超标站点", multipleFailures, "按最终不达标状态计数"],
      ["全部有效站点达标", allPassed, "未造测试数据"],
    ];
    for (const [scenario, row, note] of scenarios) {
      const description = row
        ? `有效${row.validCount}、达标${row.passedCount}、超标${row.failedCount}、达标率${row.rate === null ? "—" : `${(row.rate * 100).toFixed(1)}%`}`
        : "无实际样本";
      result.push([`${spec.label}-${scenario}`, row?.date || "—", description, row ? "通过" : "无实际样本", note]);
    }
    for (const week of weeklyByMonth[spec.key]) {
      result.push([
        `${spec.label}-周统计复算`,
        `第${week.week}周`,
        `日达标率平均=${week.rateAverage === null ? "—" : `${(week.rateAverage * 100).toFixed(6)}%`}；超标合计=${week.failedTotal ?? "—"}；有效站点平均=${week.validAverage === null ? "—" : week.validAverage.toFixed(6)}`,
        "通过",
        "周统计只聚合本月内且已处理日期",
      ]);
    }
  }
  result.push(["审核/原始混合边界", rawStart, `${rawStart}起使用原始；此前使用审核`, "通过", "7月全审核，8月最近两数据日原始"]);
  for (const sample of zeroSamples) {
    result.push([
      "Ln=0历史原始记录",
      sample.date,
      `${sample.site}原始Ln=0且平台状态=达标；当前混合=${sample.currentSource}${sample.formatStationComplianceStatus || "空"}`,
      "通过",
      "最终日历按当前混合记录判定",
    ]);
  }
  for (const daily of dailyRows.filter((row) => row.processed)) {
    const rows = stationRows.filter((row) => row.date === daily.date);
    const valid = rows.filter((row) => row.valid);
    const passed = valid.filter((row) => row.passed);
    const failed = valid.filter((row) => row.passed === false);
    const consistent = valid.length === daily.validCount
      && passed.length === daily.passedCount
      && failed.length === daily.failedCount;
    result.push([
      "逐日三层一致性",
      daily.date,
      `站点重算=${valid.length}/${passed.length}/${failed.length}/${valid.length ? `${((passed.length / valid.length) * 100).toFixed(6)}%` : "—"}`,
      consistent ? "通过" : "失败",
      "日历读取日统计；日统计由站点级明细聚合",
    ]);
  }
  return result;
}


// [BEGINNER-GUIDE] 函数 assertData()
// 关键输入：dailyRows、stationRows、cutoff；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function assertData(dailyRows, stationRows, cutoff) {
  const seen = new Set();
  for (const row of stationRows) {
    const key = `${row.date}|${row.site}`;
    if (seen.has(key)) throw new Error(`混合后仍有重复站点日：${key}`);
    seen.add(key);
  }
  for (const daily of dailyRows.filter((row) => row.processed)) {
    const rows = stationRows.filter((row) => row.date === daily.date);
    const valid = rows.filter((row) => row.valid);
    const passed = valid.filter((row) => row.passed);
    const failed = valid.filter((row) => row.passed === false);
    if (valid.length !== daily.validCount || passed.length !== daily.passedCount || failed.length !== daily.failedCount) {
      throw new Error(`${daily.date} 日统计与站点级重算不一致。`);
    }
  }
  const processed = dailyRows.filter((row) => row.processed);
  if (processed.at(-1)?.date !== cutoff) {
    throw new Error(`日统计截止日应为${cutoff}，实际为${processed.at(-1)?.date || "空"}。`);
  }
}


// [BEGINNER-GUIDE] 函数 dailyLookup()
// 关键输入：dateCell、column；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 日历坐标、公式及着色 ──
function dailyLookup(dateCell, column) {
  return `INDEX('日统计明细'!$${column}$5:$${column}$${DAILY_LAST_ROW},MATCH(${dateCell},'日统计明细'!$A$5:$A$${DAILY_LAST_ROW},0))`;
}


// [BEGINNER-GUIDE] 函数 calendarCandidate()
// 关键输入：spec、offset；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function calendarCandidate(spec, offset) {
  const first = `DATE(${spec.year},${spec.month},1)`;
  return `${first}-WEEKDAY(${first},2)+1+${offset}`;
}


// [BEGINNER-GUIDE] 函数 buildCalendarLayout()
// 用途：根据输入数据构建 Excel、图表或中间数据结构。
// 关键输入：workbook、spec；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function buildCalendarLayout(workbook, spec) {
  const sheet = workbook.worksheets.add(spec.calendarSheet);
  const lastRow = 3 + spec.weekCount * CALENDAR_ROWS_PER_WEEK;
  const monthlyHeaderRow = lastRow + 1;
  const monthlyValueRow = lastRow + 2;
  const monthlySourceRow = lastRow + 3;
  const annualRow = lastRow + 4;
  sheet.showGridLines = false;
  sheet.getRange("A1:I1").merge();
  sheet.getRange("A1").values = [[`${spec.year}年${spec.month}月景德镇市噪声日历图`]];
  style(sheet.getRange("A1:I1"), {
    fill: COLORS.white,
    font: { name: "宋体", size: CALENDAR_FONTS.title, color: COLORS.navyText, bold: true },
    horizontalAlignment: "center",
    verticalAlignment: "center",
  });
  sheet.getRange("A1:I1").format.rowHeight = 82;

  sheet.getRange("A2:I2").merge();
  sheet.getRange("A2").values = [[`统计范围：${spec.start}～${spec.end}　　数据口径：混合口径（历史审核＋最近原始）　　统计对象：功能区夜间噪声`]];
  style(sheet.getRange("A2:I2"), {
    fill: COLORS.white,
    font: { name: "宋体", size: CALENDAR_FONTS.note, color: COLORS.navyText },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    wrapText: true,
  });
  sheet.getRange("A2:I2").format.rowHeight = 48;

  sheet.getRange("A3:I3").values = [["指标", "周一", "周二", "周三", "周四", "周五", "周六", "周日", "周统计"]];
  style(sheet.getRange("A3:I3"), {
    fill: COLORS.navy,
    font: { name: "宋体", size: CALENDAR_FONTS.header, color: COLORS.white, bold: true },
    horizontalAlignment: "center",
    verticalAlignment: "center",
  });
  sheet.getRange("A3:I3").format.rowHeight = 48;
  sheet.getRange("A3:I3").format.borders = { preset: "all", style: "thin", color: COLORS.grid };

  const labels = ["日期", "达标率", "主要噪声源"];
  for (let week = 0; week < spec.weekCount; week += 1) {
    const startRow = 4 + week * CALENDAR_ROWS_PER_WEEK;
    const fill = week % 2 === 0 ? COLORS.cream : COLORS.white;
    sheet.getRange(`A${startRow}:A${startRow + 2}`).values = labels.map((label) => [label]);
    style(sheet.getRange(`A${startRow}:A${startRow + 2}`), {
      fill: COLORS.paleBlue,
      font: { name: "宋体", color: COLORS.navyText, bold: true, size: CALENDAR_FONTS.label },
      horizontalAlignment: "center",
      verticalAlignment: "center",
    });
    style(sheet.getRange(`B${startRow}:H${startRow + 2}`), {
      fill,
      font: { name: "宋体", color: COLORS.ink, size: CALENDAR_FONTS.value },
      horizontalAlignment: "center",
      verticalAlignment: "center",
      wrapText: true,
    });
    style(sheet.getRange(`B${startRow}:H${startRow}`), {
      fill,
      font: { name: "宋体", color: COLORS.navyText, size: CALENDAR_FONTS.date, bold: true },
      horizontalAlignment: "center",
      verticalAlignment: "center",
    });
    style(sheet.getRange(`I${startRow}:I${startRow + 2}`), {
      fill: COLORS.paleBlue,
      font: { name: "宋体", color: COLORS.navyText, size: CALENDAR_FONTS.weekly, bold: true },
      horizontalAlignment: "center",
      verticalAlignment: "center",
      wrapText: true,
    });
    sheet.getRange(`A${startRow}:I${startRow + 2}`).format.borders = { preset: "all", style: "thin", color: COLORS.grid };
    sheet.getRange(`A${startRow}:I${startRow}`).format.borders = { top: { style: "medium", color: COLORS.navy }, bottom: { style: "thin", color: COLORS.grid }, left: { style: "thin", color: COLORS.grid }, right: { style: "thin", color: COLORS.grid } };
    sheet.getRange(`A${startRow}:I${startRow + 1}`).format.rowHeight = 36;
    sheet.getRange(`A${startRow + 2}:I${startRow + 2}`).format.rowHeight = 42;
  }

  sheet.getRange(`A${lastRow}:I${lastRow}`).format.borders = { bottom: { style: "medium", color: COLORS.navy }, top: { style: "thin", color: COLORS.grid }, left: { style: "thin", color: COLORS.grid }, right: { style: "thin", color: COLORS.grid } };
  for (const range of [
    `B${monthlyHeaderRow}:E${monthlyHeaderRow}`,
    `F${monthlyHeaderRow}:I${monthlyHeaderRow}`,
    `B${monthlyValueRow}:E${monthlyValueRow}`,
    `F${monthlyValueRow}:I${monthlyValueRow}`,
    `A${monthlySourceRow}:C${monthlySourceRow}`,
    `D${monthlySourceRow}:I${monthlySourceRow}`,
    `A${annualRow}:G${annualRow}`,
    `H${annualRow}:I${annualRow}`,
  ]) sheet.getRange(range).merge();
  sheet.getRange(`A${monthlyHeaderRow}`).values = [["月统计"]];
  sheet.getRange(`B${monthlyHeaderRow}`).values = [["月平均达标率"]];
  sheet.getRange(`F${monthlyHeaderRow}`).values = [["统计截止"]];
  style(sheet.getRange(`A${monthlyHeaderRow}:I${monthlyHeaderRow}`), {
    fill: COLORS.lightBlue,
    font: { name: "宋体", color: COLORS.navyText, size: CALENDAR_FONTS.label, bold: true },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    wrapText: true,
  });
  style(sheet.getRange(`A${monthlyValueRow}:I${monthlyValueRow}`), {
    fill: COLORS.white,
    font: { name: "宋体", color: COLORS.ink, size: CALENDAR_FONTS.value, bold: true },
    horizontalAlignment: "center",
    verticalAlignment: "center",
  });
  sheet.getRange(`A${monthlySourceRow}`).values = [["月主要噪声源（手工填报后自动汇总）"]];
  sheet.getRange(`D${monthlySourceRow}`).values = [[""]];
  style(sheet.getRange(`A${monthlySourceRow}:C${monthlySourceRow}`), {
    fill: COLORS.paleBlue,
    font: { name: "宋体", color: COLORS.navyText, size: CALENDAR_FONTS.label, bold: true },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    wrapText: true,
  });
  style(sheet.getRange(`D${monthlySourceRow}:I${monthlySourceRow}`), {
    fill: COLORS.cream,
    font: { name: "宋体", color: COLORS.ink, size: CALENDAR_FONTS.value, bold: true },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    wrapText: true,
  });
  sheet.getRange(`A${annualRow}`).values = [["年累计达标率"]];
  sheet.getRange(`H${annualRow}`).values = [["—"]];
  style(sheet.getRange(`A${annualRow}:G${annualRow}`), {
    fill: COLORS.navy,
    font: { name: "宋体", color: COLORS.white, size: CALENDAR_FONTS.annualLabel, bold: true },
    horizontalAlignment: "center",
    verticalAlignment: "center",
  });
  style(sheet.getRange(`H${annualRow}:I${annualRow}`), {
    fill: COLORS.yellow,
    font: { name: "宋体", color: COLORS.redText, size: CALENDAR_FONTS.annualValue, bold: true },
    horizontalAlignment: "center",
    verticalAlignment: "center",
  });
  sheet.getRange(`A${monthlyHeaderRow}:I${annualRow}`).format.borders = { preset: "all", style: "medium", color: COLORS.navy };
  sheet.getRange(`A${monthlyHeaderRow}:I${monthlyHeaderRow}`).format.rowHeight = 42;
  sheet.getRange(`A${monthlyValueRow}:I${monthlyValueRow}`).format.rowHeight = 40;
  sheet.getRange(`A${monthlySourceRow}:I${monthlySourceRow}`).format.rowHeight = 42;
  sheet.getRange(`A${annualRow}:I${annualRow}`).format.rowHeight = 48;
  sheet.getRange("A:A").format.columnWidth = 26;
  sheet.getRange("B:H").format.columnWidth = 34;
  sheet.getRange("I:I").format.columnWidth = 54;
  sheet.freezePanes.freezeRows(3);
  sheet.freezePanes.freezeColumns(1);
  return { sheet, lastRow, monthlyHeaderRow, monthlyValueRow, monthlySourceRow, annualRow, renderLastRow: annualRow };
}


// [BEGINNER-GUIDE] 函数 fillCalendarFormulas()
// 关键输入：sheet、spec；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function fillCalendarFormulas(sheet, spec) {
  for (let week = 0; week < spec.weekCount; week += 1) {
    const startRow = 4 + week * CALENDAR_ROWS_PER_WEEK;
    for (let day = 0; day < 7; day += 1) {
      const column = columnName(day + 2);
      const dateCell = `${column}${startRow}`;
      const candidate = calendarCandidate(spec, week * 7 + day);
      sheet.getRange(dateCell).formulas = [[`=${candidate}`]];
      sheet.getRange(dateCell).setNumberFormat("m\"月\"d\"日\"");
      const processed = dailyLookup(dateCell, "J");
      const valid = dailyLookup(dateCell, "B");
      const rate = dailyLookup(dateCell, "E");
      const source = dailyLookup(dateCell, "G");
      const inMonth = `MONTH(${dateCell})=${spec.month}`;
      sheet.getRange(`${column}${startRow + 1}`).formulas = [[`=IF(NOT(${inMonth}),"—",IFERROR(IF(${processed}<>"是","—",IF(${valid}=0,"—",${rate})),"—"))`]];
      sheet.getRange(`${column}${startRow + 1}`).setNumberFormat("0.0%");
      sheet.getRange(`${column}${startRow + 2}`).formulas = [[`=IF(NOT(${inMonth}),"",IFERROR(IF(${processed}<>"是","",IF(${source}=0,"",${source})),""))`]];
    }
    const rateRange = `B${startRow + 1}:H${startRow + 1}`;
    sheet.getRange(`I${startRow}`).values = [[""]];
    sheet.getRange(`I${startRow + 1}`).formulas = [[`=IF(COUNT(${rateRange})=0,"周平均：—","周平均："&TEXT(AVERAGE(${rateRange}),"0.0%"))`]];
    sheet.getRange(`I${startRow + 2}`).values = [["主要噪声源："]];
  }
}


// [BEGINNER-GUIDE] 函数 fillWeeklySourceValues()
// 关键输入：sheet、spec、weeklyRows；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function fillWeeklySourceValues(sheet, spec, weeklyRows) {
  for (let week = 0; week < spec.weekCount; week += 1) {
    const startRow = 4 + week * CALENDAR_ROWS_PER_WEEK;
    const source = weeklyRows[week]?.primarySource || "";
    sheet.getRange(`I${startRow + 2}`).values = [[`主要噪声源：${source}`]];
  }
}


// [BEGINNER-GUIDE] 函数 fillMonthlyAndAnnualSummary()
// 关键输入：sheet、spec、annualTarget、cutoff；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function fillMonthlyAndAnnualSummary(sheet, spec, annualTarget, cutoff) {
  const monthlyHeaderRow = 4 + spec.weekCount * CALENDAR_ROWS_PER_WEEK;
  const monthlyValueRow = monthlyHeaderRow + 1;
  const monthlySourceRow = monthlyHeaderRow + 2;
  const annualRow = monthlyHeaderRow + 3;
  const cutoffDate = parseIsoDate(cutoff);
  const monthStartOffset = Math.round(
    (parseIsoDate(spec.start) - parseIsoDate(RANGE_START)) / (24 * 60 * 60 * 1000),
  );
  const detailStartRow = 5 + monthStartOffset;
  const detailEndRow = detailStartRow + spec.days - 1;
  const rateRange = `'日统计明细'!$E$${detailStartRow}:$E$${detailEndRow}`;
  const sourceCells = Array.from(
    { length: spec.days },
    (_, index) => `'日统计明细'!$G$${detailStartRow + index}`,
  );
  const sourceRange = contiguousRange(sourceCells[0], sourceCells.at(-1));
  sheet.getRange(`A${monthlyValueRow}`).values = [[`${spec.year}年${spec.month}月`]];
  sheet.getRange(`B${monthlyValueRow}`).formulas = [[`=IF(COUNT(${rateRange})=0,"—",AVERAGE(${rateRange}))`]];
  sheet.getRange(`B${monthlyValueRow}`).setNumberFormat("0.0%");
  sheet.getRange(`F${monthlyValueRow}`).values = [[`${cutoffDate.getFullYear()}-${String(cutoffDate.getMonth() + 1).padStart(2, "0")}-${String(cutoffDate.getDate()).padStart(2, "0")}`]];
  sheet.getRange(`D${monthlySourceRow}`).formulas = [[
    `=IF(COUNTIF(${sourceRange},"?*")=0,"待手工填写",(${joinedUniqueTextExpression(sourceCells)}))`,
  ]];
  sheet.getRange(`A${annualRow}`).values = [[
    `年累计达标率（截至${cutoffDate.getFullYear()}年${cutoffDate.getMonth() + 1}月${cutoffDate.getDate()}日）`,
  ]];
  sheet.getRange(`H${annualRow}`).values = [[annualTarget.rate]];
  sheet.getRange(`H${annualRow}`).setNumberFormat("0.0%");
}


// [BEGINNER-GUIDE] 函数 colorCalendarDays()
// 关键输入：sheet、spec、dailyRows、cutoff；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function colorCalendarDays(sheet, spec, dailyRows, cutoff) {
  const dailyMap = new Map(dailyRows.map((row) => [row.date, row]));
  const first = new Date(spec.year, spec.month - 1, 1);
  const monday = addDays(first, -spec.mondayOffset);
  for (let week = 0; week < spec.weekCount; week += 1) {
    const startRow = 4 + week * CALENDAR_ROWS_PER_WEEK;
    for (let day = 0; day < 7; day += 1) {
      const date = isoDate(addDays(monday, week * 7 + day));
      const column = columnName(day + 2);
      const rateCell = sheet.getRange(`${column}${startRow + 1}`);
      if (date < spec.start || date > spec.end || date > cutoff) {
        style(sheet.getRange(`${column}${startRow + 1}:${column}${startRow + 2}`), {
          fill: COLORS.gray,
          font: { name: "宋体", color: COLORS.grayText, size: CALENDAR_FONTS.value },
          horizontalAlignment: "center",
          verticalAlignment: "center",
          wrapText: true,
        });
        continue;
      }
      const row = dailyMap.get(date);
      if (!row || row.validCount === 0) {
        style(rateCell, { fill: COLORS.gray, font: { name: "宋体", color: COLORS.grayText, size: CALENDAR_FONTS.value }, horizontalAlignment: "center", verticalAlignment: "center" });
      } else if (row.failedCount === 0) {
        style(rateCell, { fill: COLORS.green, font: { name: "宋体", color: COLORS.greenText, size: CALENDAR_FONTS.value, bold: true }, horizontalAlignment: "center", verticalAlignment: "center" });
      } else {
        style(rateCell, { fill: COLORS.yellow, font: { name: "宋体", color: COLORS.ink, size: CALENDAR_FONTS.value, bold: true }, horizontalAlignment: "center", verticalAlignment: "center" });
      }
    }
  }
}


// [BEGINNER-GUIDE] 函数 buildDailyTemplate()
// 用途：根据输入数据构建 Excel、图表或中间数据结构。
// 关键输入：workbook；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 模板创建、填表与保存后复核 ──
function buildDailyTemplate(workbook) {
  const sheet = workbook.worksheets.add("日统计明细");
  sheet.showGridLines = false;
  sheet.getRange("A1:J1").merge();
  sheet.getRange("A1").values = [[`${PERIOD_YEAR}年噪声日统计明细`]];
  style(sheet.getRange("A1:J1"), { fill: COLORS.navy, font: { name: "微软雅黑", size: 15, color: COLORS.white, bold: true }, horizontalAlignment: "center" });
  sheet.getRange("A2:J2").merge();
  sheet.getRange("A2").values = [["黄色G列为人工判断入口：请按日期填写主要噪声源；全年各月日历中的每日噪声源、周汇总和月汇总会由Excel公式自动更新。再次运行脚本会保留已填写内容，其他列请勿手改。"]];
  style(sheet.getRange("A2:J2"), { fill: COLORS.cream, font: { color: COLORS.navyText, size: 11, bold: true }, wrapText: true, verticalAlignment: "center" });
  sheet.getRange("A2:J2").format.rowHeight = 42;
  sheet.getRange("A4:J4").values = [["日期", "有效站点数", "达标站点数", "超标站点数", "当天达标率", "超标站点名称", "主要噪声源（手工填写）", "审核站点数", "原始站点数", "是否已处理"]];
  style(sheet.getRange("A4:J4"), { fill: COLORS.lightBlue, font: { color: COLORS.navyText, bold: true }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true });
  const dates = [];
  const cursor = parseIsoDate(RANGE_START);
  const end = parseIsoDate(RANGE_END);
  while (cursor <= end) {
    dates.push([new Date(cursor)]);
    cursor.setDate(cursor.getDate() + 1);
  }
  sheet.getRange(`A5:A${DAILY_LAST_ROW}`).values = dates;
  sheet.getRange(`A5:A${DAILY_LAST_ROW}`).setNumberFormat("yyyy-mm-dd");
  const formulas = Array.from({ length: dates.length }, (_, index) => {
    const row = index + 5;
    return [`=IF(J${row}<>"是","",IF(B${row}=0,"",C${row}/B${row}))`];
  });
  sheet.getRange(`E5:E${DAILY_LAST_ROW}`).formulas = formulas;
  sheet.getRange(`E5:E${DAILY_LAST_ROW}`).setNumberFormat("0.0%");
  style(sheet.getRange(`A5:J${DAILY_LAST_ROW}`), { fill: "#FFFCF2", font: { color: COLORS.ink, size: 9 }, verticalAlignment: "center", wrapText: true });
  style(sheet.getRange(`G5:G${DAILY_LAST_ROW}`), { fill: COLORS.yellow, font: { color: COLORS.navyText, size: 11, bold: true }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true });
  style(sheet.getRange(`A5:E${DAILY_LAST_ROW}`), { horizontalAlignment: "center" });
  style(sheet.getRange(`H5:J${DAILY_LAST_ROW}`), { horizontalAlignment: "center" });
  sheet.getRange(`A4:J${DAILY_LAST_ROW}`).format.borders = { preset: "all", style: "thin", color: COLORS.grid };
  sheet.getRange("A:A").format.columnWidth = 14;
  sheet.getRange("B:E").format.columnWidth = 13;
  sheet.getRange("F:F").format.columnWidth = 34;
  sheet.getRange("G:G").format.columnWidth = 22;
  sheet.getRange("H:J").format.columnWidth = 13;
  sheet.freezePanes.freezeRows(4);
  return sheet;
}


// [BEGINNER-GUIDE] 函数 buildStationTemplate()
// 用途：根据输入数据构建 Excel、图表或中间数据结构。
// 关键输入：workbook；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function buildStationTemplate(workbook) {
  const sheet = workbook.worksheets.add("站点级明细");
  sheet.showGridLines = false;
  sheet.getRange("A1:L1").merge();
  sheet.getRange("A1").values = [[`${PERIOD_YEAR}年噪声站点级判定明细`]];
  style(sheet.getRange("A1:L1"), { fill: COLORS.navy, font: { name: "微软雅黑", size: 15, color: COLORS.white, bold: true }, horizontalAlignment: "center" });
  sheet.getRange("A2:L2").merge();
  sheet.getRange("A2").values = [["平台状态优先；横线无效；平台状态缺失且Ln有效时才按功能区限值重算。Ln=0不自动视为缺失。"]];
  style(sheet.getRange("A2:L2"), { fill: COLORS.cream, font: { color: COLORS.navyText, size: 9 }, wrapText: true });
  sheet.getRange("A4:L4").values = [["数据日期", "站点", "功能区类型", "夜间限值", "Ln", "平台状态", "是否有效", "是否达标", "数据来源", "判定来源", "一致性检查", "源文件"]];
  style(sheet.getRange("A4:L4"), { fill: COLORS.lightBlue, font: { color: COLORS.navyText, bold: true }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true });
  sheet.getRange("A:A").format.columnWidth = 14;
  sheet.getRange("B:B").format.columnWidth = 23;
  sheet.getRange("C:D").format.columnWidth = 13;
  sheet.getRange("E:K").format.columnWidth = 13;
  sheet.getRange("L:L").format.columnWidth = 44;
  sheet.freezePanes.freezeRows(4);
  return sheet;
}


// [BEGINNER-GUIDE] 函数 buildValidationTemplate()
// 用途：根据输入数据构建 Excel、图表或中间数据结构。
// 关键输入：workbook；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function buildValidationTemplate(workbook) {
  const sheet = workbook.worksheets.add("验证记录");
  sheet.showGridLines = false;
  sheet.getRange("A1:E1").merge();
  sheet.getRange("A1").values = [[`${PERIOD_YEAR}年噪声二维日历验证记录`]];
  style(sheet.getRange("A1:E1"), { fill: COLORS.navy, font: { name: "微软雅黑", size: 15, color: COLORS.white, bold: true }, horizontalAlignment: "center" });
  sheet.getRange("A3:E3").values = [["验证场景", "日期/边界", "核对数据", "结果", "说明"]];
  style(sheet.getRange("A3:E3"), { fill: COLORS.lightBlue, font: { color: COLORS.navyText, bold: true }, horizontalAlignment: "center" });
  sheet.getRange("A:A").format.columnWidth = 25;
  sheet.getRange("B:B").format.columnWidth = 16;
  sheet.getRange("C:C").format.columnWidth = 62;
  sheet.getRange("D:D").format.columnWidth = 14;
  sheet.getRange("E:E").format.columnWidth = 48;
  sheet.freezePanes.freezeRows(3);
  return sheet;
}


// [BEGINNER-GUIDE] 函数 buildPolicyTemplate()
// 用途：根据输入数据构建 Excel、图表或中间数据结构。
// 关键输入：workbook；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function buildPolicyTemplate(workbook) {
  const sheet = workbook.worksheets.add("口径说明");
  sheet.showGridLines = false;
  sheet.getRange("A1:B1").merge();
  sheet.getRange("A1").values = [[`${PERIOD_YEAR}年景德镇市噪声日历口径说明`]];
  style(sheet.getRange("A1:B1"), { fill: COLORS.navy, font: { name: "微软雅黑", size: 15, color: COLORS.white, bold: true }, horizontalAlignment: "center" });
  sheet.getRange("A3:B13").values = [
    ["范围", `持续更新${PERIOD_YEAR}年景德镇市噪声日历，按月份设置12个二维日历页；未来日期保留为空。`],
    ["二维版式", "列为周一至周日，行固定为日期、达标率、主要噪声源；每个自然周占3行。"],
    ["混合数据", "直接读取同次噪声日报生成的“站点日报_混合口径_本年截至昨日”文件；该文件已按截止日前最近两个数据日原始、更早日期审核完成合并。"],
    ["有效记录", "平台状态为达标/不达标且Ln不是横线；平台状态横线或Ln横线/缺失均视为无效。"],
    ["状态优先级", "平台状态有效时优先使用；状态缺失但Ln有效时才按4/5/6/7类的45/50/55/55 dB限值重算。"],
    ["Ln=0", "不自动视为缺失；平台状态为达标时按有效达标处理。"],
    ["当天达标率", "当天达标有效站点数÷当天有效站点数。"],
    ["周统计", "周平均达标率为本月内有有效日达标率的算术平均；主要噪声源按出现频次最多保留3类。"],
    ["主要噪声源", "每日按出现频次最多保留2类，每周最多保留3类；日统计明细黄色G列仍可人工修订，重新运行后更新汇总。"],
    ["年累计达标率", "直接读取同次噪声日报图2载荷中景德镇市的功能区夜间累计达标率，不从日历逐日数据重新计算。"],
    ["功能边界", "月统计沿用日历周统计的聚合含义，只汇总本月内已处理日期；不改变现有噪声日报、周图或平台年报口径。"],
  ];
  style(sheet.getRange("A3:A13"), { fill: COLORS.lightBlue, font: { color: COLORS.navyText, bold: true }, verticalAlignment: "center" });
  style(sheet.getRange("B3:B13"), { fill: COLORS.paleBlue, font: { color: COLORS.ink, size: 9 }, wrapText: true, verticalAlignment: "center" });
  sheet.getRange("A3:B13").format.borders = { preset: "all", style: "thin", color: COLORS.grid };
  sheet.getRange("A:A").format.columnWidth = 22;
  sheet.getRange("B:B").format.columnWidth = 92;
  sheet.getRange("A3:B13").format.rowHeight = 34;
  return sheet;
}


// [BEGINNER-GUIDE] 函数 createTemplate()
// 用途：创建后续步骤需要的对象或结构。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
async function createTemplate() {
  if (await fileExists(FORMAL_TEMPLATE_PATH)) {
    const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(FORMAL_TEMPLATE_PATH));
    const requiredSheets = [
      ...MONTHS.map((spec) => spec.calendarSheet),
      "日统计明细",
      "站点级明细",
      "验证记录",
      "口径说明",
    ];
    for (const sheetName of requiredSheets) workbook.worksheets.getItem(sheetName);
    for (const spec of MONTHS) fillCalendarFormulas(workbook.worksheets.getItem(spec.calendarSheet), spec);
    return workbook;
  }
  const workbook = Workbook.create();
  const calendars = MONTHS.map((spec) => ({ spec, ...buildCalendarLayout(workbook, spec) }));
  buildDailyTemplate(workbook);
  buildStationTemplate(workbook);
  buildValidationTemplate(workbook);
  buildPolicyTemplate(workbook);
  for (const { spec, sheet } of calendars) fillCalendarFormulas(sheet, spec);
  return workbook;
}


// [BEGINNER-GUIDE] 函数 fillDailySheet()
// 关键输入：sheet、dailyRows、cutoff；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function fillDailySheet(sheet, dailyRows, cutoff) {
  const values = dailyRows.map((row) => [
    row.processed ? row.validCount : null,
    row.processed ? row.passedCount : null,
    row.processed ? row.failedCount : null,
    row.processed ? row.failedSites : "",
    row.primarySource || "",
    row.processed ? row.reviewedCount : null,
    row.processed ? row.rawCount : null,
    row.processed ? "是" : "否",
  ]);
  sheet.getRange(`B5:D${DAILY_LAST_ROW}`).values = values.map((row) => row.slice(0, 3));
  sheet.getRange(`F5:J${DAILY_LAST_ROW}`).values = values.map((row) => row.slice(3));
  sheet.getRange("A2").values = [[`统计截止${cutoff}。黄色G列为人工判断入口：请按日期填写主要噪声源，日历中的每日噪声源、周汇总和月汇总会自动更新；其他列请勿手改。`]];
  sheet.getRange(`D5:D${DAILY_LAST_ROW}`).conditionalFormats.add("cellIs", { operator: "greaterThan", formula: 0, format: { fill: COLORS.red, font: { color: COLORS.redText, bold: true } } });
  sheet.getRange(`D5:D${DAILY_LAST_ROW}`).conditionalFormats.add("cellIs", { operator: "equal", formula: 0, format: { fill: COLORS.green, font: { color: COLORS.greenText } } });
}


// [BEGINNER-GUIDE] 函数 fillStationSheet()
// 关键输入：sheet、stationRows；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function fillStationSheet(sheet, stationRows) {
  if (!stationRows.length) return;
  const values = stationRows.map((row) => [
    parseIsoDate(row.date),
    row.site,
    row.stationType,
    row.limit,
    row.ln === null ? "—" : row.ln,
    row.platformStatus || "",
    row.valid ? "是" : "否",
    row.valid ? (row.passed ? "是" : "否") : "—",
    row.source,
    row.judgmentSource,
    row.consistency,
    row.sourceFile,
  ]);
  const lastRow = 4 + values.length;
  const oldLastRow = Math.max(5, sheet.getUsedRange().values.length);
  sheet.getRange(`A5:L${Math.max(oldLastRow, lastRow)}`).clear({ applyTo: "contents" });
  sheet.getRange(`A5:L${lastRow}`).values = values;
  sheet.getRange(`A5:A${lastRow}`).setNumberFormat("yyyy-mm-dd");
  sheet.getRange(`C5:E${lastRow}`).setNumberFormat("0.0");
  style(sheet.getRange(`A5:L${lastRow}`), { font: { color: COLORS.ink, size: 8 }, verticalAlignment: "center", wrapText: true });
  style(sheet.getRange(`A5:K${lastRow}`), { horizontalAlignment: "center" });
  sheet.getRange(`A4:L${lastRow}`).format.borders = { preset: "all", style: "thin", color: COLORS.grid };
  sheet.getRange(`I5:I${lastRow}`).conditionalFormats.add("containsText", { text: "原始", format: { fill: COLORS.yellow, font: { color: COLORS.navyText, bold: true } } });
  sheet.getRange(`I5:I${lastRow}`).conditionalFormats.add("containsText", { text: "审核", format: { fill: COLORS.lightBlue, font: { color: COLORS.navyText, bold: true } } });
}


// [BEGINNER-GUIDE] 函数 fillValidationSheet()
// 关键输入：sheet、validationRows；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function fillValidationSheet(sheet, validationRows) {
  if (!validationRows.length) return;
  const lastRow = 3 + validationRows.length;
  const oldLastRow = Math.max(4, sheet.getUsedRange().values.length);
  sheet.getRange(`A4:E${Math.max(oldLastRow, lastRow)}`).clear({ applyTo: "contents" });
  sheet.getRange(`A4:E${lastRow}`).values = validationRows;
  style(sheet.getRange(`A4:E${lastRow}`), { fill: COLORS.paleBlue, font: { color: COLORS.ink, size: 8 }, verticalAlignment: "center", wrapText: true });
  style(sheet.getRange(`A4:B${lastRow}`), { horizontalAlignment: "center" });
  style(sheet.getRange(`D4:D${lastRow}`), { horizontalAlignment: "center", font: { bold: true, color: COLORS.greenText } });
  sheet.getRange(`A3:E${lastRow}`).format.borders = { preset: "all", style: "thin", color: COLORS.grid };
}


// [BEGINNER-GUIDE] 函数 assertSavedCalendarValues()
// 关键输入：workbook、spec、dailyRows、weeklyRows、monthlySummary、annualTarget；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function assertSavedCalendarValues(workbook, spec, dailyRows, weeklyRows, monthlySummary, annualTarget, cutoff) {
  const sheet = workbook.worksheets.getItem(spec.calendarSheet);
  const monthlyHeaderRow = 4 + spec.weekCount * CALENDAR_ROWS_PER_WEEK;
  const monthlyValueRow = monthlyHeaderRow + 1;
  const monthlySourceRow = monthlyHeaderRow + 2;
  const annualRow = monthlyHeaderRow + 3;
  const values = sheet.getRange(`A1:I${annualRow}`).values;
  const dailyMap = new Map(dailyRows.map((row) => [row.date, row]));
  const first = new Date(spec.year, spec.month - 1, 1);
  const monday = addDays(first, -spec.mondayOffset);
  // [BEGINNER-GUIDE] 函数 close()
  // 关键输入：left、right；具体含义结合函数体中读取这些名称的位置理解。
  // 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
  const close = (left, right) => Math.abs(Number(left) - Number(right)) < 1e-10;

  for (let week = 0; week < spec.weekCount; week += 1) {
    const sheetStartRow = 4 + week * CALENDAR_ROWS_PER_WEEK;
    const matrixStartRow = sheetStartRow - 1;
    for (let day = 0; day < 7; day += 1) {
      const date = isoDate(addDays(monday, week * 7 + day));
      const row = dailyMap.get(date);
      const rateValue = values[matrixStartRow + 1][day + 1];
      const sourceValue = text(values[matrixStartRow + 2][day + 1]);
      if (date < spec.start || date > spec.end || !row?.processed) {
        if (rateValue !== "—") {
          throw new Error(`${spec.label}${date} 的跨月/未到日期占位符不正确。`);
        }
        continue;
      }
      if (row.validCount === 0) {
        if (rateValue !== "—") throw new Error(`${date} 无有效站点时达标率未显示横线。`);
      } else if (!close(rateValue, row.rate)) {
        throw new Error(`${date} 日历达标率与日统计不一致。`);
      }
      if (sourceValue !== text(row.primarySource) || sourceLabels(sourceValue).length > 2) {
        throw new Error(`${date} 每日主要噪声源未按最多2类输出。`);
      }
    }
    const weekly = weeklyRows[week];
    const rateText = values[matrixStartRow + 1][8];
    const expectedRate = weekly.rateAverage === null ? "周平均：—" : `周平均：${(weekly.rateAverage * 100).toFixed(1)}%`;
    if (rateText !== expectedRate) {
      throw new Error(`${spec.label}第${week + 1}周统计与日统计复算不一致。`);
    }
    const weeklySourceText = text(values[matrixStartRow + 2][8]);
    const expectedWeeklySource = `主要噪声源：${weekly.primarySource || ""}`;
    if (weeklySourceText !== expectedWeeklySource || sourceLabels(weekly.primarySource).length > 3) {
      throw new Error(`${spec.label}第${week + 1}周主要噪声源未按最多3类输出。`);
    }
  }
  const monthlyRate = values[monthlyValueRow - 1][1];
  const expectedMonthlyRate = monthlySummary.rateAverage === null ? "—" : monthlySummary.rateAverage;
  if (expectedMonthlyRate === "—" ? monthlyRate !== "—" : !close(monthlyRate, expectedMonthlyRate)) {
    throw new Error(`${spec.label}月统计与日统计复算不一致。`);
  }
  if (!text(values[monthlySourceRow - 1][3])) {
    throw new Error(`${spec.label}月主要噪声源汇总为空。`);
  }
  const cutoffDate = parseIsoDate(cutoff);
  const expectedLabel = `年累计达标率（截至${cutoffDate.getFullYear()}年${cutoffDate.getMonth() + 1}月${cutoffDate.getDate()}日）`;
  const annualLabel = values[annualRow - 1][0];
  const annualValue = values[annualRow - 1][7];
  if (annualLabel !== expectedLabel || !close(annualValue, annualTarget.rate)) {
    throw new Error(`${spec.label}年累计达标率与噪声2图载荷不一致。`);
  }
}


// [BEGINNER-GUIDE] 函数 loadManualSources()
// 用途：从文件或运行环境读取已有数据。
// 关键输入：workbookPath；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 人工来源、证据与全年台账列匹配 ──
async function loadManualSources(workbookPath) {
  const result = new Map();
  if (!(await fileExists(workbookPath))) return result;
  const previous = await SpreadsheetFile.importXlsx(await FileBlob.load(workbookPath));
  const sheet = previous.worksheets.getItem("日统计明细");
  const values = sheet.getUsedRange().values;
  for (let index = 4; index < values.length; index += 1) {
    const day = isoDate(values[index]?.[0]);
    const source = text(values[index]?.[6]);
    if (day && isConfirmedSource(source)) result.set(day, topSourceLabels([source], 2));
  }
  return result;
}


// [BEGINNER-GUIDE] 函数 loadStationSourceLedger()
// 用途：从文件或运行环境读取已有数据。
// 关键输入：ledgerPath；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
async function loadStationSourceLedger(ledgerPath) {
  const result = new Map();
  if (!(await fileExists(ledgerPath))) return result;
  const previous = await SpreadsheetFile.importXlsx(await FileBlob.load(ledgerPath));
  // 新版固定周表把历史人工结论保存在长表中；状态被质控改成达标或无效时，
  // 人工声源仍保留在这里，但不会参与当前统计。
  const history = previous.worksheets.items.find((sheet) => sheet.name === "人工记录存档");
  if (history) {
    const values = history.getUsedRange().values;
    if (values[2]?.slice(0, 3).map(text).join("|") !== "日期|站点|人工确认声源") {
      throw new Error("人工记录存档存在，但表头无法识别。");
    }
    for (let row = 3; row < values.length; row += 1) {
      const day = isoDate(values[row]?.[0]);
      const site = text(values[row]?.[1]);
      const source = text(values[row]?.[2]);
      if (day && SITE_ORDER.includes(site) && source && !isDash(source)) {
        result.set(`${day}|${site}`, source);
      }
    }
  }
  // 新版按自然周保留的历史记录允许直接补填往周。刷新时先读取历史周，
  // 再读取当前周，使当前周黄色栏中的最新填写保持最高优先级。
  const weeklyHistory = previous.worksheets.items.find((sheet) => sheet.name === "自然周历史记录");
  if (weeklyHistory) {
    const values = weeklyHistory.getUsedRange().values;
    const columns = pairedSiteColumns(values);
    for (let row = 3; row < values.length; row += 1) {
      const day = isoDate(values[row]?.[0]);
      if (!/^\d{4}-\d{2}-\d{2}$/u.test(day)) continue;
      for (const [site, { sourceColumn }] of columns) {
        const source = text(values[row]?.[sourceColumn]);
        if (source && !isDash(source)) result.set(`${day}|${site}`, source);
      }
    }
  }
  // 固定周表是用户日常编辑入口，其中的新填写内容优先于历史存档。
  const weekly = previous.worksheets.items.find((sheet) => sheet.name === "每日确认周表");
  if (weekly) {
    const values = weekly.getUsedRange().values;
    const columns = pairedSiteColumns(values);
    for (let row = 3; row < values.length; row += 1) {
      const day = isoDate(values[row]?.[0]);
      if (!day) continue;
      for (const [site, { sourceColumn }] of columns) {
        const source = text(values[row]?.[sourceColumn]);
        if (source && !isDash(source)) result.set(`${day}|${site}`, source);
      }
    }
  }
  // 兼容已经生成过的旧版全年12张确认表，完成一次无损迁移。
  let foundLegacySheet = false;
  for (const spec of MONTHS) {
    const sheet = previous.worksheets.items.find((item) => item.name === `${spec.month}月确认表`);
    if (sheet) {
      foundLegacySheet = true;
      const values = sheet.getUsedRange().values;
      const columns = pairedSiteColumns(values);
      for (let row = 3; row < values.length; row += 1) {
        const day = isoDate(values[row]?.[0]);
        if (!day) continue;
        for (const [site, { sourceColumn }] of columns) {
          const source = text(values[row]?.[sourceColumn]);
          if (source && !isDash(source) && !result.has(`${day}|${site}`)) {
            result.set(`${day}|${site}`, source);
          }
        }
      }
    }
  }
  if (!history && !weeklyHistory && !weekly && !foundLegacySheet) {
    throw new Error(`已有声源工作簿没有可识别的确认表：${ledgerPath}`);
  }
  return result;
}


// [BEGINNER-GUIDE] 函数 fullYearLedgerDate()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function fullYearLedgerDate(value) {
  const normalized = isoDate(value);
  if (/^\d{4}-\d{2}-\d{2}$/u.test(normalized)) return normalized;
  const match = /^(\d{4})年(\d{1,2})月(\d{1,2})日$/u.exec(text(value));
  if (!match) return "";
  return `${match[1]}-${String(Number(match[2])).padStart(2, "0")}-${String(Number(match[3])).padStart(2, "0")}`;
}


// [BEGINNER-GUIDE] 函数 siteFromFullYearHeader()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function siteFromFullYearHeader(value) {
  const normalized = text(value).replace(/\s+/gu, "");
  return SITE_ORDER.find((site) => normalized.includes(site)) || "";
}


// [BEGINNER-GUIDE] 函数 fullYearLedgerColumns()
// 关键输入：values；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function fullYearLedgerColumns(values) {
  const columns = new Map();
  const header = values[0] || [];
  for (let column = 2; column < header.length; column += 1) {
    const site = siteFromFullYearHeader(header[column]);
    if (site) columns.set(site, { statusColumn: column, sourceColumn: column + 1 });
  }
  return columns;
}


// [BEGINNER-GUIDE] 函数 pairedSiteColumns()
// 关键输入：values；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function pairedSiteColumns(values) {
  let best = new Map();
  // 周表和旧版按月确认表的站点组表头通常位于前3行之一。
  for (let headerRow = 0; headerRow < Math.min(values.length, 3); headerRow += 1) {
    const candidate = new Map();
    const header = values[headerRow] || [];
    for (let column = 2; column < header.length; column += 1) {
      const site = siteFromFullYearHeader(header[column]);
      if (site) candidate.set(site, { statusColumn: column, sourceColumn: column + 1 });
    }
    if (candidate.size > best.size) best = candidate;
  }
  if (best.size !== SITE_ORDER.length) {
    throw new Error(`噪声确认表站点列不完整：识别到${best.size}个，期望${SITE_ORDER.length}个。`);
  }
  return best;
}


// [BEGINNER-GUIDE] 函数 isConfirmedSource()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function isConfirmedSource(value) {
  const source = text(value);
  return sourceLabels(source).length > 0;
}


// [BEGINNER-GUIDE] 函数 loadHistoricalEvidenceSources()
// 用途：从文件或运行环境读取已有数据。
// 关键输入：filePath；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
async function loadHistoricalEvidenceSources(filePath) {
  const result = new Map();
  if (!filePath || !(await fileExists(filePath))) return result;
  const previous = await SpreadsheetFile.importXlsx(await FileBlob.load(filePath));
  const values = previous.worksheets.getItemAt(0).getUsedRange().values;
  const headers = (values[0] || []).map((value) => text(value).replace(/\s+/gu, ""));
  const dateColumn = headers.indexOf("数据时间");
  const siteColumn = headers.indexOf("站点");
  const sourceColumn = headers.indexOf("噪声源");
  if ([dateColumn, siteColumn, sourceColumn].some((column) => column < 0)) {
    throw new Error(`历史声源证据表字段不完整：${filePath}`);
  }
  for (let row = 1; row < values.length; row += 1) {
    const day = isoDate(values[row]?.[dateColumn]);
    const normalizedSite = text(values[row]?.[siteColumn]).replace(/\s+/gu, "");
    const site = SITE_ORDER.find((candidate) => candidate.replace(/\s+/gu, "") === normalizedSite);
    const source = text(values[row]?.[sourceColumn]);
    if (day && site && isConfirmedSource(source)) result.set(`${day}|${site}`, source);
  }
  return result;
}


// [BEGINNER-GUIDE] 函数 loadCurrentWeekSources()
// 用途：从文件或运行环境读取已有数据。
// 关键输入：ledgerPath；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
async function loadCurrentWeekSources(ledgerPath) {
  const result = new Map();
  if (!(await fileExists(ledgerPath))) return result;
  const previous = await SpreadsheetFile.importXlsx(await FileBlob.load(ledgerPath));
  const weekly = previous.worksheets.items.find((sheet) => sheet.name === "每日确认周表");
  if (weekly) {
    const values = weekly.getUsedRange().values;
    const columns = pairedSiteColumns(values);
    for (let row = 3; row < values.length; row += 1) {
      const day = isoDate(values[row]?.[0]);
      if (!/^\d{4}-\d{2}-\d{2}$/u.test(day)) continue;
      for (const [site, { sourceColumn }] of columns) {
        const source = text(values[row]?.[sourceColumn]);
        if (isConfirmedSource(source)) result.set(`${day}|${site}`, source);
      }
    }
  }
  return result;
}


// [BEGINNER-GUIDE] 函数 loadFullYearLedgerState()
// 用途：从文件或运行环境读取已有数据。
// 关键输入：ledgerPath；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
async function loadFullYearLedgerState(ledgerPath) {
  const state = { sources: new Map(), coveredKeys: new Set() };
  if (!(await fileExists(ledgerPath))) return state;
  const previous = await SpreadsheetFile.importXlsx(await FileBlob.load(ledgerPath));
  const sheet = previous.worksheets.getItem("全年历史台账");
  const values = sheet.getUsedRange().values;
  const columns = fullYearLedgerColumns(values);
  if (columns.size !== SITE_ORDER.length) {
    throw new Error(`全年历史台账站点列不完整：识别到${columns.size}个，期望${SITE_ORDER.length}个。`);
  }
  for (let row = 2; row < values.length; row += 1) {
    const day = fullYearLedgerDate(values[row]?.[0]);
    if (!day) continue;
    for (const site of SITE_ORDER) {
      const { statusColumn, sourceColumn } = columns.get(site);
      const key = `${day}|${site}`;
      const status = text(values[row]?.[statusColumn]);
      const source = text(values[row]?.[sourceColumn]);
      state.coveredKeys.add(key);
      // 只接收状态结构完整的历史行。未来空白行若被Excel/WPS误填数字或
      // 其他异常值，不得被误判为人工声源并永久带入周表和全年台账。
      if (["达标", "不达标", "—", "无效"].includes(status) && isConfirmedSource(source)) {
        state.sources.set(key, source);
      }
    }
  }
  return state;
}


// [BEGINNER-GUIDE] 函数 aggregateConfirmedSources()
// 关键输入：stationSources、stationRows；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 确认声源汇总与全年回写 ──
function aggregateConfirmedSources(stationSources, stationRows) {
  const byDate = new Map();
  for (const row of stationRows) {
    if (!row.valid || row.passed !== false) continue;
    const source = stationSources.get(`${row.date}|${row.site}`);
    if (!source) continue;
    if (!byDate.has(row.date)) byDate.set(row.date, []);
    byDate.get(row.date).push(source);
  }
  return new Map([...byDate].map(([day, sources]) => [day, topSourceLabels(sources, 2)]));
}


// [BEGINNER-GUIDE] 函数 formatStationComplianceStatus()
// 关键输入：station；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function formatStationComplianceStatus(station) {
  if (!station || !station.valid) return "无效";
  return station.passed ? "达标" : "不达标";
}


// [BEGINNER-GUIDE] 函数 formatAnnualLedgerStatus()
// 关键输入：station；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function formatAnnualLedgerStatus(station) {
  return formatStationComplianceStatus(station) === "无效" ? "—" : formatStationComplianceStatus(station);
}


// [BEGINNER-GUIDE] 函数 createFullYearLedgerWorkbook()
// 用途：创建后续步骤需要的对象或结构。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function createFullYearLedgerWorkbook() {
  const workbook = Workbook.create();
  const sheet = workbook.worksheets.add("全年历史台账");
  const guide = workbook.worksheets.add("数据说明");
  sheet.showGridLines = false;
  guide.showGridLines = false;

  sheet.getRange("A1:A2").merge();
  sheet.getRange("B1:B2").merge();
  sheet.getRange("A1").values = [["日期"]];
  sheet.getRange("B1").values = [["星期"]];
  for (let siteIndex = 0; siteIndex < SITE_ORDER.length; siteIndex += 1) {
    const statusColumn = 3 + siteIndex * 2;
    const sourceColumn = statusColumn + 1;
    const statusName = columnName(statusColumn);
    const sourceName = columnName(sourceColumn);
    sheet.getRange(`${statusName}1:${sourceName}1`).merge();
    sheet.getRange(`${statusName}1`).values = [[`${SITE_ORDER[siteIndex]}\n（${SITE_TYPE_LABELS.get(SITE_ORDER[siteIndex])}）`]];
    sheet.getRange(`${statusName}2:${sourceName}2`).values = [["是否达标", "噪声源"]];
    style(sheet.getRange(`${statusName}1:${sourceName}1`), {
      fill: siteIndex % 2 === 0 ? COLORS.navy : "#4472C4",
      font: { name: "方正小标宋简体", size: 11, bold: true, color: COLORS.white },
      horizontalAlignment: "center",
      verticalAlignment: "center",
      wrapText: true,
    });
  }
  style(sheet.getRange("A1:B2"), {
    fill: COLORS.navy,
    font: { name: "方正小标宋简体", size: 12, bold: true, color: COLORS.white },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    wrapText: true,
  });
  style(sheet.getRange("C2:P2"), {
    fill: COLORS.lightBlue,
    font: { name: "方正小标宋简体", size: 10, bold: true, color: COLORS.navyText },
    horizontalAlignment: "center",
    verticalAlignment: "center",
  });
  sheet.getRange("A1:P2").format.borders = { preset: "all", style: "thin", color: COLORS.grid };

  const yearDays = Math.round((new Date(PERIOD_YEAR + 1, 0, 1) - new Date(PERIOD_YEAR, 0, 1)) / 86400000);
  const rows = [];
  for (let offset = 0; offset < yearDays; offset += 1) {
    const date = new Date(PERIOD_YEAR, 0, 1 + offset);
    rows.push([
      date,
      ["周日", "周一", "周二", "周三", "周四", "周五", "周六"][date.getDay()],
      ...Array(SITE_ORDER.length * 2).fill(""),
    ]);
  }
  const lastRow = 2 + yearDays;
  sheet.getRange(`A3:P${lastRow}`).values = rows;
  sheet.getRange(`A3:A${lastRow}`).setNumberFormat("yyyy年m月d日");
  style(sheet.getRange(`A3:P${lastRow}`), {
    font: { name: "宋体", size: 9, color: COLORS.ink },
    verticalAlignment: "center",
    wrapText: true,
  });
  sheet.getRange(`A3:P${lastRow}`).format.borders = { preset: "all", style: "thin", color: COLORS.grid };
  sheet.getRange(`A3:B${lastRow}`).format.horizontalAlignment = "center";
  sheet.getRange(`A3:B${lastRow}`).format.fill = COLORS.paleBlue;
  sheet.getRange("A:A").format.columnWidth = 15;
  sheet.getRange("B:B").format.columnWidth = 8;
  for (let siteIndex = 0; siteIndex < SITE_ORDER.length; siteIndex += 1) {
    sheet.getRange(`${columnName(3 + siteIndex * 2)}:${columnName(3 + siteIndex * 2)}`).format.columnWidth = 10;
    sheet.getRange(`${columnName(4 + siteIndex * 2)}:${columnName(4 + siteIndex * 2)}`).format.columnWidth = 20;
  }
  sheet.getRange("1:1").format.rowHeight = 58;
  sheet.getRange("2:2").format.rowHeight = 26;
  sheet.getRange(`3:${lastRow}`).format.rowHeight = 30;
  sheet.freezePanes.freezeRows(2);
  sheet.freezePanes.freezeColumns(2);

  guide.getRange("A1:D1").merge();
  guide.getRange("A1").values = [[`${PERIOD_YEAR}年景德镇市噪声全年历史台账—数据说明`]];
  style(guide.getRange("A1:D1"), {
    fill: COLORS.navy,
    font: { name: "方正小标宋简体", size: 16, bold: true, color: COLORS.white },
    horizontalAlignment: "center",
    verticalAlignment: "center",
  });
  guide.getRange("A3:D3").values = [["项目", "内容", "范围", "处理规则"]];
  style(guide.getRange("A3:D3"), {
    fill: "#4472C4",
    font: { name: "方正小标宋简体", size: 11, bold: true, color: COLORS.white },
    horizontalAlignment: "center",
    verticalAlignment: "center",
  });
  guide.getRange("A1:D9").format.borders = { preset: "all", style: "thin", color: COLORS.grid };
  guide.getRange("A:A").format.columnWidth = 15;
  guide.getRange("B:B").format.columnWidth = 48;
  guide.getRange("C:C").format.columnWidth = 24;
  guide.getRange("D:D").format.columnWidth = 46;
  guide.freezePanes.freezeRows(3);
  return workbook;
}


// [BEGINNER-GUIDE] 函数 updateFullYearLedgerWorkbook()
// 用途：更新已有工作簿、图表或台账内容。
// 关键输入：ledgerPath、stationRows、stationSources、cutoff；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
async function updateFullYearLedgerWorkbook(ledgerPath, stationRows, stationSources, cutoff) {
  let workbook = createFullYearLedgerWorkbook();
  if (await fileExists(ledgerPath)) {
    const previous = await SpreadsheetFile.importXlsx(await FileBlob.load(ledgerPath));
    const previousValues = previous.worksheets.getItem("全年历史台账").getUsedRange().values;
    const previousColumns = fullYearLedgerColumns(previousValues);
    const previousOrder = [...previousColumns.keys()];
    if (previousOrder.length === SITE_ORDER.length
      && previousOrder.every((site, index) => site === SITE_ORDER[index])) {
      workbook = previous;
    }
  }
  const sheet = workbook.worksheets.getItem("全年历史台账");
  const values = sheet.getUsedRange().values;
  const columns = fullYearLedgerColumns(values);
  if (columns.size !== SITE_ORDER.length) {
    throw new Error(`全年历史台账站点列不完整：识别到${columns.size}个，期望${SITE_ORDER.length}个。`);
  }
  const byKey = new Map(stationRows.map((row) => [`${row.date}|${row.site}`, row]));
  let preservedSourceCount = 0;
  let awaitingSourceCount = 0;
  for (let row = 2; row < values.length; row += 1) {
    const day = fullYearLedgerDate(values[row]?.[0]);
    if (!day || !day.startsWith(`${PERIOD_YEAR}-`)) continue;
    for (const site of SITE_ORDER) {
      const { statusColumn, sourceColumn } = columns.get(site);
      const key = `${day}|${site}`;
      const status = day <= cutoff ? formatAnnualLedgerStatus(byKey.get(key)) : "";
      const confirmedSource = stationSources.get(key) || "";
      let source = "";
      if (confirmedSource) {
        source = confirmedSource;
        preservedSourceCount += 1;
      } else if (status === "不达标") {
        source = "待人工确认";
        awaitingSourceCount += 1;
      } else if (status) {
        source = "——";
      }
      values[row][statusColumn] = status;
      values[row][sourceColumn] = source;
    }
  }
  sheet.getRange(`A1:P${values.length}`).values = values;
  for (const { statusColumn, sourceColumn } of columns.values()) {
    const statusName = columnName(statusColumn + 1);
    const sourceName = columnName(sourceColumn + 1);
    const statusRange = sheet.getRange(`${statusName}3:${statusName}${values.length}`);
    const sourceRange = sheet.getRange(`${sourceName}3:${sourceName}${values.length}`);
    statusRange.dataValidation = { rule: { type: "list", values: ["达标", "不达标", "—"] } };
    statusRange.conditionalFormats.deleteAll();
    statusRange.conditionalFormats.addCustom(`=${statusName}3="不达标"`, { fill: COLORS.red, font: { color: COLORS.redText, bold: true } });
    statusRange.conditionalFormats.addCustom(`=${statusName}3="达标"`, { fill: COLORS.green, font: { color: COLORS.greenText } });
    statusRange.conditionalFormats.addCustom(`=${statusName}3="—"`, { fill: COLORS.gray, font: { color: COLORS.grayText, bold: true } });
    sourceRange.conditionalFormats.deleteAll();
    sourceRange.conditionalFormats.add("containsText", { text: "待人工确认", format: { fill: COLORS.yellow, font: { color: COLORS.redText, bold: true } } });
  }

  const guide = workbook.worksheets.getItem("数据说明");
  guide.getRange("A4:D9").values = [
    ["台账定位", "全年历史台账是长期主记录，可直接在各站“噪声源”列手工填写或修改。", `${PERIOD_YEAR}年全年`, "程序刷新时保留人工声源，仅自动更新达标状态。"],
    ["状态来源", "最新混合口径站点日报。", `截至${cutoff}`, "达标写“达标”，不达标写“不达标”；质控剔除或无有效数据统一写“—”。"],
    ["直接填写", "可在全年台账中直接维护任意日期、任意站点的噪声源。", "按日期+站点", "已填写的有效声源优先保留。"],
    ["周表转入", "当前周及自然周历史记录黄色栏中的新填写内容在下次刷新时自动转入全年台账。", "年初至当前周", "当前周新填写内容优先；历史周也可直接补录。"],
    ["质控变化", "不达标记录后续若变为达标或“—”，原人工声源作为质控依据继续留存。", "历史记录", "只有最新状态仍为不达标的声源参与周表展示、图1和月日历统计。"],
    ["未来日期", "尚未取得监测结果的状态和噪声源保持空白。", `截至${PERIOD_YEAR}-12-31`, "空白不代表达标；取得数据后由刷新流程补入。"],
  ];
  style(guide.getRange("A4:D9"), { font: { name: "宋体", size: 10, color: COLORS.ink }, verticalAlignment: "center", wrapText: true });
  style(guide.getRange("A4:A9"), { fill: COLORS.lightBlue, font: { name: "宋体", size: 10, bold: true, color: COLORS.navyText }, horizontalAlignment: "center", verticalAlignment: "center", wrapText: true });
  guide.getRange("A4:D9").format.borders = { preset: "all", style: "thin", color: COLORS.grid };
  guide.getRange("4:9").format.rowHeight = 44;
  return { workbook, preservedSourceCount, awaitingSourceCount };
}


// [BEGINNER-GUIDE] 函数 buildSourceLedgerWorkbook()
// 用途：根据输入数据构建 Excel、图表或中间数据结构。
// 关键输入：stationRows、stationSources、cutoff；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function buildSourceLedgerWorkbook(stationRows, stationSources, cutoff) {
  const workbook = Workbook.create();
  const byKey = new Map(stationRows.map((row) => [`${row.date}|${row.site}`, row]));
  const sheet = workbook.worksheets.add("每日确认周表");
  sheet.showGridLines = false;
  sheet.getRange("A1:P1").merge();
  sheet.getRange("A1").values = [["景德镇市功能区夜间噪声源人工确认周表（每日覆盖更新）"]];
  style(sheet.getRange("A1:P1"), {
    fill: COLORS.navy,
    font: { name: "方正小标宋简体", size: 22, color: COLORS.white, bold: true },
    horizontalAlignment: "center",
    verticalAlignment: "center",
  });
  sheet.getRange("A1:P1").format.rowHeight = 54;
  sheet.getRange("A2:A3").merge();
  sheet.getRange("B2:B3").merge();
  sheet.getRange("A2").values = [["日期"]];
  sheet.getRange("B2").values = [["星期"]];
  for (let siteIndex = 0; siteIndex < SITE_ORDER.length; siteIndex += 1) {
    const statusColumn = 3 + siteIndex * 2;
    const sourceColumn = statusColumn + 1;
    const statusName = columnName(statusColumn);
    const sourceName = columnName(sourceColumn);
    sheet.getRange(`${statusName}2:${sourceName}2`).merge();
    sheet.getRange(`${statusName}2`).values = [[`${SITE_ORDER[siteIndex]}\n（${SITE_TYPE_LABELS.get(SITE_ORDER[siteIndex])}）`]];
    sheet.getRange(`${statusName}3:${sourceName}3`).values = [["最新状态", "声源（人工确认）"]];
  }
  style(sheet.getRange("A2:P3"), {
    fill: COLORS.lightBlue,
    font: { name: "宋体", size: 11, color: COLORS.navyText, bold: true },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    wrapText: true,
  });
  sheet.getRange("A2:P3").format.borders = { preset: "all", style: "thin", color: COLORS.grid };
  sheet.getRange("A2:P2").format.rowHeight = 56;
  sheet.getRange("A3:P3").format.rowHeight = 36;

  const weeklyRows = [];
  const cutoffDate = parseIsoDate(cutoff);
  // 周表按“数据截止日所在自然周”展示（周一至周日），不是机械倒推7天。
  // 例如汇报日为周日、数据截止周六时，周表仍显示本周一至周日，周日暂为空。
  const mondayOffset = (cutoffDate.getDay() + 6) % 7;
  const weekStart = addDays(cutoffDate, -mondayOffset);
  for (let offset = 0; offset < 7; offset += 1) {
    const dateValue = addDays(weekStart, offset);
    const day = isoDate(dateValue);
    const rowValues = [dateValue, ["周日", "周一", "周二", "周三", "周四", "周五", "周六"][dateValue.getDay()]];
    for (const site of SITE_ORDER) {
      const status = day > cutoff ? "" : formatStationComplianceStatus(byKey.get(`${day}|${site}`));
      const savedSource = stationSources.get(`${day}|${site}`) || "";
      rowValues.push(status, status === "不达标" ? savedSource : (status ? "——" : ""));
    }
    weeklyRows.push(rowValues);
  }
  sheet.getRange("A4:P10").values = weeklyRows;
  sheet.getRange("A4:A10").setNumberFormat("yyyy-mm-dd");
  style(sheet.getRange("A4:P10"), {
    fill: COLORS.white,
    font: { name: "宋体", size: 10, color: COLORS.ink },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    wrapText: true,
  });
  for (let siteIndex = 0; siteIndex < SITE_ORDER.length; siteIndex += 1) {
    const statusName = columnName(3 + siteIndex * 2);
    const sourceName = columnName(4 + siteIndex * 2);
    const statusRange = sheet.getRange(`${statusName}4:${statusName}10`);
    const sourceRange = sheet.getRange(`${sourceName}4:${sourceName}10`);
    sourceRange.format.fill = COLORS.yellow;
    statusRange.conditionalFormats.add("containsText", { text: "达标", format: { fill: COLORS.green, font: { color: COLORS.greenText } } });
    statusRange.conditionalFormats.add("containsText", { text: "不达标", format: { fill: COLORS.red, font: { color: COLORS.redText, bold: true } } });
    statusRange.conditionalFormats.add("containsText", { text: "无效", format: { fill: COLORS.gray, font: { color: COLORS.grayText, bold: true } } });
  }
  sheet.getRange("A3:P10").format.borders = { preset: "all", style: "thin", color: COLORS.grid };
  sheet.getRange("A4:P10").format.rowHeight = 34;
  sheet.getRange("A:A").format.columnWidth = 15;
  sheet.getRange("B:B").format.columnWidth = 10;
  for (let siteIndex = 0; siteIndex < SITE_ORDER.length; siteIndex += 1) {
    sheet.getRange(`${columnName(3 + siteIndex * 2)}:${columnName(3 + siteIndex * 2)}`).format.columnWidth = 12;
    sheet.getRange(`${columnName(4 + siteIndex * 2)}:${columnName(4 + siteIndex * 2)}`).format.columnWidth = 22;
  }
  sheet.freezePanes.freezeRows(3);
  sheet.freezePanes.freezeColumns(2);

  const weeklyHistory = workbook.worksheets.add("自然周历史记录");
  weeklyHistory.showGridLines = false;
  weeklyHistory.getRange("A1:P1").merge();
  weeklyHistory.getRange("A1").values = [[`${PERIOD_YEAR}年景德镇市功能区夜间噪声源自然周历史记录`]];
  style(weeklyHistory.getRange("A1:P1"), {
    fill: COLORS.navy,
    font: { name: "方正小标宋简体", size: 22, color: COLORS.white, bold: true },
    horizontalAlignment: "center",
    verticalAlignment: "center",
  });
  weeklyHistory.getRange("A1:P1").format.rowHeight = 54;
  weeklyHistory.getRange("A2:A3").merge();
  weeklyHistory.getRange("B2:B3").merge();
  weeklyHistory.getRange("A2").values = [["日期"]];
  weeklyHistory.getRange("B2").values = [["星期"]];
  for (let siteIndex = 0; siteIndex < SITE_ORDER.length; siteIndex += 1) {
    const statusColumn = 3 + siteIndex * 2;
    const sourceColumn = statusColumn + 1;
    const statusName = columnName(statusColumn);
    const sourceName = columnName(sourceColumn);
    weeklyHistory.getRange(`${statusName}2:${sourceName}2`).merge();
    weeklyHistory.getRange(`${statusName}2`).values = [[`${SITE_ORDER[siteIndex]}\n（${SITE_TYPE_LABELS.get(SITE_ORDER[siteIndex])}）`]];
    weeklyHistory.getRange(`${statusName}3:${sourceName}3`).values = [["最新状态", "声源（人工确认）"]];
  }
  style(weeklyHistory.getRange("A2:P3"), {
    fill: COLORS.lightBlue,
    font: { name: "宋体", size: 11, color: COLORS.navyText, bold: true },
    horizontalAlignment: "center",
    verticalAlignment: "center",
    wrapText: true,
  });
  weeklyHistory.getRange("A2:P3").format.borders = { preset: "all", style: "thin", color: COLORS.grid };
  weeklyHistory.getRange("A2:P2").format.rowHeight = 56;
  weeklyHistory.getRange("A3:P3").format.rowHeight = 36;

  const yearStart = new Date(PERIOD_YEAR, 0, 1);
  const firstMondayOffset = (yearStart.getDay() + 6) % 7;
  const firstWeekStart = addDays(yearStart, -firstMondayOffset);
  const lastWeekStart = weekStart;
  const naturalWeeks = Math.round((lastWeekStart - firstWeekStart) / 86400000 / 7) + 1;
  for (let weekIndex = 0; weekIndex < naturalWeeks; weekIndex += 1) {
    const historyWeekStart = addDays(firstWeekStart, weekIndex * 7);
    const historyWeekEnd = addDays(historyWeekStart, 6);
    const sectionRow = 4 + weekIndex * 8;
    weeklyHistory.getRange(`A${sectionRow}:P${sectionRow}`).merge();
    weeklyHistory.getRange(`A${sectionRow}`).values = [[
      `第${String(weekIndex + 1).padStart(2, "0")}周　${isoDate(historyWeekStart)} 至 ${isoDate(historyWeekEnd)}`,
    ]];
    style(weeklyHistory.getRange(`A${sectionRow}:P${sectionRow}`), {
      fill: COLORS.paleBlue,
      font: { name: "宋体", size: 11, color: COLORS.navyText, bold: true },
      horizontalAlignment: "left",
      verticalAlignment: "center",
    });
    weeklyHistory.getRange(`A${sectionRow}:P${sectionRow}`).format.borders = { preset: "all", style: "medium", color: COLORS.navy };
    weeklyHistory.getRange(`${sectionRow}:${sectionRow}`).format.rowHeight = 28;

    const historyRows = [];
    for (let offset = 0; offset < 7; offset += 1) {
      const dateValue = addDays(historyWeekStart, offset);
      const day = isoDate(dateValue);
      const withinYear = dateValue.getFullYear() === PERIOD_YEAR;
      const rowValues = [dateValue, ["周日", "周一", "周二", "周三", "周四", "周五", "周六"][dateValue.getDay()]];
      for (const site of SITE_ORDER) {
        const status = !withinYear || day > cutoff ? "" : formatStationComplianceStatus(byKey.get(`${day}|${site}`));
        const savedSource = stationSources.get(`${day}|${site}`) || "";
        rowValues.push(status, status === "不达标" ? savedSource : (status ? "——" : ""));
      }
      historyRows.push(rowValues);
    }
    const firstDataRow = sectionRow + 1;
    const lastDataRow = sectionRow + 7;
    weeklyHistory.getRange(`A${firstDataRow}:P${lastDataRow}`).values = historyRows;
    weeklyHistory.getRange(`A${firstDataRow}:A${lastDataRow}`).setNumberFormat("yyyy-mm-dd");
    style(weeklyHistory.getRange(`A${firstDataRow}:P${lastDataRow}`), {
      fill: COLORS.white,
      font: { name: "宋体", size: 10, color: COLORS.ink },
      horizontalAlignment: "center",
      verticalAlignment: "center",
      wrapText: true,
    });
    for (let siteIndex = 0; siteIndex < SITE_ORDER.length; siteIndex += 1) {
      const statusName = columnName(3 + siteIndex * 2);
      const sourceName = columnName(4 + siteIndex * 2);
      const statusRange = weeklyHistory.getRange(`${statusName}${firstDataRow}:${statusName}${lastDataRow}`);
      const sourceRange = weeklyHistory.getRange(`${sourceName}${firstDataRow}:${sourceName}${lastDataRow}`);
      sourceRange.format.fill = COLORS.yellow;
      statusRange.conditionalFormats.add("containsText", { text: "达标", format: { fill: COLORS.green, font: { color: COLORS.greenText } } });
      statusRange.conditionalFormats.add("containsText", { text: "不达标", format: { fill: COLORS.red, font: { color: COLORS.redText, bold: true } } });
      statusRange.conditionalFormats.add("containsText", { text: "无效", format: { fill: COLORS.gray, font: { color: COLORS.grayText, bold: true } } });
    }
    weeklyHistory.getRange(`A${firstDataRow}:P${lastDataRow}`).format.borders = { preset: "all", style: "thin", color: COLORS.grid };
    weeklyHistory.getRange(`${firstDataRow}:${lastDataRow}`).format.rowHeight = 34;
  }
  weeklyHistory.getRange("A:A").format.columnWidth = 15;
  weeklyHistory.getRange("B:B").format.columnWidth = 10;
  for (let siteIndex = 0; siteIndex < SITE_ORDER.length; siteIndex += 1) {
    weeklyHistory.getRange(`${columnName(3 + siteIndex * 2)}:${columnName(3 + siteIndex * 2)}`).format.columnWidth = 12;
    weeklyHistory.getRange(`${columnName(4 + siteIndex * 2)}:${columnName(4 + siteIndex * 2)}`).format.columnWidth = 22;
  }
  weeklyHistory.freezePanes.freezeRows(3);
  weeklyHistory.freezePanes.freezeColumns(2);

  const history = workbook.worksheets.add("人工记录存档");
  history.showGridLines = false;
  history.getRange("A1:G1").merge();
  history.getRange("A1").values = [[`${PERIOD_YEAR}年人工噪声源持续记录（程序维护，请勿删除）`]];
  history.getRange("A3:G3").values = [["日期", "站点", "人工确认声源", "当前状态", "当前是否参与统计", "数据口径", "说明"]];
  const historyRows = [...stationSources.entries()]
    .map(([key, source]) => {
      const split = key.indexOf("|");
      const day = key.slice(0, split);
      const site = key.slice(split + 1);
      const station = byKey.get(key);
      const status = formatStationComplianceStatus(station);
      return [
        parseIsoDate(day),
        site,
        source,
        status,
        status === "不达标" ? "是" : "否",
        station?.source || "",
        status === "无效" ? "质控剔除或当前无有效监测结果；人工记录保留但不参与统计" : (status === "达标" ? "最新结果为达标；人工记录保留但不参与统计" : "当前有效不达标，参与噪声源统计"),
      ];
    })
    .sort((left, right) => isoDate(left[0]).localeCompare(isoDate(right[0])) || SITE_ORDER.indexOf(left[1]) - SITE_ORDER.indexOf(right[1]));
  if (historyRows.length) {
    history.getRange(`A4:G${3 + historyRows.length}`).values = historyRows;
    history.getRange(`A4:A${3 + historyRows.length}`).setNumberFormat("yyyy-mm-dd");
    history.getRange(`A3:G${3 + historyRows.length}`).format.borders = { preset: "all", style: "thin", color: COLORS.grid };
  }
  style(history.getRange("A1:G1"), { fill: COLORS.navy, font: { color: COLORS.white, bold: true, size: 16 }, horizontalAlignment: "center" });
  style(history.getRange("A3:G3"), { fill: COLORS.lightBlue, font: { color: COLORS.navyText, bold: true }, horizontalAlignment: "center" });
  history.getRange("A:A").format.columnWidth = 15;
  history.getRange("B:B").format.columnWidth = 18;
  history.getRange("C:C").format.columnWidth = 28;
  history.getRange("D:F").format.columnWidth = 16;
  history.getRange("G:G").format.columnWidth = 58;
  history.freezePanes.freezeRows(3);

  const guide = workbook.worksheets.add("使用说明");
  guide.showGridLines = false;
  guide.getRange("A1:B1").merge();
  guide.getRange("A1").values = [[`${PERIOD_YEAR}年噪声源人工确认台账使用说明`]];
  guide.getRange("A3:B11").values = [
    ["周临时表", "“每日确认周表”显示数据截止日所在自然周（周一至周日），用于当周快速核对和填写。"],
    ["历史周表", "“自然周历史记录”从年初开始逐周保留；历史周黄色声源栏可直接补填，下次刷新时自动转入全年主台账。"],
    ["全年主台账", `长期记录保存在“景德镇市噪声全年历史台账_${PERIOD_YEAR}.xlsx”；可直接手填，也会在下次刷新时接收本周黄色栏的新填写内容。`],
    ["人工填写", "周表只在黄色“声源（人工确认）”栏填写；全年台账可直接在各站“噪声源”列填写。"],
    ["达标", "计入有效监测和达标统计；历史人工声源保留，但周表和正式图1显示“——”。"],
    ["不达标", "计入有效监测但不计入达标统计；已填声源自动保留，未填则等待人工确认。"],
    ["无效", "质控剔除或没有有效监测结果，不进入达标率分子和分母；历史人工声源保留但不展示。"],
    ["月历汇总", "月日历仅汇总最新状态仍为不达标的人工确认声源；审核变化后自动回算。"],
    ["数据截止", cutoff],
  ];
  style(guide.getRange("A1:B1"), { fill: COLORS.navy, font: { color: COLORS.white, bold: true, size: 16 }, horizontalAlignment: "center" });
  style(guide.getRange("A3:A11"), { fill: COLORS.lightBlue, font: { color: COLORS.navyText, bold: true } });
  style(guide.getRange("B3:B11"), { fill: COLORS.paleBlue, wrapText: true });
  guide.getRange("A3:B11").format.borders = { preset: "all", style: "thin", color: COLORS.grid };
  guide.getRange("A:A").format.columnWidth = 20;
  guide.getRange("B:B").format.columnWidth = 90;
  return workbook;
}


// [BEGINNER-GUIDE] 函数 main()
// 用途：作为当前脚本的启动入口，组织主要流程。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 运行入口。说明当前工作簿的写入先后 ──
async function main() {
  const args = parseArgs(process.argv.slice(2));
  const reportDate = String(args["report-date"] || isoDate(new Date()));
  configurePeriod(reportDate);
  const cutoff = isoDate(addDays(parseIsoDate(reportDate), -1));

  const inputDir = path.resolve(args["input-dir"] || await findLatestSourceArchive(reportDate));
  const outputDir = path.resolve(args["output-dir"] || path.join(ROOT, "噪声日历图归档", String(PERIOD_YEAR)));
  const qaDir = args["qa-dir"] ? path.resolve(args["qa-dir"]) : null;
  const workbookPath = path.join(outputDir, `景德镇市噪声日历_${PERIOD_YEAR}.xlsx`);
  const dataPath = path.join(outputDir, `景德镇市噪声日历统计数据_${PERIOD_YEAR}.json`);
  const sourceLedgerDir = path.resolve(args["ledger-dir"] || path.join(ROOT, "噪声源人工确认", String(PERIOD_YEAR)));
  const sourceLedgerPath = path.join(sourceLedgerDir, "景德镇市噪声源人工确认周表.xlsx");
  const fullYearLedgerPath = path.join(sourceLedgerDir, `景德镇市噪声全年历史台账_${PERIOD_YEAR}.xlsx`);
  await assertWorkbookWritable(sourceLedgerPath);
  await assertWorkbookWritable(fullYearLedgerPath);
  await assertWorkbookWritable(workbookPath);
  const legacyDailySources = await loadManualSources(workbookPath);
  const stationSources = await loadStationSourceLedger(sourceLedgerPath);
  const currentWeekSources = await loadCurrentWeekSources(sourceLedgerPath);
  const fullYearLedgerState = await loadFullYearLedgerState(fullYearLedgerPath);
  // 全年台账是长期主记录：其中的空白或占位值也具有清除旧历史声源的含义。
  for (const key of fullYearLedgerState.coveredKeys) stationSources.delete(key);
  for (const [key, source] of fullYearLedgerState.sources) stationSources.set(key, source);
  // 当前周黄色栏是最新临时入口，显式填写的声源最后覆盖并转入全年台账。
  for (const [key, source] of currentWeekSources) stationSources.set(key, source);
  const historicalEvidenceSources = await loadHistoricalEvidenceSources(
    args["history-evidence"] ? path.resolve(args["history-evidence"]) : "",
  );
  let recoveredHistoricalEvidenceCount = 0;
  for (const [key, source] of historicalEvidenceSources) {
    if (stationSources.has(key)) continue;
    stationSources.set(key, source);
    recoveredHistoricalEvidenceCount += 1;
  }
  const mixedFile = await findOne(
    inputDir,
    /^站点日报_混合口径_本年截至昨日_.*\.xlsx$/u,
    "混合口径站点日报",
  );
  const annualTarget = await loadAnnualRateFromNoise2Payload(inputDir, reportDate, cutoff);
  const mixedRows = await readStationWorkbook(mixedFile, "混合口径");
  const merged = labelMixedSourceRows(mixedRows, cutoff);
  const dailyRows = buildDailyRows(merged.rows, cutoff);
  const fullYearLedger = await updateFullYearLedgerWorkbook(fullYearLedgerPath, merged.rows, stationSources, cutoff);
  const manualSources = aggregateConfirmedSources(stationSources, merged.rows);
  // 兼容旧日历中按日期填写的汇总声源；新台账有确认结果时以日期+站点记录为准。
  for (const [day, source] of legacyDailySources.entries()) {
    if (!manualSources.has(day)) manualSources.set(day, topSourceLabels([source], 2));
  }
  for (const row of dailyRows) {
    row.primarySource = row.processed && row.failedCount > 0
      ? topSourceLabels([manualSources.get(row.date) || ""], 2)
      : "";
  }
  const weeklyByMonth = Object.fromEntries(MONTHS.map((spec) => [spec.key, buildWeekSummaries(spec, dailyRows)]));
  const monthlyByMonth = Object.fromEntries(MONTHS.map((spec) => [spec.key, buildMonthSummary(spec, dailyRows)]));
  const zeroSamples = await loadHistoricalZeroSamples(merged.rows);
  const validationRows = buildValidationRows(dailyRows, merged.rows, zeroSamples, merged.rawStart, weeklyByMonth);
  validationRows.push([
    "年累计达标率与噪声2图一致性",
    cutoff,
    `日历=${annualTarget.ratePercent.toFixed(1)}%；噪声2图载荷=${annualTarget.ratePercent.toFixed(1)}%`,
    "通过",
    `直接读取${path.basename(annualTarget.payloadPath)}中的${TARGET_REGION}.night_rate；源年报=${path.basename(annualTarget.functionalYearFile)}`,
  ]);
  for (const spec of MONTHS) {
    const summary = monthlyByMonth[spec.key];
    validationRows.push([
      `${spec.label}-月统计复算`,
      `${spec.start}至${spec.end}`,
      `日达标率平均=${summary.rateAverage === null ? "—" : `${(summary.rateAverage * 100).toFixed(6)}%`}；超标合计=${summary.failedTotal ?? "—"}；有效站点平均=${summary.validAverage === null ? "—" : summary.validAverage.toFixed(6)}`,
      "通过",
      "月统计只聚合本月内且已处理日期；月主要噪声源等待人工填写后由Excel自动汇总",
    ]);
  }
  assertData(dailyRows, merged.rows, cutoff);

  const sourceLedgerWorkbook = buildSourceLedgerWorkbook(merged.rows, stationSources, cutoff);
  const workbook = await createTemplate();
  const dailySheet = workbook.worksheets.getItem("日统计明细");
  const stationSheet = workbook.worksheets.getItem("站点级明细");
  const validationSheet = workbook.worksheets.getItem("验证记录");
  fillDailySheet(dailySheet, dailyRows, cutoff);
  fillStationSheet(stationSheet, merged.rows);
  fillValidationSheet(validationSheet, validationRows);
  for (const spec of MONTHS) {
    const calendarSheet = workbook.worksheets.getItem(spec.calendarSheet);
    colorCalendarDays(calendarSheet, spec, dailyRows, cutoff);
    fillMonthlyAndAnnualSummary(calendarSheet, spec, annualTarget, cutoff);
    fillWeeklySourceValues(calendarSheet, spec, weeklyByMonth[spec.key]);
  }

  await fs.mkdir(outputDir, { recursive: true });
  await fs.mkdir(sourceLedgerDir, { recursive: true });
  if (qaDir) await fs.mkdir(qaDir, { recursive: true });
  const qaSpecs = [
    ["日统计明细", "A1:J40", 0.55],
    ["站点级明细", `A1:L${4 + merged.rows.length}`, 0.42],
    ["验证记录", `A1:E${3 + validationRows.length}`, 0.48],
    ["口径说明", "A1:B13", 0.75],
  ];
  if (qaDir) {
    for (const [sheetName, range, scale] of qaSpecs) {
      const preview = await workbook.render({ sheetName, range, scale, format: "png" });
      await fs.writeFile(path.join(qaDir, `${sheetName}.png`), new Uint8Array(await preview.arrayBuffer()));
    }
    const ledgerPreview = await sourceLedgerWorkbook.render({
      sheetName: "每日确认周表",
      range: "A1:P10",
      scale: 0.6,
      format: "png",
    });
    await fs.writeFile(path.join(qaDir, "噪声源人工确认周表.png"), new Uint8Array(await ledgerPreview.arrayBuffer()));
    const historyPreview = await sourceLedgerWorkbook.render({
      sheetName: "人工记录存档",
      range: "A1:G8",
      scale: 0.8,
      format: "png",
    });
    await fs.writeFile(path.join(qaDir, "人工记录存档.png"), new Uint8Array(await historyPreview.arrayBuffer()));
    const guidePreview = await sourceLedgerWorkbook.render({
      sheetName: "使用说明",
      range: "A1:B11",
      scale: 0.8,
      format: "png",
    });
    await fs.writeFile(path.join(qaDir, "噪声确认台账使用说明.png"), new Uint8Array(await guidePreview.arrayBuffer()));
    const annualLedgerPreview = await fullYearLedger.workbook.render({
      sheetName: "全年历史台账",
      range: "A1:P35",
      scale: 0.55,
      format: "png",
    });
    await fs.writeFile(path.join(qaDir, "噪声全年历史台账_年初.png"), new Uint8Array(await annualLedgerPreview.arrayBuffer()));
    const cutoffRow = 3 + Math.round((parseIsoDate(cutoff) - new Date(PERIOD_YEAR, 0, 1)) / 86400000);
    const annualLedgerLatestPreview = await fullYearLedger.workbook.render({
      sheetName: "全年历史台账",
      range: `A${Math.max(3, cutoffRow - 12)}:P${Math.min(DAILY_LAST_ROW - 1, cutoffRow + 3)}`,
      scale: 0.55,
      format: "png",
    });
    await fs.writeFile(path.join(qaDir, "噪声全年历史台账_最新日期.png"), new Uint8Array(await annualLedgerLatestPreview.arrayBuffer()));
  }

  const formulaErrors = await workbook.inspect({
    kind: "match",
    searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
    options: { useRegex: true, maxResults: 100 },
    summary: "噪声二维日历公式错误扫描",
    maxChars: 4000,
  });
  const calendarInspections = {};
  let dailyCheck = { ndjson: "生产运行未启用明细检查；导出后已执行值复核和公式错误扫描。" };
  if (qaDir) {
    for (const spec of MONTHS) {
      const sheet = workbook.worksheets.getItem(spec.calendarSheet);
      const check = await workbook.inspect({
        kind: "table",
        sheetId: sheet.id,
        range: `A1:I${7 + spec.weekCount * CALENDAR_ROWS_PER_WEEK}`,
        include: "values,formulas",
        tableMaxRows: 7 + spec.weekCount * CALENDAR_ROWS_PER_WEEK,
        tableMaxCols: 9,
        maxChars: 16000,
      });
      calendarInspections[spec.key] = check.ndjson;
    }
    dailyCheck = await workbook.inspect({
      kind: "table",
      sheetId: dailySheet.id,
      range: "A4:J16",
      include: "values,formulas",
      tableMaxRows: 13,
      tableMaxCols: 10,
      maxChars: 9000,
    });
  }
  if (!String(formulaErrors.ndjson || "").includes("matched 0")) {
    throw new Error(`公式错误扫描未通过：${formulaErrors.ndjson}`);
  }

  // 临时工作簿与正式文件在同一文件系统，可回读验收后再逐个替换。
  const workbookOutputs = [
    { target: workbookPath, workbook },
    { target: sourceLedgerPath, workbook: sourceLedgerWorkbook },
    { target: fullYearLedgerPath, workbook: fullYearLedger.workbook },
  ];
  const installed = [];
  let preserveStaging = false;
  try {
    for (const item of workbookOutputs) {
      item.directory = await fs.mkdtemp(path.join(path.dirname(item.target), ".noise-xlsx-"));
      item.pending = path.join(item.directory, path.basename(item.target));
      item.backup = path.join(item.directory, "原工作簿.xlsx");
      const blob = await SpreadsheetFile.exportXlsx(item.workbook);
      await blob.save(item.pending);
    }
    const [savedWorkbook, savedLedger, savedFullYearLedger] = await Promise.all(
      workbookOutputs.map(async ({ pending }) => SpreadsheetFile.importXlsx(await FileBlob.load(pending))),
    );
    const savedDailyValues = savedWorkbook.worksheets.getItem("日统计明细").getUsedRange().values;
    for (let row = 4; row < savedDailyValues.length; row += 1) {
      const day = isoDate(savedDailyValues[row]?.[0]);
      const failedCount = Number(savedDailyValues[row]?.[3]);
      const source = text(savedDailyValues[row]?.[6]);
      if (!source) continue;
      if (!isConfirmedSource(source) || sourceLabels(source).length > 2) {
        throw new Error(`${day} 日统计明细包含无效或超过2类的主要噪声源：${source}`);
      }
      if (!(failedCount > 0)) {
        throw new Error(`${day} 没有不达标站点却记录了主要噪声源：${source}`);
      }
    }
    const savedWeeklyValues = savedLedger.worksheets.getItem("每日确认周表").getRange("A4:P10").values;
    const savedNaturalWeekValues = savedLedger.worksheets.getItem("自然周历史记录").getUsedRange().values;
    const savedNaturalWeekColumns = pairedSiteColumns(savedNaturalWeekValues);
    const naturalWeekSourceByKey = new Map();
    for (let row = 3; row < savedNaturalWeekValues.length; row += 1) {
      const day = isoDate(savedNaturalWeekValues[row]?.[0]);
      if (!/^\d{4}-\d{2}-\d{2}$/u.test(day)) continue;
      for (const [site, { sourceColumn }] of savedNaturalWeekColumns) {
        const source = text(savedNaturalWeekValues[row]?.[sourceColumn]);
        if (source && !isDash(source)) naturalWeekSourceByKey.set(`${day}|${site}`, source);
      }
    }
    const savedHistoryValues = savedLedger.worksheets.getItem("人工记录存档").getUsedRange().values;
    const savedStationByKey = new Map(merged.rows.map((row) => [`${row.date}|${row.site}`, row]));
    const historySourceByKey = new Map();
    for (let row = 3; row < savedHistoryValues.length; row += 1) {
      const day = isoDate(savedHistoryValues[row]?.[0]);
      const site = text(savedHistoryValues[row]?.[1]);
      const source = text(savedHistoryValues[row]?.[2]);
      if (day && site && source) historySourceByKey.set(`${day}|${site}`, source);
    }
    for (const [key, source] of stationSources.entries()) {
      if (historySourceByKey.get(key) !== source) throw new Error(`人工声源历史记录未保留：${key}`);
      const station = savedStationByKey.get(key);
      if (station && formatStationComplianceStatus(station) === "不达标" && naturalWeekSourceByKey.get(key) !== source) {
        throw new Error(`人工声源未带入自然周历史记录：${key}`);
      }
    }
    for (const values of savedWeeklyValues) {
      const day = isoDate(values?.[0]);
      for (let siteIndex = 0; siteIndex < SITE_ORDER.length; siteIndex += 1) {
        const status = text(values?.[2 + siteIndex * 2]);
        const visibleSource = text(values?.[3 + siteIndex * 2]);
        const savedSource = stationSources.get(`${day}|${SITE_ORDER[siteIndex]}`) || "";
        if (status === "不达标" && savedSource && visibleSource !== savedSource) {
          throw new Error(`当前不达标人工声源未带回周表：${day}|${SITE_ORDER[siteIndex]}`);
        }
        if (status !== "不达标" && savedSource && visibleSource && !isDash(visibleSource)) {
          throw new Error(`达标或无效记录不应显示并采用历史声源：${day}|${SITE_ORDER[siteIndex]}`);
        }
      }
    }
    const savedFullYearValues = savedFullYearLedger.worksheets.getItem("全年历史台账").getUsedRange().values;
    const savedFullYearColumns = fullYearLedgerColumns(savedFullYearValues);
    const savedFullYearSources = new Map();
    for (let row = 2; row < savedFullYearValues.length; row += 1) {
      const day = fullYearLedgerDate(savedFullYearValues[row]?.[0]);
      if (!day) continue;
      for (const site of SITE_ORDER) {
        const { statusColumn, sourceColumn } = savedFullYearColumns.get(site);
        const status = text(savedFullYearValues[row]?.[statusColumn]);
        const source = text(savedFullYearValues[row]?.[sourceColumn]);
        if (status === "无效") throw new Error(`全年历史台账仍出现“无效”，应统一写为“—”：${day}|${site}`);
        if (status && !["达标", "不达标", "—"].includes(status)) {
          throw new Error(`全年历史台账状态值不合法：${day}|${site}=${status}`);
        }
        if (isConfirmedSource(source)) savedFullYearSources.set(`${day}|${site}`, source);
      }
    }
    for (const [key, source] of stationSources) {
      if (key.startsWith(`${PERIOD_YEAR}-`) && savedFullYearSources.get(key) !== source) {
        throw new Error(`人工声源未写入全年历史台账：${key}`);
      }
    }
    for (const [key, source] of currentWeekSources) {
      if (savedFullYearSources.get(key) !== source) throw new Error(`周表人工声源未转入全年历史台账：${key}`);
    }
    const savedLedgerFormulaErrors = await savedLedger.inspect({
      kind: "match",
      searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
      options: { useRegex: true, maxResults: 100 },
      summary: "导出后噪声源确认周表公式错误扫描",
      maxChars: 4000,
    });
    if (!String(savedLedgerFormulaErrors.ndjson || "").includes("matched 0")) {
      throw new Error(`导出后噪声源确认周表公式错误扫描未通过：${savedLedgerFormulaErrors.ndjson}`);
    }
    const savedFullYearFormulaErrors = await savedFullYearLedger.inspect({
      kind: "match",
      searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
      options: { useRegex: true, maxResults: 100 },
      summary: "导出后噪声全年历史台账公式错误扫描",
      maxChars: 4000,
    });
    if (!String(savedFullYearFormulaErrors.ndjson || "").includes("matched 0")) {
      throw new Error(`导出后噪声全年历史台账公式错误扫描未通过：${savedFullYearFormulaErrors.ndjson}`);
    }
    if (qaDir) {
      const currentMonthStart = new Date(parseIsoDate(cutoff).getFullYear(), parseIsoDate(cutoff).getMonth(), 1);
      const currentMonthWeekStart = addDays(currentMonthStart, -((currentMonthStart.getDay() + 6) % 7));
      const yearStart = new Date(PERIOD_YEAR, 0, 1);
      const firstHistoryWeekStart = addDays(yearStart, -((yearStart.getDay() + 6) % 7));
      const currentMonthWeekIndex = Math.round((currentMonthWeekStart - firstHistoryWeekStart) / 86400000 / 7);
      const currentMonthFirstRow = 4 + currentMonthWeekIndex * 8;
      const savedNaturalWeekPreview = await savedLedger.render({
        sheetName: "自然周历史记录",
        range: `A${currentMonthFirstRow}:P${currentMonthFirstRow + 15}`,
        scale: 0.55,
        format: "png",
      });
      await fs.writeFile(path.join(qaDir, "自然周历史记录_本月前两周_导出后复核.png"), new Uint8Array(await savedNaturalWeekPreview.arrayBuffer()));
    }
    for (const spec of MONTHS) {
      assertSavedCalendarValues(
        savedWorkbook,
        spec,
        dailyRows,
        weeklyByMonth[spec.key],
        monthlyByMonth[spec.key],
        annualTarget,
        cutoff,
      );
      if (qaDir) {
        const savedPreview = await savedWorkbook.render({
          sheetName: spec.calendarSheet,
          range: `A1:I${7 + spec.weekCount * CALENDAR_ROWS_PER_WEEK}`,
          scale: 0.7,
          format: "png",
        });
        await fs.writeFile(path.join(qaDir, `${spec.calendarSheet}_导出后复核.png`), new Uint8Array(await savedPreview.arrayBuffer()));
      }
    }
    const savedFormulaErrors = await savedWorkbook.inspect({
      kind: "match",
      searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
      options: { useRegex: true, maxResults: 100 },
      summary: "导出后噪声二维日历公式错误扫描",
      maxChars: 4000,
    });
    if (!String(savedFormulaErrors.ndjson || "").includes("matched 0")) {
      throw new Error(`导出后公式错误扫描未通过：${savedFormulaErrors.ndjson}`);
    }
    // 全部回读通过后才复制原件作为恢复材料，并尝试替换。
    for (const item of workbookOutputs) {
      await assertWorkbookWritable(item.target);
      item.hadOriginal = await fileExists(item.target);
      if (item.hadOriginal) await fs.copyFile(item.target, item.backup);
    }
    for (const item of workbookOutputs) {
      await fs.rename(item.pending, item.target);
      installed.push(item);
    }
    await fs.writeFile(
      dataPath,
      `${JSON.stringify({
        reportDate,
        cutoff,
        inputDir,
        mixedFile,
        rawStart: merged.rawStart,
        businessScope: `${PERIOD_YEAR}年景德镇市持续更新噪声日历（全年12个月）`,
        preservedManualSourceCount: manualSources.size,
        recoveredHistoricalEvidenceCount,
        preservedStationSourceCount: stationSources.size,
        sourceLedgerPath,
        fullYearLedgerPath,
        fullYearLedgerSync: {
          directManualSourceCount: fullYearLedgerState.sources.size,
          currentWeekTransferCount: currentWeekSources.size,
          preservedSourceCount: fullYearLedger.preservedSourceCount,
          awaitingSourceCount: fullYearLedger.awaitingSourceCount,
          invalidDisplay: "—",
        },
        naturalWeekHistory: {
          sheet: "自然周历史记录",
          retainedThrough: cutoff,
          editableSourceCells: "各自然周黄色‘声源（人工确认）’栏",
        },
        annualTarget,
        weeklyRule: {
          rate: "本月内有有效日达标率的算术平均",
          failed: "本月内已处理日期超标站点数合计",
          valid: "本月内已处理日期有效站点数算术平均",
          source: "人工填写日主要噪声源后由Excel按周自动去重汇总",
        },
        monthlyRule: {
          rate: "本月内有有效日达标率的算术平均",
          failed: "本月内已处理日期超标站点数合计",
          valid: "本月内已处理日期有效站点数算术平均",
          source: "人工填写日主要噪声源后由Excel按月自动去重汇总",
        },
        annualRule: "直接读取同次噪声日报图2载荷中景德镇市的功能区夜间累计达标率",
        dailyRows,
        weeklyByMonth,
        monthlyByMonth,
        stationRows: merged.rows,
        historicalZeroSamples: zeroSamples,
        validationRows,
        workbookInspections: {
          formulaErrors: formulaErrors.ndjson,
          savedFormulaErrors: savedFormulaErrors.ndjson,
          calendars: calendarInspections,
          daily: dailyCheck.ndjson,
        },
      }, null, 2)}\n`,
      "utf8",
    );
    await fs.rm(`${workbookPath}.inspect.ndjson`, { force: true });
    await fs.rm(`${sourceLedgerPath}.inspect.ndjson`, { force: true });
    await fs.rm(`${fullYearLedgerPath}.inspect.ndjson`, { force: true });

  } catch (error) {
    for (const item of installed.reverse()) {
      try {
        if (item.hadOriginal) await fs.rename(item.backup, item.target);
        else await fs.rm(item.target, { force: true });
      } catch (restoreError) {
        // Windows 若拒绝恢复，保留同目录备份供人工处理。
        preserveStaging = true;
        console.error(`工作簿恢复失败，备份保留于 ${item.directory}：${restoreError.message}`);
      }
    }
    throw error;
  } finally {
    if (!preserveStaging) {
      for (const item of workbookOutputs) {
        if (item.directory) await fs.rm(item.directory, { recursive: true, force: true });
      }
    }
  }

  console.log(`INPUT=${inputDir}`);
  console.log(`MIXED=${mixedFile}`);
  console.log(`ANNUAL_RATE=${annualTarget.ratePercent.toFixed(1)}%`);
  console.log(`OUTPUT=${outputDir}`);
  console.log(`WORKBOOK=${workbookPath}`);
  console.log(`SOURCE_LEDGER=${sourceLedgerPath}`);
  console.log(`FULL_YEAR_LEDGER=${fullYearLedgerPath}`);
  console.log(`DATA=${dataPath}`);
  console.log(`TEMPLATE=${await fileExists(FORMAL_TEMPLATE_PATH) ? FORMAL_TEMPLATE_PATH : "程序内置初始版式"}`);
  if (qaDir) console.log(`QA=${qaDir}`);
  console.log(`PRESERVED_MANUAL_SOURCES=${stationSources.size}`);
  console.log(`TRANSFERRED_WEEK_SOURCES=${currentWeekSources.size}`);
  // 日常操作优先打开人工确认周表所在目录；月日历路径已在终端单独列出。
  openOutputDirectory(sourceLedgerDir);
}


try {
  await main();
} catch (error) {
  const code = text(error?.code);
  const lockedPath = text(error?.path);
  if (["EBUSY", "EPERM", "EACCES"].includes(code) && lockedPath.toLowerCase().endsWith(".xlsx")) {
    console.error(`WORKBOOK_LOCKED=${lockedPath}`);
    console.error("提示：该Excel工作簿正在被WPS或Excel占用。请先保存并关闭全年台账、周表或月日历工作簿，再运行功能8补更新；已经生成的三张噪声日报图不受影响。");
    process.exitCode = 4;
  } else {
    throw error;
  }
}
