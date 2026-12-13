import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const auditPath = "C:/Users/HASEE/Desktop/噪声审核前后对比分析表-lxj.xlsx";
const summaryPath = "C:/Users/HASEE/Desktop/噪声数据累计达标率汇总(3).xlsx";

const stationAliases = [
  ["昌江区西郊街道", "昌江区西郊街道"],
  ["昌江区新枫街道", "昌江区新枫街道"],
  ["昌江区高新区", "昌江区高新区"],
  ["景兴大道", "景兴大道"],
  ["珠山区新厂街道", "珠山区新厂街道"],
  ["珠山区新村街道", "珠山区新村街道"],
  ["珠山区里村街道", "珠山区里村街道"],
];

// [BEGINNER-GUIDE] 函数 normalize()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 归一文本及两个日期来源，说明如何比较同日记录 ──
function normalize(value) {
  return String(value ?? "").replace(/\s+/g, "").trim();
}

// [BEGINNER-GUIDE] 函数 isoFromExcelSerial()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function isoFromExcelSerial(value) {
  const date = new Date(Date.UTC(1899, 11, 30) + Number(value) * 86400000);
  return date.toISOString().slice(0, 10);
}

// [BEGINNER-GUIDE] 函数 isoFromSource()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function isoFromSource(value) {
  const match = String(value ?? "").match(/(\d{4})-(\d{2})-(\d{2})/);
  return match ? `${match[1]}-${match[2]}-${match[3]}` : "";
}

const auditBook = await SpreadsheetFile.importXlsx(await FileBlob.load(auditPath));
const auditValues = auditBook.worksheets.getItemAt(0).getUsedRange().values;
const auditHeaders = auditValues[0].map(normalize);
const idx = Object.fromEntries(auditHeaders.map((header, index) => [header, index]));
const auditMap = new Map();
for (const row of auditValues.slice(1)) {
  const date = isoFromSource(row[idx["数据时间"]]);
  const station = normalize(row[idx["站点"]]);
  if (!date || !station) continue;
  auditMap.set(`${date}|${station}`, {
    status: normalize(row[idx["审核后夜间"]]),
    source: String(row[idx["噪声源"]] ?? "").trim(),
    beforeStatus: normalize(row[idx["审核前夜间"]]),
    beforeValue: row[idx["审核前Ln(dB)"]],
    afterValue: row[idx["审核后Ln(dB)"]],
  });
}

const summaryBook = await SpreadsheetFile.importXlsx(await FileBlob.load(summaryPath));
const summaryValues = summaryBook.worksheets.getItemAt(0).getRange("A1:T400").values;
const summaryStations = [1, 3, 5, 7, 9, 11, 13].map((column) => normalize(summaryValues[0][column]));
const summaryMap = new Map();
for (const row of summaryValues.slice(2)) {
  if (!Number.isFinite(Number(row[0]))) continue;
  const date = isoFromExcelSerial(row[0]);
  for (let index = 0; index < summaryStations.length; index += 1) {
    const station = summaryStations[index];
    const status = normalize(row[1 + index * 2]);
    if (!station || !status) continue;
    summaryMap.set(`${date}|${station}`, status);
  }
}

const auditDates = [...new Set([...auditMap.keys()].map((key) => key.slice(0, 10)))].sort();
const summaryDates = [...new Set([...summaryMap.keys()].map((key) => key.slice(0, 10)))].sort();
const differences = [];
for (const [key, audit] of auditMap) {
  const summaryStatus = summaryMap.get(key);
  if (summaryStatus && audit.status !== summaryStatus) {
    differences.push({ key, auditAfter: audit.status, summary: summaryStatus, auditBefore: audit.beforeStatus });
  }
}
const sourceRows = [...auditMap.entries()]
  .filter(([, value]) => value.source)
  .map(([key, value]) => ({ key, status: value.status, source: value.source }));
const sourceStatusCounts = {};
for (const row of sourceRows) sourceStatusCounts[row.status] = (sourceStatusCounts[row.status] ?? 0) + 1;
const auditStatusCounts = {};
for (const value of auditMap.values()) auditStatusCounts[value.status] = (auditStatusCounts[value.status] ?? 0) + 1;
const summaryStatusCounts = {};
for (const value of summaryMap.values()) summaryStatusCounts[value] = (summaryStatusCounts[value] ?? 0) + 1;

console.log(JSON.stringify({
  stationAliases,
  auditStations: [...new Set([...auditMap.keys()].map((key) => key.split("|")[1]))],
  summaryStations,
  auditCoverage: [auditDates[0], auditDates.at(-1)],
  summaryCoverage: [summaryDates[0], summaryDates.at(-1)],
  auditRows: auditMap.size,
  summaryRows: summaryMap.size,
  auditStatusCounts,
  summaryStatusCounts,
  overlapDifferences: differences.length,
  differenceExamples: differences.slice(0, 30),
  noiseSourceRows: sourceRows.length,
  sourceStatusCounts,
  sourcesOutsideNoncompliance: sourceRows.filter((row) => row.status !== "不达标"),
  noiseSourceExamples: sourceRows.slice(0, 50),
}, null, 2));
