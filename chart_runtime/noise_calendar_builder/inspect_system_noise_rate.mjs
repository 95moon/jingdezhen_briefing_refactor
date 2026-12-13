import fs from "node:fs/promises";
import path from "node:path";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

// [BEGINNER-GUIDE] 函数 valuesFrom()
// 关键输入：filePath；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 读值、统计单站、检查样本和归档 ──
async function valuesFrom(filePath) {
  const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(filePath));
  const firstWorksheet = workbook.worksheets.getItemAt(0);
  return firstWorksheet.getUsedRange().values;
}

// [BEGINNER-GUIDE] 函数 summarizeStationRows()
// 关键输入：values；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function summarizeStationRows(values) {
  let passed = 0;
  let failed = 0;
  const byDate = new Map();
  const bySite = new Map();

  for (const row of values) {
    const day = String(row[5] || "").slice(0, 10);
    const site = String(row[2] || "").trim();
    const status = String(row[9] || "").trim();
    if (!/^2026-\d{2}-\d{2}$/.test(day) || !site) continue;
    if (!byDate.has(day)) byDate.set(day, { passed: 0, failed: 0, valid: 0 });
    if (!bySite.has(site)) bySite.set(site, { passed: 0, failed: 0, valid: 0 });
    const item = byDate.get(day);
    const siteItem = bySite.get(site);
    if (status === "达标") {
      passed += 1;
      item.passed += 1;
      item.valid += 1;
      siteItem.passed += 1;
      siteItem.valid += 1;
    } else if (status === "不达标") {
      failed += 1;
      item.failed += 1;
      item.valid += 1;
      siteItem.failed += 1;
      siteItem.valid += 1;
    }
  }

  const validDates = [...byDate.values()].filter((item) => item.valid > 0);
  const dailyRates = validDates.map((item) => item.passed / item.valid);
  const siteRates = [...bySite.values()]
    .filter((item) => item.valid > 0)
    .map((item) => item.passed / item.valid);
  const validStationCounts = Object.fromEntries(
    [...new Set(validDates.map((item) => item.valid))]
      .sort((a, b) => a - b)
      .map((count) => [count, validDates.filter((item) => item.valid === count).length]),
  );

  return {
    passed,
    failed,
    valid: passed + failed,
    validDateCount: validDates.length,
    validStationCounts,
    stationDayWeightedRate: passed / (passed + failed),
    simpleAverageDailyRate: dailyRates.reduce((sum, value) => sum + value, 0) / dailyRates.length,
    simpleAverageSiteRate: siteRates.reduce((sum, value) => sum + value, 0) / siteRates.length,
    anyFailureDateCount: validDates.filter((item) => item.failed > 0).length,
    allStationsPassDateRate: validDates.filter((item) => item.failed === 0).length / validDates.length,
    incompleteDates: [...byDate.entries()]
      .filter(([, item]) => item.valid > 0 && item.valid < 7)
      .map(([day, item]) => ({ day, ...item })),
    dailyRows: [...byDate.entries()].map(([day, item]) => ({
      day,
      ...item,
      rate: item.valid ? item.passed / item.valid : null,
    })),
  };
}

// [BEGINNER-GUIDE] 函数 inspectSample()
// 关键输入：archive、names；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
async function inspectSample(archive, names) {
  const functionalName = names.find(
    (name) => name.startsWith("功能区日统计_审核_") && name.endsWith(".xlsx"),
  );
  const stationName = names.find(
    (name) => name.startsWith("站点日报_审核_") && name.endsWith(".xlsx"),
  );
  if (!functionalName || !stationName) return null;

  const functional = await valuesFrom(path.join(archive, functionalName));
  const station = await valuesFrom(path.join(archive, stationName));
  const metrics = summarizeStationRows(station);
  return {
    archive,
    functionalFile: functionalName,
    stationFile: stationName,
    stationDimensions: [
      station.length,
      Math.max(...station.map((row) => row.length)),
    ],
    stationHeader: station.slice(0, 1),
    stationSampleRows: station.slice(1),
    functionalDimensions: [
      functional.length,
      Math.max(...functional.map((row) => row.length)),
    ],
    functionalHeaders: functional.slice(0, 2),
    systemJingdezhenRows: functional.filter(
      (row) => String(row[0] || "").trim() === "景德镇市",
    ),
    dailyRows: metrics.dailyRows,
    dailyAverageRate: metrics.simpleAverageDailyRate,
    stationDayWeightedRate: metrics.stationDayWeightedRate,
    stationAverageRate: metrics.simpleAverageSiteRate,
  };
}

// [BEGINNER-GUIDE] 函数 inspectArchive()
// 关键输入：archive；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
async function inspectArchive(archive) {
  const names = await fs.readdir(archive);
  const sample = await inspectSample(archive, names);
  if (sample) return sample;
  const annualName = names.find((name) => name === "功能区年报_审核_2026.xlsx");
  const reviewedName = names.find(
    (name) => name.startsWith("站点日报_审核_本年截至") && name.endsWith(".xlsx"),
  );
  if (!annualName || !reviewedName) {
    throw new Error(`归档缺少所需文件：${archive}`);
  }

  const annual = await valuesFrom(path.join(archive, annualName));
  const reviewed = await valuesFrom(path.join(archive, reviewedName));
  const cityRow = annual.find((row) => String(row[0] || "").trim() === "景德镇市");
  const metrics = summarizeStationRows(reviewed);
  const systemRate = Number(cityRow?.[20]);

  return {
    archive,
    reviewedFile: reviewedName,
    systemNightRate: systemRate,
    dailyAverageRate: Number((metrics.simpleAverageDailyRate * 100).toFixed(4)),
    stationDayWeightedRate: Number((metrics.stationDayWeightedRate * 100).toFixed(4)),
    allStationsPassDateRate: Number((metrics.allStationsPassDateRate * 100).toFixed(4)),
    dailyAverageRounded1: Number((metrics.simpleAverageDailyRate * 100).toFixed(1)),
    stationDayWeightedRounded1: Number((metrics.stationDayWeightedRate * 100).toFixed(1)),
    validDateCount: metrics.validDateCount,
    validStationCounts: metrics.validStationCounts,
    passedStationDays: metrics.passed,
    failedStationDays: metrics.failed,
    incompleteDates: metrics.incompleteDates,
  };
}

const archives = process.argv.slice(2);
if (archives.length === 0) throw new Error("请传入至少一个归档文件夹。");
console.log(JSON.stringify(await Promise.all(archives.map(inspectArchive)), null, 2));
