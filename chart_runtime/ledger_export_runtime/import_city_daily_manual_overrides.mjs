import fs from "node:fs/promises";
import path from "node:path";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const workbookPath = process.env.CITY_LEDGER_XLSX;
const ledgerPath = process.env.CITY_LEDGER_JSON;
const correctionsPath = process.env.CITY_CORRECTIONS_JSON;
const overridesPath = process.env.CITY_MANUAL_OVERRIDES_JSON;
if (!workbookPath || !ledgerPath || !correctionsPath || !overridesPath) {
  throw new Error("CITY_LEDGER_XLSX, CITY_LEDGER_JSON, CITY_CORRECTIONS_JSON and CITY_MANUAL_OVERRIDES_JSON are required");
}

const [ledger, corrections] = await Promise.all([
  JSON.parse(await fs.readFile(ledgerPath, "utf8")),
  JSON.parse(await fs.readFile(correctionsPath, "utf8")),
]);
let previous = { version: 1, overrides: [], change_history: [] };
try {
  previous = JSON.parse(await fs.readFile(overridesPath, "utf8"));
} catch (error) {
  if (error?.code !== "ENOENT") throw error;
}

const correctionMap = new Map();
for (const item of corrections.corrections ?? []) {
  correctionMap.set(`${item.city}|${item.date}|${item.pollutant}`, item);
}
const previousMap = new Map(
  (previous.overrides ?? []).map((item) => [
    `${item.city}|${item.date}|${item.pollutant}`,
    item,
  ]),
);

// [BEGINNER-GUIDE] 函数 toIsoDate()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 日期数值转换与人工填写前的对照值 ──
function toIsoDate(value) {
  if (typeof value === "string") {
    const match = value.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (match) return `${match[1]}-${match[2]}-${match[3]}`;
  }
  if (value instanceof Date && !Number.isNaN(value.valueOf())) {
    return value.toISOString().slice(0, 10);
  }
  if (typeof value === "number" && Number.isFinite(value)) {
    const epoch = Date.UTC(1899, 11, 30);
    return new Date(epoch + Math.round(value) * 86400000).toISOString().slice(0, 10);
  }
  return null;
}

// [BEGINNER-GUIDE] 函数 toNumber()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function toNumber(value) {
  if (typeof value === "number" && Number.isFinite(value)) return value;
  if (typeof value === "string" && value.trim() !== "") {
    const parsed = Number(value.trim());
    if (Number.isFinite(parsed)) return parsed;
  }
  return null;
}

// [BEGINNER-GUIDE] 函数 getCityValueBeforeExcelOverride()
// 关键输入：city、day、pollutant；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function getCityValueBeforeExcelOverride(city, day, pollutant) {
  const versions = ledger.records?.[city]?.[day] ?? {};
  const reviewed = ledger.monthly_review_records?.[day.slice(0, 7)]?.status === "completed";
  const selectedDailySource = (reviewed ? versions.reviewed : versions.raw) ?? versions.raw ?? versions.reviewed;
  if (!selectedDailySource) return null;
  const correction = correctionMap.get(`${city}|${day}|${pollutant}`);
  return correction ? Number(correction.corrected_value) : toNumber(selectedDailySource.values?.[pollutant]);
}

const manualWorkbookBlob = await FileBlob.load(workbookPath);
const workbook = await SpreadsheetFile.importXlsx(manualWorkbookBlob);
const sheet = workbook.worksheets.getItem("所有地市日数据更新");
const used = sheet.getUsedRange(true);
const values = used.values;
if (!Array.isArray(values) || values.length < 2) {
  throw new Error("“所有地市日数据更新”工作表没有可读取的数据。")
}
const headers = values[0].map((value) => String(value ?? "").trim());
const required = ["城市", "日期", "有效PM2.5", "有效O3", "有效AQI"];
for (const header of required) {
  if (!headers.includes(header)) throw new Error(`台账缺少列：${header}`);
}
const noteHeader = headers.includes("人工修改说明")
  ? "人工修改说明"
  : headers.includes("人工确认")
    ? "人工确认"
    : null;
if (!noteHeader) throw new Error("台账缺少列：人工修改说明/人工确认");
const column = Object.fromEntries(headers.map((header, index) => [header, index]));
const pollutantColumns = [
  ["pm25", "有效PM2.5"],
  ["o3", "有效O3"],
  ["aqi", "有效AQI"],
];
const importedAt = new Date().toISOString();
// 本次工作簿只管理实际包含的城市和日期。其他年度及本表未列出的记录继续保留。
const currentMap = new Map(previousMap);
for (const row of values.slice(1)) {
  const city = String(row[column["城市"]] ?? "").trim();
  const day = toIsoDate(row[column["日期"]]);
  if (!city || !day || !ledger.records?.[city]?.[day]) continue;
  const note = String(row[column[noteHeader]] ?? "").trim();
  for (const [pollutant, header] of pollutantColumns) {
    const key = `${city}|${day}|${pollutant}`;
    const entered = toNumber(row[column[header]]);
    const sourceValue = getCityValueBeforeExcelOverride(city, day, pollutant);
    if (sourceValue === null) continue;
    if (entered === null || Math.abs(entered - sourceValue) <= 1e-9) {
      currentMap.delete(key);
      continue;
    }
    currentMap.set(key, {
      city,
      date: day,
      pollutant,
      source_value: sourceValue,
      confirmed_value: entered,
      note: note || "在年度Excel台账中直接修改有效值",
      imported_at: importedAt,
      workbook: workbookPath,
    });
  }
}

const changeHistory = [...(previous.change_history ?? [])];
const allKeys = new Set([...previousMap.keys(), ...currentMap.keys()]);
for (const key of allKeys) {
  const before = previousMap.get(key);
  const after = currentMap.get(key);
  const beforeValue = before?.confirmed_value ?? null;
  const afterValue = after?.confirmed_value ?? null;
  if (beforeValue === afterValue && (before?.note ?? "") === (after?.note ?? "")) continue;
  const basis = after ?? before;
  changeHistory.push({
    city: basis.city,
    date: basis.date,
    pollutant: basis.pollutant,
    changed_at: importedAt,
    previous_confirmed_value: beforeValue,
    new_confirmed_value: afterValue,
    note: after?.note ?? "人工值已恢复为程序默认值",
    workbook: workbookPath,
  });
}

const output = {
  version: 1,
  policy: "年度Excel台账中的有效值为人工管理入口；与程序默认值不同时，人工值优先进入每日5图和文字简报。",
  imported_at: importedAt,
  source_workbook: workbookPath,
  overrides: [...currentMap.values()],
  change_history: changeHistory,
};
await fs.mkdir(path.dirname(overridesPath), { recursive: true });
const temporary = `${overridesPath}.${process.pid}.tmp`;
try {
  await fs.writeFile(temporary, JSON.stringify(output, null, 2), "utf8");
  await fs.rename(temporary, overridesPath);
} finally {
  await fs.rm(temporary, { force: true });
}
console.log(JSON.stringify({ overridesPath, overrideCount: currentMap.size, changeCount: changeHistory.length }));
