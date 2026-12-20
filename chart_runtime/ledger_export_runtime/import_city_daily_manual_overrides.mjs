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

if (!Array.isArray(previous?.overrides) || (previous.change_history != null && !Array.isArray(previous.change_history))) {
  throw new Error("已有人工确认台账结构无效，未覆盖原文件。");
}
const correctionMap = new Map();
for (const item of corrections.corrections ?? []) {
  correctionMap.set(`${item.city}|${item.date}|${item.pollutant}`, item);
}
const previousMap = new Map();
for (const item of previous.overrides) {
  if (!item?.city || !item.date || !item.pollutant || toNumber(item.confirmed_value) === null) {
    throw new Error("已有人工确认值缺少有效的城市、日期、指标或数值，未覆盖原文件。");
  }
  const key = `${item.city}|${item.date}|${item.pollutant}`;
  if (previousMap.has(key)) throw new Error(`已有人工确认台账含重复记录：${key}`);
  previousMap.set(key, item);
}

// [BEGINNER-GUIDE] 函数 toIsoDate()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 日期数值转换与人工填写前的对照值 ──
function toIsoDate(value) {
  if (typeof value === "string") {
    const match = value.match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (match) {
      const day = `${match[1]}-${match[2]}-${match[3]}`;
      const parsed = new Date(day);
      if (!Number.isNaN(parsed.valueOf()) && parsed.toISOString().slice(0, 10) === day) return day;
    }
  }
  if (value instanceof Date && !Number.isNaN(value.valueOf())) {
    return value.toISOString().slice(0, 10);
  }
  if (typeof value === "number" && Number.isFinite(value)) {
    const epoch = Date.UTC(1899, 11, 30);
    const parsed = new Date(epoch + Math.round(value) * 86400000);
    if (!Number.isNaN(parsed.valueOf())) return parsed.toISOString().slice(0, 10);
  }
  return null;
}

// [BEGINNER-GUIDE] 函数 toNumber()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function toNumber(value) {
  if (typeof value === "number" && Number.isFinite(value)) return value;
  if (typeof value === "string" && /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?$/.test(value.trim())) {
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
  if (headers.filter((name) => name === header).length !== 1) throw new Error(`台账缺少列或列名重复：${header}`);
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
const seenRows = new Set();
for (const [index, row] of values.slice(1).entries()) {
  const city = String(row[column["城市"]] ?? "").trim();
  const day = toIsoDate(row[column["日期"]]);
  if (row.every((value) => value == null || String(value).trim() === "")) continue;
  const rowNumber = index + 2;
  if (!city || !day) throw new Error(`台账第${rowNumber}行缺少有效的城市或日期。`);
  const cityDay = `${city}|${day}`;
  if (seenRows.has(cityDay)) throw new Error(`台账重复列出城市和日期：${city} ${day}。`);
  seenRows.add(cityDay);
  const note = String(row[column[noteHeader]] ?? "").trim();
  for (const [pollutant, header] of pollutantColumns) {
    const key = `${city}|${day}|${pollutant}`;
    const cell = row[column[header]];
    // 清空单元格不推断为撤销。恢复时填写当前程序默认值。
    if (cell == null || String(cell).trim() === "") continue;
    const entered = toNumber(cell);
    if (entered === null) throw new Error(`台账第${rowNumber}行“${header}”不是有效数值。`);
    const existing = previousMap.get(key);
    const sourceValue = getCityValueBeforeExcelOverride(city, day, pollutant);
    // 未取得程序默认值的旧行无法比较，保留原记录，等待对应材料补齐。
    if (sourceValue === null) continue;
    if (existing && Math.abs(entered - existing.confirmed_value) <= 1e-9 && (!note || note === existing.note)) {
      continue;
    }
    if (Math.abs(entered - sourceValue) <= 1e-9) {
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
