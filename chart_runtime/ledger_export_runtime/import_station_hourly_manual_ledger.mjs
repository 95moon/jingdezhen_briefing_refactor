import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";
import fs from "node:fs/promises";

const workbookPath = process.env.STATION_HOURLY_LEDGER_XLSX;
const ledgerPath = process.env.STATION_HOURLY_LEDGER_JSON;
const outputPath = process.env.STATION_HOURLY_MANUAL_IMPORT_JSON;
if (!workbookPath || !ledgerPath || !outputPath) {
  throw new Error("STATION_HOURLY_LEDGER_XLSX, STATION_HOURLY_LEDGER_JSON and STATION_HOURLY_MANUAL_IMPORT_JSON are required");
}

const pollutantOrder = ["PM2.5", "PM10", "SO2", "NO2", "CO", "O3"];
const ledger = JSON.parse(await fs.readFile(ledgerPath, "utf8"));
const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(workbookPath));
const sheet = workbook.worksheets.getItem("四国控站小时人工质控");
const hourlyQcCells = sheet.getUsedRange(true).values;
if (!Array.isArray(hourlyQcCells) || hourlyQcCells.length < 2) throw new Error("四国控站小时人工质控工作表没有数据。");
const headers = hourlyQcCells[0].map((item) => String(item ?? "").trim());
const required = ["站点", "观测时间", "人工备注"];
for (const pollutant of pollutantOrder) {
  required.push(`${pollutant}原始`, `${pollutant}操作`, `${pollutant}替换值`);
}
for (const header of required) {
  if (!headers.includes(header)) throw new Error(`小时人工宽表缺少列：${header}`);
}
const column = Object.fromEntries(headers.map((header, index) => [header, index]));
const allowed = new Set(["normal", "exclude", "replace"]);

// [BEGINNER-GUIDE] 函数 finiteNumber()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 小时观测定位键与人工操作字段。内部补零函数属于定位键 ──
function finiteNumber(value) {
  if (value === null || value === undefined || String(value).trim() === "") return null;
  const parsed = Number(value);
  return Number.isFinite(parsed) ? parsed : null;
}

// [BEGINNER-GUIDE] 函数 observationKey()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function observationKey(value) {
  if (typeof value === "string") {
    const match = value.trim().match(/^(\d{4}-\d{2}-\d{2})[ T](\d{2}):?(\d{2})?/);
    if (match) return `${match[1]}T${match[2]}:${match[3] ?? "00"}:00`;
  }
  if (value instanceof Date && !Number.isNaN(value.valueOf())) {
    // [BEGINNER-GUIDE] 函数 pad()
    // 关键输入：item；具体含义结合函数体中读取这些名称的位置理解。
    // 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
    const pad = (item) => String(item).padStart(2, "0");
    return `${value.getFullYear()}-${pad(value.getMonth() + 1)}-${pad(value.getDate())}T${pad(value.getHours())}:${pad(value.getMinutes())}:00`;
  }
  return null;
}

// [BEGINNER-GUIDE] 函数 displayAction()
// 关键输入：cell；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function displayAction(cell) {
  const action = String(cell?.manual_action ?? "normal").trim().toLowerCase() || "normal";
  const note = String(cell?.manual_note ?? "").trim();
  const manualValue = finiteNumber(cell?.manual_value);
  return action === "normal" && !note && manualValue === null ? "" : action;
}

// [BEGINNER-GUIDE] 函数 displayRowNote()
// 关键输入：record；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function displayRowNote(record) {
  const notes = [];
  for (const pollutant of pollutantOrder) {
    const cell = record.pollutants?.[pollutant] ?? {};
    if (!displayAction(cell)) continue;
    const note = String(cell.manual_note ?? "").trim();
    if (note) notes.push([pollutant, note]);
  }
  const unique = [...new Set(notes.map((item) => item[1]))];
  if (unique.length <= 1) return unique[0] ?? "";
  return notes.map(([pollutant, note]) => `${pollutant}：${note}`).join("；");
}

const changes = [];
const seen = new Set();
for (const row of hourlyQcCells.slice(1)) {
  const station = String(row[column["站点"]] ?? "").trim();
  const observationDatetime = observationKey(row[column["观测时间"]]);
  if (!station && !observationDatetime) continue;
  const record = ledger.records?.[station]?.[observationDatetime];
  if (!record) throw new Error(`小时人工宽表行找不到JSON raw：${station}/${observationDatetime}`);
  const key = `${station}|${observationDatetime}`;
  if (seen.has(key)) throw new Error(`小时人工宽表存在重复主键：${key}`);
  seen.add(key);

  const enteredNote = String(row[column["人工备注"]] ?? "").trim();
  const currentRowNote = displayRowNote(record);
  const rowNoteChanged = enteredNote !== currentRowNote;
  const entered = [];
  for (const pollutant of pollutantOrder) {
    const actionText = String(row[column[`${pollutant}操作`]] ?? "").trim().toLowerCase();
    if (actionText && !allowed.has(actionText)) {
      throw new Error(`${pollutant}操作无效：${key}/${actionText}`);
    }
    const action = actionText || "normal";
    const manualValue = finiteNumber(row[column[`${pollutant}替换值`]]);
    if (action === "replace" && manualValue === null) {
      throw new Error(`${pollutant} replace缺少替换值：${key}`);
    }
    entered.push({ pollutant, actionText, action, manualValue: action === "replace" ? manualValue : null });
  }
  if (enteredNote && !entered.some((item) => item.actionText)) {
    throw new Error(`人工备注没有对应的污染物操作：${key}`);
  }

  for (const item of entered) {
    const cell = record.pollutants?.[item.pollutant];
    if (!cell) throw new Error(`小时人工宽表缺少JSON污染物raw：${key}/${item.pollutant}`);
    const previousAction = String(cell.manual_action ?? "normal").trim().toLowerCase() || "normal";
    const previousValue = finiteNumber(cell.manual_value);
    const previousNote = String(cell.manual_note ?? "");
    const actionOrValueChanged = previousAction !== item.action || previousValue !== item.manualValue;
    let nextNote = "";
    if (item.actionText) {
      nextNote = rowNoteChanged || actionOrValueChanged ? enteredNote : previousNote;
    }
    if (previousAction === item.action && previousValue === item.manualValue && previousNote === nextNote) continue;
    changes.push({
      station,
      observation_datetime: observationDatetime,
      pollutant: item.pollutant,
      manual_action: item.action,
      manual_value: item.manualValue,
      manual_note: nextNote,
    });
  }
}

const output = {
  source_workbook: workbookPath,
  inspected_row_count: seen.size,
  layout: "wide",
  changes,
};
await fs.writeFile(outputPath, JSON.stringify(output, null, 2), "utf8");
console.log(JSON.stringify({ inspectedRowCount: seen.size, changeCount: changes.length, layout: "wide" }));
