import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const [workbookPath, station = "", observationDatetime = "", pollutant = "", action = "", valueText = "", note = ""] = process.argv.slice(2);
if (!workbookPath) throw new Error("workbookPath is required");

// [BEGINNER-GUIDE] 函数 observationKey()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 生成观测定位键。对应正式导入时使用的字段 ──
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

const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(workbookPath));
const sheet = workbook.worksheets.getItem("四国控站小时人工质控");
const hourlyQcCells = sheet.getUsedRange(true).values;
const headers = hourlyQcCells[0].map((item) => String(item ?? "").trim());
const column = Object.fromEntries(headers.map((header, index) => [header, index]));

if (action === "__inspect__") {
  const actionHeaders = headers.filter((header) => header.endsWith("操作"));
  const nonBlankActionCount = hourlyQcCells.slice(1).reduce(
    (count, row) => count + actionHeaders.filter((header) => String(row[column[header]] ?? "").trim()).length,
    0,
  );
  console.log(JSON.stringify({
    headers,
    rowCount: hourlyQcCells.length - 1,
    firstObservation: String(hourlyQcCells[1]?.[column["观测时间"]] ?? ""),
    firstBlock: hourlyQcCells.slice(1, 5).map((row) => ({
      station: String(row[column["站点"]] ?? ""),
      observation: String(row[column["观测时间"]] ?? ""),
    })),
    lastBlock: hourlyQcCells.slice(-4).map((row) => ({
      station: String(row[column["站点"]] ?? ""),
      observation: String(row[column["观测时间"]] ?? ""),
    })),
    actionHeaders,
    nonBlankActionCount,
  }));
} else {
  if (!station || !observationDatetime || !pollutant || !action) {
    throw new Error("station, observationDatetime, pollutant and action are required");
  }
  const targetTime = observationKey(observationDatetime);
  const rowIndex = hourlyQcCells.slice(1).findIndex((row) =>
    String(row[column["站点"]] ?? "").trim() === station
    && observationKey(row[column["观测时间"]]) === targetTime
  );
  if (rowIndex < 0) throw new Error(`target row not found: ${station}/${observationDatetime}`);
  const actionHeader = `${pollutant.toUpperCase()}操作`;
  const valueHeader = `${pollutant.toUpperCase()}替换值`;
  if (!(actionHeader in column) || !(valueHeader in column) || !("人工备注" in column)) {
    throw new Error(`target pollutant columns not found: ${pollutant}`);
  }
  const excelRow = rowIndex + 2;
  sheet.getRangeByIndexes(excelRow - 1, column[actionHeader], 1, 1).values = [[action]];
  sheet.getRangeByIndexes(excelRow - 1, column[valueHeader], 1, 1).values = [[valueText === "" ? null : Number(valueText)]];
  sheet.getRangeByIndexes(excelRow - 1, column["人工备注"], 1, 1).values = [[note]];
  const output = await SpreadsheetFile.exportXlsx(workbook);
  await output.save(workbookPath);
  console.log(JSON.stringify({ workbookPath, excelRow, station, observationDatetime: targetTime, pollutant, action }));
}
