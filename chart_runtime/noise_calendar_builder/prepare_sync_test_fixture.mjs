import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const [annualPath, weeklyPath] = process.argv.slice(2);
if (!annualPath || !weeklyPath) throw new Error("需要全年台账和周临时台账路径。");

// [BEGINNER-GUIDE] 函数 text()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 测试日期和声源写入，强调操作测试副本 ──
function text(value) {
  return String(value ?? "").trim();
}

// [BEGINNER-GUIDE] 函数 isoDate()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function isoDate(value) {
  if (value instanceof Date && !Number.isNaN(value.valueOf())) {
    return `${value.getFullYear()}-${String(value.getMonth() + 1).padStart(2, "0")}-${String(value.getDate()).padStart(2, "0")}`;
  }
  if (typeof value === "number" && Number.isFinite(value)) {
    const date = new Date(Date.UTC(1899, 11, 30) + Math.floor(value) * 86400000);
    return date.toISOString().slice(0, 10);
  }
  const chinese = /^(\d{4})年(\d{1,2})月(\d{1,2})日$/u.exec(text(value));
  if (chinese) return `${chinese[1]}-${String(Number(chinese[2])).padStart(2, "0")}-${String(Number(chinese[3])).padStart(2, "0")}`;
  return text(value).slice(0, 10);
}

// [BEGINNER-GUIDE] 函数 writeSource()
// 用途：把整理后的内容写入目标位置。
// 关键输入：filePath、sheetName、headerRow、firstDataRow、day、site；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
async function writeSource(filePath, sheetName, headerRow, firstDataRow, day, site, source) {
  const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(filePath));
  const sheet = workbook.worksheets.getItem(sheetName);
  const fixtureSheetCells = sheet.getUsedRange().values;
  const siteColumn = fixtureSheetCells[headerRow].findIndex((value) => text(value).replace(/\s+/gu, "").includes(site));
  if (siteColumn < 0) throw new Error(`${sheetName}未找到站点：${site}`);
  const row = fixtureSheetCells.findIndex((value, index) => index >= firstDataRow && isoDate(value?.[0]) === day);
  if (row < 0) throw new Error(`${sheetName}未找到日期：${day}`);
  fixtureSheetCells[row][siteColumn + 1] = source;
  sheet.getRange(`A1:P${fixtureSheetCells.length}`).values = fixtureSheetCells;
  const output = await SpreadsheetFile.exportXlsx(workbook);
  await output.save(filePath);
}

await writeSource(annualPath, "全年历史台账", 0, 2, "2026-08-12", "景兴大道", "全年直填测试声源");
await writeSource(weeklyPath, "每日确认周表", 1, 3, "2026-08-15", "珠山区新村街道", "周表转入测试声源");
await writeSource(weeklyPath, "每日确认周表", 1, 3, "2026-08-15", "珠山区新厂街道", "交通噪声");
console.log(`ANNUAL_FIXTURE=${annualPath}`);
console.log(`WEEKLY_FIXTURE=${weeklyPath}`);
