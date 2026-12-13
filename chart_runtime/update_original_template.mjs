import fs from "node:fs/promises";
import path from "node:path";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const inputPath = process.env.TEMPLATE_XLSX;
const outputDir = process.env.TEMPLATE_OUTPUT_DIR;
const payloadPath = process.env.TEMPLATE_PAYLOAD;
const mode = process.env.TEMPLATE_MODE ?? "audit";

if (!inputPath || !outputDir) {
  throw new Error("TEMPLATE_XLSX and TEMPLATE_OUTPUT_DIR are required");
}

await fs.mkdir(outputDir, { recursive: true });
const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(inputPath));

if (mode === "audit") {
  const summary = await workbook.inspect({
    kind: "workbook,sheet,formula",
    maxChars: 50000,
    maxResults: 500,
    tableMaxRows: 8,
    tableMaxCols: 12,
  });
  await fs.writeFile(path.join(outputDir, "template_audit.ndjson"), summary.ndjson, "utf8");

  const drawings = await workbook.inspect({
    kind: "drawing",
    maxChars: 50000,
    maxResults: 200,
  });
  await fs.writeFile(path.join(outputDir, "template_drawings.ndjson"), drawings.ndjson, "utf8");

  const sheetNames = workbook.worksheets.items.map((sheet) => sheet.name);
  await fs.writeFile(
    path.join(outputDir, "template_sheets.json"),
    JSON.stringify(sheetNames, null, 2),
    "utf8",
  );
  console.log(JSON.stringify({ mode, sheetNames }));
  process.exit(0);
}

if (mode === "chart-audit") {
  const chartAudit = [];
  for (const sheet of workbook.worksheets.items) {
    for (const chart of sheet.charts.items) {
      chartAudit.push({
        sheet: sheet.name,
        name: chart.name,
        type: chart.type,
        title: chart.title,
        categories: chart.categories,
        series: chart.series.items.map((series) => ({
          name: series.name,
          categoryFormula: series.categoryFormula,
          formula: series.formula,
        })),
      });
    }
  }
  await fs.writeFile(
    path.join(outputDir, "template_charts.json"),
    JSON.stringify(chartAudit, null, 2),
    "utf8",
  );
  console.log(JSON.stringify({ mode, chartCount: chartAudit.length }));
  process.exit(0);
}

// [BEGINNER-GUIDE] 函数 parseIsoDate()
// 用途：把原始内容转换成后续计算方便使用的结构。
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 日期与排名排序 ──
function parseIsoDate(value) {
  const [year, month, day] = String(value).split("-").map(Number);
  return { year, month, day };
}

// [BEGINNER-GUIDE] 函数 chineseDate()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function chineseDate(value) {
  const { year, month, day } = parseIsoDate(value);
  return `${year}年${month}月${day}日`;
}

// [BEGINNER-GUIDE] 函数 periodTitle()
// 关键输入：startDate、endDate；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function periodTitle(startDate, endDate) {
  return `${chineseDate(startDate)}~${chineseDate(endDate)}`;
}

// [BEGINNER-GUIDE] 函数 excelDate()
// 关键输入：value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function excelDate(value) {
  const { year, month, day } = parseIsoDate(value);
  return new Date(Date.UTC(year, month - 1, day));
}

// [BEGINNER-GUIDE] 函数 rankAsc()
// 关键输入：values、current；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function rankAsc(values, current) {
  return 1 + values.filter((value) => value < current).length;
}

// [BEGINNER-GUIDE] 函数 sortedAccumulationRows()
// 关键输入：section；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function sortedAccumulationRows(section) {
  const cities = section.rows
    .filter((row) => row.city !== "江西省")
    .map((row, index) => ({ ...row, sourceIndex: index }))
    .sort(
      (left, right) =>
        Number(left.pm25_current) - Number(right.pm25_current) ||
        Number(right.city === "景德镇市") - Number(left.city === "景德镇市") ||
        left.sourceIndex - right.sourceIndex,
    );
  const province = section.rows.find((row) => row.city === "江西省");
  if (cities.length !== 11 || !province) {
    throw new Error("累计数据必须包含11个设区市和1行江西省。");
  }
  return { cities, province };
}

// [BEGINNER-GUIDE] 函数 writeAccumulationTable()
// 用途：把整理后的内容写入目标位置。
// 关键输入：sheet、section、startRow、monthly；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
// ── 累计、小时热力图、排名和保存渲染 ──
function writeAccumulationTable(sheet, section, startRow, monthly) {
  const { cities, province } = sortedAccumulationRows(section);
  const titleRow = startRow;
  const headerTopRow = startRow + 1;
  const headerBottomRow = startRow + 2;
  const firstDataRow = startRow + 3;
  const lastCityRow = firstDataRow + 10;
  const provinceRow = lastCityRow + 1;
  const noteRow = provinceRow + 1;
  const currentYear = Number(section.current_year);
  const priorYear = Number(section.prior_year);

  sheet.getRange(`D${titleRow}`).values = [[periodTitle(section.start_date, section.end_date)]];
  sheet.getRange(`E${headerBottomRow}`).values = [[
    monthly ? `${currentYear}年月\n累计` : `${currentYear}年\n累计`,
  ]];
  sheet.getRange(`G${headerBottomRow}`).values = [[
    monthly ? `${priorYear}年月\n同期` : `${priorYear}年\n同期`,
  ]];
  sheet.getRange(`J${headerBottomRow}`).values = [[
    monthly ? `${currentYear}年月\n累计` : `${currentYear}年\n累计`,
  ]];
  sheet.getRange(`L${headerBottomRow}`).values = [[
    monthly ? `${priorYear}年月\n同期` : `${priorYear}年\n同期`,
  ]];

  const inputValues = cities.map((row) => [
    row.city,
    Number(row.pm25_current),
    null,
    Number(row.pm25_prior),
    Number(row.pm25_growth),
    null,
    Number(row.good_current),
    null,
    Number(row.good_prior),
    Number(row.good_change),
    null,
    Number(row.pollution_days),
  ]);
  sheet.getRange(`D${firstDataRow}:O${lastCityRow}`).values = inputValues;

  for (let row = firstDataRow; row <= lastCityRow; row += 1) {
    sheet.getRange(`F${row}`).formulas = [[
      `=RANK.EQ(E${row},$E$${firstDataRow}:$E$${lastCityRow},1)`,
    ]];
    sheet.getRange(`I${row}`).formulas = [[
      `=RANK.EQ(H${row},$H$${firstDataRow}:$H$${lastCityRow},1)`,
    ]];
    sheet.getRange(`K${row}`).formulas = [[
      `=RANK.EQ(J${row},$J$${firstDataRow}:$J$${lastCityRow},0)`,
    ]];
    sheet.getRange(`N${row}`).formulas = [[
      `=RANK.EQ(M${row},$M$${firstDataRow}:$M$${lastCityRow},0)`,
    ]];
  }

  // 原模板中的黄色行是固定位置。排序改变后必须重新按城市名着色，
  // 否则会把与景德镇相邻的其他城市误标为黄底红字。
  sheet.getRange(`D${firstDataRow}:O${lastCityRow}`).format = {
    fill: "#FFFFFF",
    font: { color: "#000000", bold: false },
  };
  const jingdezhenRow =
    firstDataRow + cities.findIndex((row) => row.city === "景德镇市");
  sheet.getRange(`D${jingdezhenRow}:O${jingdezhenRow}`).format = {
    fill: "#FFFF00",
    font: { color: "#FF0000", bold: true },
  };

  sheet.getRange(`D${provinceRow}:O${provinceRow}`).values = [[
    province.city,
    Number(province.pm25_current),
    null,
    Number(province.pm25_prior),
    Number(province.pm25_growth),
    null,
    Number(province.good_current),
    null,
    Number(province.good_prior),
    Number(province.good_change),
    null,
    Number(province.pollution_days),
  ]];
  sheet.getRange(`D${noteRow}:O${noteRow}`).values = [[
    `备注：${currentYear}年当前值由当月以前审核（实况）和当月原始（实况）城市日均数据合并计算；${priorYear}年同期采用旧标准剔沙审核报表。`,
    null,
    null,
    null,
    null,
    null,
    null,
    null,
    null,
    null,
    null,
    null,
  ]];

  // 这些单元格的原模板格式保留不动；这里只固定数字显示精度。
  sheet.getRange(`E${firstDataRow}:E${provinceRow}`).format.numberFormat = "0.0";
  sheet.getRange(`G${firstDataRow}:G${provinceRow}`).format.numberFormat = "0.0";
  sheet.getRange(`H${firstDataRow}:H${provinceRow}`).format.numberFormat = "0.0";
  sheet.getRange(`J${firstDataRow}:J${provinceRow}`).format.numberFormat = "0.0";
  sheet.getRange(`L${firstDataRow}:L${provinceRow}`).format.numberFormat = "0.0";
  sheet.getRange(`M${firstDataRow}:M${provinceRow}`).format.numberFormat = "0.0";
}

// [BEGINNER-GUIDE] 函数 writeHourlyHeatmap()
// 用途：把整理后的内容写入目标位置。
// 关键输入：sheet、hourly；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function writeHourlyHeatmap(sheet, hourly) {
  if (hourly.hours.length !== 31) {
    throw new Error(`小时数据应为31小时，实际为${hourly.hours.length}小时。`);
  }
  sheet.getRange("D3").values = [[excelDate(hourly.start_date)]];
  sheet.getRange("AB3").values = [[excelDate(hourly.end_date)]];
  sheet.getRange("D4:AH4").values = [[...hourly.hours.map((item) => item.label)]];

  const firstRows = {
    "PM2.5": 5,
    PM10: 10,
    SO2: 15,
    NO2: 20,
    CO: 25,
    O3: 30,
  };
  for (const [pollutant, firstRow] of Object.entries(firstRows)) {
    const records = hourly.pollutants[pollutant];
    if (!Array.isArray(records) || records.length !== 4) {
      throw new Error(`${pollutant}必须包含4个国控站点。`);
    }
    for (let index = 0; index < records.length; index += 1) {
      const record = records[index];
      if (!Array.isArray(record.values) || record.values.length !== 31) {
        throw new Error(`${pollutant}/${record.station}必须包含31个小时值。`);
      }
      sheet.getRange(`C${firstRow + index}`).values = [[record.station]];
      sheet.getRange(`D${firstRow + index}:AH${firstRow + index}`).values = [[
        ...record.values.map((value) => (value == null ? null : Number(value))),
      ]];
    }
  }
  for (const separatorRow of [9, 14, 19, 24, 29]) {
    sheet.getRange(`D${separatorRow}:AH${separatorRow}`).values = [
      Array(31).fill(null),
    ];
  }
}

// [BEGINNER-GUIDE] 函数 classificationIndex()
// 关键输入：pollutant、value；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function classificationIndex(pollutant, value) {
  const thresholds =
    pollutant === "PM2.5"
      ? [35, 75, 115, 150, 250]
      : [100, 160, 215, 265, 800];
  const index = thresholds.findIndex((threshold) => value <= threshold);
  return index === -1 ? 5 : index;
}

// [BEGINNER-GUIDE] 函数 sortedDailyRows()
// 关键输入：payload、pollutant；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function sortedDailyRows(payload, pollutant) {
  const pollutantKey = pollutant === "PM2.5" ? "pm25" : "o3";
  return payload.daily.rows
    .map((row, index) => ({
      city: row.city,
      value: Number(row[pollutantKey]),
      sourceIndex: index,
    }))
    .sort(
      (left, right) =>
        left.value - right.value || left.sourceIndex - right.sourceIndex,
    );
}

// [BEGINNER-GUIDE] 函数 writeRankingSheet()
// 用途：把整理后的内容写入目标位置。
// 关键输入：sheet、payload、pollutant；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
function writeRankingSheet(sheet, payload, pollutant) {
  const dailyRankingRows = sortedDailyRows(payload, pollutant);
  if (dailyRankingRows.length !== 11 || dailyRankingRows.some((row) => !Number.isFinite(row.value))) {
    throw new Error(`${pollutant}日排名必须包含11个有效城市值。`);
  }
  const values = dailyRankingRows.map((row) => row.value);
  const ranked = dailyRankingRows.map((row) => ({
    ...row,
    rank: rankAsc(values, row.value),
  }));
  const isPm25 = pollutant === "PM2.5";
  const chartFirstRow = isPm25 ? 3 : 5;
  const titleCell = isPm25 ? "B16" : "B18";
  const helperFirstRow = isPm25 ? 24 : 28;
  const displayLabel = isPm25 ? "PM2.5" : "O3";

  sheet.getRange(`A${chartFirstRow}:C${chartFirstRow + 10}`).values = ranked.map(
    (row) => [row.rank, row.city, row.value],
  );
  sheet.getRange(`E${chartFirstRow}:M${chartFirstRow + 10}`).values = ranked.map(
    (row) => {
      const classes = Array(6).fill(0);
      classes[classificationIndex(pollutant, row.value)] = row.value;
      // artifact-tool 不保留原 Excel 分类轴的纵排标签设置。使用逐字换行，
      // 让程序截图和原 Excel 的“城市名纵排”效果一致。
      const verticalCity = [...row.city].join("\n");
      return [row.rank, verticalCity, row.value, ...classes];
    },
  );
  // 原模板的图表标题公式会在日期后自动拼接“全省××排名”。
  sheet.getRange(titleCell).values = [[chineseDate(payload.daily.date)]];
  sheet.getRange(`Q${helperFirstRow}:AA${helperFirstRow}`).values = [[
    ...ranked.map((row) => row.rank),
  ]];
  sheet.getRange(`Q${helperFirstRow + 1}:AA${helperFirstRow + 1}`).values = [[
    ...ranked.map((row) => row.value),
  ]];

  // 保留原模板中的原始数据区，便于人工核查和后续公式追踪。
  if (isPm25) {
    sheet.getRange("B19:D29").values = payload.daily.rows.map((row) => [
      row.city,
      Number(row.pm25),
      rankAsc(values, Number(row.pm25)),
    ]);
  }
}

// [BEGINNER-GUIDE] 函数 saveRender()
// 用途：保存当前处理结果供后续步骤使用。
// 关键输入：sheetName、range、fileName、scale = 1.4；具体含义结合函数体中读取这些名称的位置理解。
// 阅读方法：先找文件读写、工作簿操作和异常分支，再看返回值交给哪个步骤。
async function saveRender(sheetName, range, fileName, scale = 1.4) {
  const preview = await workbook.render({
    sheetName,
    range,
    scale,
    format: "png",
  });
  await fs.writeFile(
    path.join(outputDir, fileName),
    new Uint8Array(await preview.arrayBuffer()),
  );
}

if (mode === "update") {
  if (!payloadPath) {
    throw new Error("TEMPLATE_PAYLOAD is required in update mode");
  }
const payload = JSON.parse(await fs.readFile(payloadPath, "utf8"));
const outputDate = process.env.TEMPLATE_OUTPUT_DATE ?? payload.daily.date;
  const accumulationSheet = workbook.worksheets.getItem("年累计月累计结果");
  const hourlySheet = workbook.worksheets.getItem("国控站点逐小时结果");
  const pm25Sheet = workbook.worksheets.getItem("PM2.5全省排名");
  const o3Sheet = workbook.worksheets.getItem("O3全省排名");

  writeAccumulationTable(accumulationSheet, payload.year, 37, false);
  writeAccumulationTable(accumulationSheet, payload.month, 101, true);
  writeHourlyHeatmap(hourlySheet, payload.hourly);
  writeRankingSheet(pm25Sheet, payload, "PM2.5");
  writeRankingSheet(o3Sheet, payload, "O3");

  const checks = {
    year: await workbook.inspect({
      kind: "table",
      range: "年累计月累计结果!D37:O52",
      include: "values,formulas",
      tableMaxRows: 20,
      tableMaxCols: 12,
      maxChars: 16000,
    }),
    month: await workbook.inspect({
      kind: "table",
      range: "年累计月累计结果!D101:O116",
      include: "values,formulas",
      tableMaxRows: 20,
      tableMaxCols: 12,
      maxChars: 16000,
    }),
    hourly: await workbook.inspect({
      kind: "table",
      range: "国控站点逐小时结果!B3:AH33",
      include: "values,formulas",
      tableMaxRows: 35,
      tableMaxCols: 35,
      maxChars: 40000,
    }),
    pm25: await workbook.inspect({
      kind: "table",
      range: "PM2.5全省排名!A1:AA29",
      include: "values,formulas",
      tableMaxRows: 30,
      tableMaxCols: 30,
      maxChars: 24000,
    }),
    o3: await workbook.inspect({
      kind: "table",
      range: "O3全省排名!A1:AA29",
      include: "values,formulas",
      tableMaxRows: 30,
      tableMaxCols: 30,
      maxChars: 24000,
    }),
  };
  await fs.writeFile(
    path.join(outputDir, "模板更新检查.ndjson"),
    Object.entries(checks)
      .map(([name, result]) => JSON.stringify({ name, ndjson: result.ndjson }))
      .join("\n"),
    "utf8",
  );
  const errorSearch = "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A";
  const errorTargets = [
    ["年累计", "年累计月累计结果", "D37:O52"],
    ["月累计", "年累计月累计结果", "D101:O116"],
    ["小时热力图", "国控站点逐小时结果", "B3:AH33"],
    ["PM2.5排名", "PM2.5全省排名", "A1:AA29"],
    ["O3排名", "O3全省排名", "A1:AA29"],
  ];
  const targetErrors = [];
  for (const [label, sheetId, range] of errorTargets) {
    const result = await workbook.inspect({
      kind: "match",
      searchTerm: errorSearch,
      sheetId,
      range,
      options: { useRegex: true, maxResults: 100 },
      maxChars: 12000,
    });
    targetErrors.push(JSON.stringify({ label, ndjson: result.ndjson }));
  }
  await fs.writeFile(
    path.join(outputDir, "模板目标区域公式错误.ndjson"),
    targetErrors.join("\n"),
    "utf8",
  );

  const outputName =
    process.env.TEMPLATE_OUTPUT_NAME ??
    `空气质量模板更新_${outputDate}.xlsx`;
  const exported = await SpreadsheetFile.exportXlsx(workbook);
  await exported.save(path.join(outputDir, outputName));

  if (process.env.TEMPLATE_SKIP_RENDER !== "1") {
  await saveRender(
    "年累计月累计结果",
    "D37:O52",
    `年累计_${outputDate}.png`,
  );
  await saveRender(
    "年累计月累计结果",
    "D101:O116",
    `月累计_${outputDate}.png`,
  );
  await saveRender(
    "国控站点逐小时结果",
    "B3:AH33",
    `小时热力图_${outputDate}.png`,
    1.15,
  );
  await saveRender(
    "PM2.5全省排名",
    "O1:AC26",
    `PM2.5全省排名_${outputDate}.png`,
    1.1,
  );
  await saveRender(
    "O3全省排名",
    "O1:AC30",
    `O3全省排名_${outputDate}.png`,
    1.1,
  );
  }
  await fs.rm(path.join(outputDir, `${outputName}.inspect.ndjson`), {
    force: true,
  });

  console.log(
    JSON.stringify({
      mode,
      workbook: path.join(outputDir, outputName),
      dataDate: payload.daily.date,
    }),
  );
  process.exit(0);
}

throw new Error(`Unsupported TEMPLATE_MODE: ${mode}`);
