import fs from "node:fs/promises";
import path from "node:path";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const outputDir = process.argv[2] || path.resolve("../../outputs");
const previewDir = path.resolve("previews");
await fs.mkdir(outputDir, { recursive: true });
await fs.mkdir(previewDir, { recursive: true });

const workbook = Workbook.create();
const setup = workbook.worksheets.add("Survey Setup");
const blueprint = workbook.worksheets.add("Form Blueprint");
const responses = workbook.worksheets.add("Responses");
const dashboard = workbook.worksheets.add("Dashboard");
const options = workbook.worksheets.add("Options");

const navy = "#123B5D";
const blue = "#1E5A88";
const paleBlue = "#EAF3F8";
const gold = "#D8A431";
const paleGold = "#FFF6DD";
const ink = "#243746";
const muted = "#667784";
const green = "#DDF3E8";
const amber = "#FFF0C2";
const red = "#F9DEDC";
const line = "#D8E1E8";

for (const sheet of [setup, blueprint, responses, dashboard, options]) {
  sheet.showGridLines = false;
  sheet.getRange("A1:Z400").format.font = { name: "Aptos", size: 10, color: ink };
}

// -------------------- Survey Setup --------------------
setup.getRange("A1:D1").merge();
setup.getRange("A1").values = [["HKUST Enrollment Workshop · 需求调查设置"]];
setup.getRange("A1:D1").format = {
  fill: navy,
  font: { name: "Aptos Display", size: 20, bold: true, color: "#FFFFFF" },
  verticalAlignment: "center",
};
setup.getRange("A1:D1").format.rowHeightPx = 44;

setup.getRange("A2:D2").merge();
setup.getRange("A2").values = [["用于 Microsoft Forms（HKUST @connect.ust.hk）建表、审核与后续网页内容规划。黄色单元格需要负责人确认。"]];
setup.getRange("A2:D2").format = { fill: paleGold, font: { color: ink, italic: true }, wrapText: true };
setup.getRange("A2:D2").format.rowHeightPx = 38;

setup.getRange("A4:D4").values = [["设置项", "建议值", "负责人确认", "说明"]];
setup.getRange("A5:D16").values = [
  ["表单标题", "HKUST Enrollment Workshop 需求调查", "待确认", "可加入组名，例如 1️⃣點點选课 Workshop"],
  ["填写对象", "组仔女 / Year 1 students", "待确认", "需要其他年级时可扩展"],
  ["账号范围", "仅 HKUST 组织账号", "待确认", "在 Microsoft Forms 选择 Only people in my organization can respond"],
  ["身份记录", "记录姓名与 @connect.ust.hk 邮箱", "待确认", "优先使用 Forms 自动记录身份，不重复询问敏感信息"],
  ["每人提交次数", "1 次；允许截止前修改", "待确认", "减少重复数据，同时方便更新问题"],
  ["开放日期", "TBD", "待确认", "建议至少开放 3–5 天"],
  ["截止日期", "TBD", "待确认", "至少早于 Workshop 48 小时"],
  ["匿名展示", "仅展示汇总结果", "待确认", "个别问题只在获得明确同意后匿名引用"],
  ["照片收集", "不收集", "已建议", "此阶段只调查需求，减少不必要的个人资料"],
  ["必填策略", "核心需求必填；开放题选填", "已建议", "降低填写负担，预计 3–5 分钟完成"],
  ["表单语言", "中文为主，保留英文课程术语", "待确认", "也可改为中英双语"],
  ["发布方式", "群聊发送 Forms 链接", "待确认", "提醒仅用 @connect.ust.hk 登录"],
];
const setupTable = setup.tables.add("A4:D16", true, "SurveySettingsTable");
setupTable.style = "TableStyleMedium2";
setup.getRange("C5:C16").format.fill = paleGold;
setup.getRange("A4:D16").format.wrapText = true;
setup.getRange("A4:D4").format.font = { bold: true, color: "#FFFFFF" };
setup.getRange("A4:D4").format.fill = blue;
setup.getRange("A:D").format.verticalAlignment = "top";
setup.getRange("A:A").format.columnWidthPx = 145;
setup.getRange("B:B").format.columnWidthPx = 270;
setup.getRange("C:C").format.columnWidthPx = 115;
setup.getRange("D:D").format.columnWidthPx = 360;
setup.getRange("A5:D16").format.rowHeightPx = 40;
setup.freezePanes.freezeRows(4);

// -------------------- Form Blueprint --------------------
blueprint.getRange("A1:G1").merge();
blueprint.getRange("A1").values = [["Microsoft Forms 建表蓝图"]];
blueprint.getRange("A1:G1").format = {
  fill: navy,
  font: { name: "Aptos Display", size: 20, bold: true, color: "#FFFFFF" },
  verticalAlignment: "center",
};
blueprint.getRange("A1:G1").format.rowHeightPx = 44;
blueprint.getRange("A2:G2").merge();
blueprint.getRange("A2").values = [["按 QID 顺序在 Microsoft Forms 建立问题；“字段名”与 Responses 表头一致，后续可直接导入网页数据流程。"]];
blueprint.getRange("A2:G2").format = { fill: paleBlue, font: { color: muted, italic: true }, wrapText: true };

const formRows = [
  ["Q01", "基本资料", "显示姓名 / 昵称", "Display name", "Text · Short answer", "是", "仅用于负责人识别；网页不自动公开"],
  ["Q02", "基本资料", "你所属的学院 / School 是？", "School", "Choice · Single", "是", "Science | Engineering | Business | Humanities & Social Science | Interdisciplinary / Academy | Undeclared / Not sure | Other"],
  ["Q03", "基本资料", "目前计划修读的专业 / Program 是？", "Intended program", "Text · Short answer", "否", "尚未决定可填写 Undeclared / Not sure"],
  ["Q04", "基本资料", "你的入学课程背景是？", "Entry curriculum", "Choice · Single", "否", "HKDSE | IB | A-Level | AP | Local non-DSE | Transfer | Other / Prefer not to say"],
  ["Q05", "选课现状", "你目前处于哪个选课阶段？", "Enrollment status", "Choice · Single", "是", "Not started | Planning courses | Ready to enroll | Enrolled but need changes | Waitlist / quota issue | Timetable conflict | Need advisor help | Other"],
  ["Q06", "选课现状", "你对独立完成选课有多大信心？", "Confidence (1-5)", "Rating · 1–5", "是", "1 = 完全不知道从哪里开始；5 = 可以独立完成"],
  ["Q07", "Workshop 内容", "你最希望 Workshop 讲哪些内容？（可多选）", "Workshop topics", "Choice · Multiple", "是", "SIS / Student Center 操作 | 课程要求与 Study Plan | Common Core / 通识 | Prerequisite / Exclusion | Add/Drop / Swap | Waitlist / Quota | 时间表冲突 | Transfer Credit | Major / Minor | 选课资源与工作量判断 | Live Q&A"],
  ["Q08", "Workshop 内容", "有哪些课程代码或具体问题希望现场讲解？", "Courses / questions", "Text · Long answer", "否", "例如 MATH 1012、LANG 课程、候补名单、时间冲突；避免填写私人资料"],
  ["Q09", "Workshop 内容", "你现在最大的选课担忧是什么？", "Biggest concern", "Text · Long answer", "否", "用于整理匿名案例与 FAQ"],
  ["Q10", "Workshop 安排", "你偏好的 Workshop 形式是？", "Preferred format", "Choice · Single", "是", "In person | Zoom live | Hybrid | Recording + notes | No preference"],
  ["Q11", "Workshop 安排", "你方便参加的时间是？（可多选）", "Preferred time", "Choice · Multiple", "是", "Weekday daytime | Weekday evening | Saturday daytime | Saturday evening | Sunday daytime | Sunday evening"],
  ["Q12", "Workshop 安排", "你偏好的讲解语言是？", "Preferred language", "Choice · Single", "是", "普通话 | Cantonese | English | 中英双语 | 无所谓"],
  ["Q13", "Workshop 安排", "这项需求的紧急程度是？", "Urgency", "Choice · Single", "是", "High — 近期必须完成 | Medium — 希望 Workshop 解答 | Low — 了解即可"],
  ["Q14", "跟进与隐私", "是否希望组家长就你的问题单独跟进？", "Follow-up needed", "Choice · Single", "是", "Yes | No"],
  ["Q15", "跟进与隐私", "是否同意将你的问题匿名整理到 Workshop 网页或 FAQ？", "Anonymous quote consent", "Choice · Single", "是", "Yes | No；不公开姓名、邮箱或可识别资料"],
  ["Q16", "跟进与隐私", "还有什么希望我们知道的吗？", "Other notes", "Text · Long answer", "否", "开放补充"],
];
blueprint.getRange("A4:G4").values = [["QID", "分区", "问题文本", "字段名", "题型", "必填", "选项 / 说明"]];
blueprint.getRange(`A5:G${4 + formRows.length}`).values = formRows;
const blueprintTable = blueprint.tables.add(`A4:G${4 + formRows.length}`, true, "FormBlueprintTable");
blueprintTable.style = "TableStyleMedium2";
blueprint.getRange("A4:G4").format = { fill: blue, font: { bold: true, color: "#FFFFFF" }, wrapText: true };
blueprint.getRange(`A5:G${4 + formRows.length}`).format.wrapText = true;
blueprint.getRange("A:A").format.columnWidthPx = 58;
blueprint.getRange("B:B").format.columnWidthPx = 98;
blueprint.getRange("C:C").format.columnWidthPx = 285;
blueprint.getRange("D:D").format.columnWidthPx = 150;
blueprint.getRange("E:E").format.columnWidthPx = 150;
blueprint.getRange("F:F").format.columnWidthPx = 62;
blueprint.getRange("G:G").format.columnWidthPx = 450;
blueprint.getRange(`A5:G${4 + formRows.length}`).format.rowHeightPx = 54;
blueprint.freezePanes.freezeRows(4);

// -------------------- Options --------------------
options.getRange("A1:K1").merge();
options.getRange("A1").values = [["选项字典 · Responses 数据验证与 Dashboard 汇总来源"]];
options.getRange("A1:K1").format = {
  fill: navy,
  font: { name: "Aptos Display", size: 18, bold: true, color: "#FFFFFF" },
  verticalAlignment: "center",
};
options.getRange("A1:K1").format.rowHeightPx = 42;
options.getRange("A3:K3").values = [["School", "Entry curriculum", "Enrollment status", "Confidence", "Workshop topics", "Preferred format", "Preferred time", "Preferred language", "Urgency", "Yes / No", "Follow-up status"]];
options.getRange("A4:K15").values = [
  ["Science", "HKDSE", "Not started", 1, "SIS / Student Center 操作", "In person", "Weekday daytime", "普通话", "High", "Yes", "Not started"],
  ["Engineering", "IB", "Planning courses", 2, "课程要求与 Study Plan", "Zoom live", "Weekday evening", "Cantonese", "Medium", "No", "Contacted"],
  ["Business", "A-Level", "Ready to enroll", 3, "Common Core / 通识", "Hybrid", "Saturday daytime", "English", "Low", null, "Resolved"],
  ["Humanities & Social Science", "AP", "Enrolled but need changes", 4, "Prerequisite / Exclusion", "Recording + notes", "Saturday evening", "中英双语", null, null, "No follow-up"],
  ["Interdisciplinary / Academy", "Local non-DSE", "Waitlist / quota issue", 5, "Add/Drop / Swap", "No preference", "Sunday daytime", "无所谓", null, null, null],
  ["Undeclared / Not sure", "Transfer", "Timetable conflict", null, "Waitlist / Quota", null, "Sunday evening", null, null, null, null],
  ["Other", "Other / Prefer not to say", "Need advisor help", null, "时间表冲突", null, null, null, null, null, null],
  [null, null, "Other", null, "Transfer Credit", null, null, null, null, null, null],
  [null, null, null, null, "Major / Minor", null, null, null, null, null, null],
  [null, null, null, null, "选课资源与工作量判断", null, null, null, null, null, null],
  [null, null, null, null, "Live Q&A", null, null, null, null, null, null],
  [null, null, null, null, null, null, null, null, null, null, null],
];
options.getRange("A3:K3").format = { fill: blue, font: { bold: true, color: "#FFFFFF" }, wrapText: true };
options.getRange("A3:K15").format.borders = { preset: "inside", style: "thin", color: line };
for (const col of ["A", "B", "C", "E", "F", "G", "H", "I", "J", "K"]) options.getRange(`${col}:${col}`).format.columnWidthPx = 175;
options.getRange("D:D").format.columnWidthPx = 90;
options.getRange("A3:K15").format.wrapText = true;
options.freezePanes.freezeRows(3);

// -------------------- Responses --------------------
responses.getRange("A1:S1").merge();
responses.getRange("A1").values = [["Responses · 将 Microsoft Forms 导出的回答按相同字段粘贴到这里"]];
responses.getRange("A1:S1").format = {
  fill: navy,
  font: { name: "Aptos Display", size: 18, bold: true, color: "#FFFFFF" },
  verticalAlignment: "center",
};
responses.getRange("A1:S1").format.rowHeightPx = 42;
responses.getRange("A2:S2").merge();
responses.getRange("A2").values = [["黄色列为负责人内部处理字段。不要将 HKUST Email 或可识别资料发布到公开网页。多选答案请保留为同一单元格文本。"]];
responses.getRange("A2:S2").format = { fill: paleGold, font: { color: ink, italic: true }, wrapText: true };

const responseHeaders = ["Timestamp", "Display name", "HKUST Email", "School", "Intended program", "Entry curriculum", "Enrollment status", "Confidence (1-5)", "Workshop topics", "Courses / questions", "Biggest concern", "Preferred format", "Preferred time", "Preferred language", "Urgency", "Follow-up needed", "Anonymous quote consent", "Follow-up status", "Organizer notes"];
responses.getRange("A3:S3").values = [responseHeaders];
responses.getRange("A4:S303").values = Array.from({ length: 300 }, () => Array(19).fill(null));
const responseTable = responses.tables.add("A3:S303", true, "WorkshopResponsesTable");
responseTable.style = "TableStyleMedium2";
responses.getRange("A3:S3").format = { fill: blue, font: { bold: true, color: "#FFFFFF" }, wrapText: true };
responses.getRange("R4:S303").format.fill = paleGold;
responses.getRange("A4:S303").format.verticalAlignment = "top";
responses.getRange("A4:S303").format.wrapText = true;
responses.getRange("A4:A303").setNumberFormat("yyyy-mm-dd hh:mm");
responses.getRange("H4:H303").setNumberFormat("0");

responses.getRange("D4:D303").dataValidation = { rule: { type: "list", formula1: "'Options'!$A$4:$A$10" } };
responses.getRange("F4:F303").dataValidation = { rule: { type: "list", formula1: "'Options'!$B$4:$B$10" } };
responses.getRange("G4:G303").dataValidation = { rule: { type: "list", formula1: "'Options'!$C$4:$C$11" } };
responses.getRange("H4:H303").dataValidation = { rule: { type: "whole", operator: "between", formula1: 1, formula2: 5 } };
responses.getRange("L4:L303").dataValidation = { rule: { type: "list", formula1: "'Options'!$F$4:$F$8" } };
responses.getRange("N4:N303").dataValidation = { rule: { type: "list", formula1: "'Options'!$H$4:$H$8" } };
responses.getRange("O4:O303").dataValidation = { rule: { type: "list", formula1: "'Options'!$I$4:$I$6" } };
responses.getRange("P4:Q303").dataValidation = { rule: { type: "list", formula1: "'Options'!$J$4:$J$5" } };
responses.getRange("R4:R303").dataValidation = { rule: { type: "list", formula1: "'Options'!$K$4:$K$7" } };

responses.getRange("H4:H303").conditionalFormats.add("colorScale", { colors: ["#F4CCCC", "#FFE599", "#D9EAD3"], thresholds: ["min", "50%", "max"] });
responses.getRange("O4:O303").conditionalFormats.add("containsText", { text: "High", format: { fill: red, font: { bold: true, color: "#9C0006" } } });
responses.getRange("O4:O303").conditionalFormats.add("containsText", { text: "Medium", format: { fill: amber, font: { color: "#7F6000" } } });
responses.getRange("O4:O303").conditionalFormats.add("containsText", { text: "Low", format: { fill: green, font: { color: "#006100" } } });
responses.getRange("R4:R303").conditionalFormats.add("containsText", { text: "Resolved", format: { fill: green, font: { bold: true, color: "#006100" } } });

const responseWidths = [145, 120, 210, 175, 155, 140, 190, 100, 310, 320, 290, 150, 220, 130, 150, 130, 175, 135, 260];
responseWidths.forEach((width, index) => responses.getRangeByIndexes(0, index, 303, 1).format.columnWidthPx = width);
responses.getRange("A3:S3").format.rowHeightPx = 52;
responses.getRange("A4:S20").format.rowHeightPx = 42;
responses.freezePanes.freezeRows(3);
responses.freezePanes.freezeColumns(3);

// -------------------- Dashboard --------------------
dashboard.getRange("A1:L1").merge();
dashboard.getRange("A1").values = [["Enrollment Workshop · 需求概览"]];
dashboard.getRange("A1:L1").format = {
  fill: navy,
  font: { name: "Aptos Display", size: 20, bold: true, color: "#FFFFFF" },
  verticalAlignment: "center",
};
dashboard.getRange("A1:L1").format.rowHeightPx = 44;
dashboard.getRange("A2:L2").merge();
dashboard.getRange("A2").values = [["将 Forms 回答粘贴到 Responses 后，本页会自动汇总。多选题使用关键词匹配；发布前请人工阅读开放题。"]];
dashboard.getRange("A2:L2").format = { fill: paleBlue, font: { color: muted, italic: true }, wrapText: true };

const cards = [
  { label: "有效回答", range: "A4:C4", valueRange: "A5:C6", formula: "=COUNTIF('Responses'!$B$4:$B$303,\"<>\")", fill: paleBlue },
  { label: "高紧急需求", range: "D4:F4", valueRange: "D5:F6", formula: "=COUNTIF('Responses'!$O$4:$O$303,\"High*\")", fill: red },
  { label: "尚未开始选课", range: "G4:I4", valueRange: "G5:I6", formula: "=COUNTIF('Responses'!$G$4:$G$303,\"Not started\")", fill: amber },
  { label: "需要单独跟进", range: "J4:L4", valueRange: "J5:L6", formula: "=COUNTIF('Responses'!$P$4:$P$303,\"Yes\")", fill: green },
];
for (const card of cards) {
  dashboard.getRange(card.range).merge();
  dashboard.getRange(card.range.split(":")[0]).values = [[card.label]];
  dashboard.getRange(card.range).format = { fill: navy, font: { bold: true, color: "#FFFFFF" }, horizontalAlignment: "center", verticalAlignment: "center" };
  dashboard.getRange(card.valueRange).merge();
  dashboard.getRange(card.valueRange.split(":")[0]).formulas = [[card.formula]];
  dashboard.getRange(card.valueRange).format = { fill: card.fill, font: { size: 24, bold: true, color: navy }, horizontalAlignment: "center", verticalAlignment: "center", borders: { preset: "outside", style: "thin", color: line } };
}

dashboard.getRange("A8:B8").values = [["School", "Responses"]];
dashboard.getRange("A9:A15").values = [["Science"], ["Engineering"], ["Business"], ["Humanities & Social Science"], ["Interdisciplinary / Academy"], ["Undeclared / Not sure"], ["Other"]];
dashboard.getRange("B9").formulas = [["=COUNTIF('Responses'!$D$4:$D$303,A9)"]];
dashboard.getRange("B9:B15").fillDown();

dashboard.getRange("D8:E8").values = [["Workshop topic", "Requests"]];
dashboard.getRange("D9:D19").values = [["SIS / Student Center 操作"], ["课程要求与 Study Plan"], ["Common Core / 通识"], ["Prerequisite / Exclusion"], ["Add/Drop / Swap"], ["Waitlist / Quota"], ["时间表冲突"], ["Transfer Credit"], ["Major / Minor"], ["选课资源与工作量判断"], ["Live Q&A"]];
dashboard.getRange("E9").formulas = [["=COUNTIF('Responses'!$I$4:$I$303,\"*\"&D9&\"*\")"]];
dashboard.getRange("E9:E19").fillDown();

dashboard.getRange("G8:H8").values = [["Preferred format", "Responses"]];
dashboard.getRange("G9:G13").values = [["In person"], ["Zoom live"], ["Hybrid"], ["Recording + notes"], ["No preference"]];
dashboard.getRange("H9").formulas = [["=COUNTIF('Responses'!$L$4:$L$303,G9)"]];
dashboard.getRange("H9:H13").fillDown();

dashboard.getRange("J8:K8").values = [["Urgency", "Responses"]];
dashboard.getRange("J9:J11").values = [["High"], ["Medium"], ["Low"]];
dashboard.getRange("K9").formulas = [["=COUNTIF('Responses'!$O$4:$O$303,J9&\"*\")"]];
dashboard.getRange("K9:K11").fillDown();

for (const header of ["A8:B8", "D8:E8", "G8:H8", "J8:K8"]) {
  dashboard.getRange(header).format = { fill: blue, font: { bold: true, color: "#FFFFFF" }, borders: { preset: "outside", style: "thin", color: line } };
}
for (const body of ["A9:B15", "D9:E19", "G9:H13", "J9:K11"]) {
  dashboard.getRange(body).format.borders = { preset: "inside", style: "thin", color: line };
}
dashboard.getRange("B9:B15").conditionalFormats.add("dataBar", { color: blue, gradient: true });
dashboard.getRange("E9:E19").conditionalFormats.add("dataBar", { color: gold, gradient: true });
dashboard.getRange("H9:H13").conditionalFormats.add("dataBar", { color: blue, gradient: true });
dashboard.getRange("K9:K11").conditionalFormats.add("dataBar", { color: gold, gradient: true });

dashboard.getRange("A21:L21").merge();
dashboard.getRange("A21").values = [["发布 Workshop 网页前的检查：①先处理 High 紧急项；②汇总前 5 个主题；③阅读课程代码与开放题；④只使用获得匿名引用同意的内容。"]];
dashboard.getRange("A21:L21").format = { fill: paleGold, font: { bold: true, color: ink }, wrapText: true, borders: { preset: "outside", style: "thin", color: gold } };
dashboard.getRange("A21:L21").format.rowHeightPx = 46;

for (const col of ["A", "D", "G", "J"]) dashboard.getRange(`${col}:${col}`).format.columnWidthPx = 220;
for (const col of ["B", "E", "H", "K"]) dashboard.getRange(`${col}:${col}`).format.columnWidthPx = 95;
for (const col of ["C", "F", "I", "L"]) dashboard.getRange(`${col}:${col}`).format.columnWidthPx = 35;
dashboard.getRange("A8:L21").format.wrapText = true;
dashboard.freezePanes.freezeRows(2);

// Compact QA inspection before export.
const dashboardCheck = await workbook.inspect({
  kind: "table",
  range: "Dashboard!A1:L21",
  include: "values,formulas",
  tableMaxRows: 24,
  tableMaxCols: 12,
  maxChars: 9000,
});
console.log("DASHBOARD_CHECK");
console.log(dashboardCheck.ndjson);

const errorCheck = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 100 },
  summary: "final formula error scan",
});
console.log("FORMULA_ERROR_SCAN");
console.log(errorCheck.ndjson);

const previews = [
  ["Survey Setup", "A1:D16", "01-survey-setup.png"],
  ["Form Blueprint", "A1:G20", "02-form-blueprint.png"],
  ["Responses", "A1:S14", "03-responses.png"],
  ["Dashboard", "A1:L21", "04-dashboard.png"],
  ["Options", "A1:K15", "05-options.png"],
];
for (const [sheetName, range, fileName] of previews) {
  const image = await workbook.render({ sheetName, range, scale: 1, format: "png" });
  await fs.writeFile(path.join(previewDir, fileName), new Uint8Array(await image.arrayBuffer()));
}

const output = await SpreadsheetFile.exportXlsx(workbook);
const outputPath = path.join(outputDir, "HKUST_Enrollment_Workshop_Survey_Design.xlsx");
await output.save(outputPath);
console.log(`OUTPUT=${outputPath}`);
