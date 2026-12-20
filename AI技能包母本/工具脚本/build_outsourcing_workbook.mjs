import fs from "node:fs/promises";
import path from "node:path";
import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const root = process.cwd();
const configText = await fs.readFile(path.join(root, "config.yaml"), "utf8").catch(() => "");
const periodKey = (configText.match(/^period:\s*(\d{4}Q[1-4])/m) || [])[1];
const readYamlScalar = (key) => {
  const raw = (configText.match(new RegExp(`^${key}:\\s*(.+)$`, "m")) || [])[1];
  return raw?.replace(/\s+#.*$/, "").trim().replace(/^['"]|['"]$/g, "");
};
const configPeriodLabel = readYamlScalar("period_label");
const reportDir = path.join(root, "生成报表", periodKey || "");
const periodLabel = process.env.PERIOD_LABEL || configPeriodLabel || "2026年Q1";
const basename = `${periodLabel}财务外包数据汇总表`;
const jsonPath = path.join(reportDir, `${basename}.source.json`);
const data = JSON.parse(await fs.readFile(jsonPath, "utf8"));

const workbook = Workbook.create();

function colName(n) {
  let s = "";
  while (n > 0) {
    const m = (n - 1) % 26;
    s = String.fromCharCode(65 + m) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function a1(row, col, rows, cols) {
  const start = `${colName(col + 1)}${row + 1}`;
  const end = `${colName(col + cols)}${row + rows}`;
  return `${start}:${end}`;
}

function writeTable(sheet, startRow, startCol, headers, rows, tableName) {
  const matrix = [headers, ...rows];
  const range = sheet.getRangeByIndexes(startRow, startCol, matrix.length, headers.length);
  range.values = matrix;
  const headerRange = sheet.getRangeByIndexes(startRow, startCol, 1, headers.length);
  headerRange.format = {
    fill: "#EEF2FF",
    font: { bold: true, color: "#312E81" },
    borders: { preset: "all", style: "thin", color: "#CBD5E1" },
  };
  const bodyRange = sheet.getRangeByIndexes(startRow + 1, startCol, Math.max(rows.length, 1), headers.length);
  bodyRange.format = {
    borders: { preset: "insideHorizontal", style: "thin", color: "#E5E7EB" },
  };
  if (rows.length > 0) {
    const ref = a1(startRow, startCol, matrix.length, headers.length);
    const table = sheet.tables.add(ref, true, tableName);
    table.style = "TableStyleMedium2";
    table.showFilterButton = true;
  }
  range.format.autofitColumns();
  return range;
}

function moneyFormat(range) {
  range.format.numberFormat = "¥#,##0.00;[Red](¥#,##0.00);-";
}

function numFormat(range) {
  range.format.numberFormat = "#,##0.00;[Red](#,##0.00);-";
}

const summary = workbook.worksheets.add("总览");
summary.showGridLines = false;
summary.getRange("A1:H1").merge();
summary.getRange("A1").values = [[`${data.period_label} 财务外包数据汇总表`]];
summary.getRange("A1").format = { font: { bold: true, size: 18, color: "#111827" } };
summary.getRange("A2:H2").merge();
summary.getRange("A2").values = [[`生成时间：${data.generated_at}；金额单位：人民币元；原币数据详见各明细页。`]];
summary.getRange("A2").format = { font: { color: "#64748B" } };

summary.getRange("A4").values = [["一、站点经营汇总"]];
summary.getRange("A4").format = { font: { bold: true, color: "#4F46E5", size: 13 } };
const siteRows = data.site_totals.map((r) => [
  r.site,
  r.currency,
  r.income_rmb,
  r.ad_rmb,
  r.platform_fee_rmb,
  r.profit_rmb,
  r.transfers_rmb,
]);
writeTable(
  summary,
  4,
  0,
  ["站点", "币种", "销售收入RMB", "广告费RMB", "平台费RMB", "净利润RMB", "万里汇转款RMB"],
  siteRows,
  "SummarySiteTable",
);
moneyFormat(summary.getRange("C6:G8"));

summary.getRange("A11").values = [["二、国内资金与附加费用"]];
summary.getRange("A11").format = { font: { bold: true, color: "#4F46E5", size: 13 } };
const domesticRows = [
  ["国内对公流水总流出", data.bank_rows.reduce((sum, r) => sum + Number(r.amount_rmb || 0), 0)],
  ["信用卡 Amazon 扣款", data.credit_card_total],
  ["万里汇服务费", data.worldfirst_fee_rmb],
  ["银行未分类支出", data.unclassified_bank_rows.reduce((sum, r) => sum + Number(r.amount_rmb || 0), 0)],
];
writeTable(summary, 11, 0, ["项目", "金额RMB"], domesticRows, "SummaryDomesticTable");
moneyFormat(summary.getRange("B13:B16"));

summary.getRange("D11").values = [["三、财务待确认"]];
summary.getRange("D11").format = { font: { bold: true, color: "#B45309", size: 13 } };
const reviewRows = data.unclassified_bank_rows.map((r) => [r.date, r.payee, r.amount_rmb, r.description]);
writeTable(summary, 11, 3, ["日期", "收款方", "金额RMB", "摘要"], reviewRows, "SummaryReviewTable");
moneyFormat(summary.getRange(`F13:F${12 + Math.max(reviewRows.length, 1)}`));
summary.freezePanes.freezeRows(4);

const siteSheet = workbook.worksheets.add("站点月度汇总");
const siteMonthlyRows = data.site_monthly.map((r) => [
  r.site,
  r.month,
  r.currency,
  r.rate,
  r.income_original,
  r.expenses_original,
  r.ad_original,
  r.platform_fee_original,
  r.profit_original,
  r.transfers_original,
  r.income_rmb,
  r.ad_rmb,
  r.platform_fee_rmb,
  r.profit_rmb,
  r.transfers_rmb,
]);
writeTable(siteSheet, 0, 0, [
  "站点", "月份", "币种", "汇率", "收入原币", "总支出原币", "广告费原币", "平台费原币", "利润原币", "转款原币",
  "收入RMB", "广告费RMB", "平台费RMB", "利润RMB", "转款RMB",
], siteMonthlyRows, "SiteMonthlyTable");
numFormat(siteSheet.getRange("D2:J10"));
moneyFormat(siteSheet.getRange("K2:O10"));
siteSheet.freezePanes.freezeRows(1);

const amazonSheet = workbook.worksheets.add("亚马逊交易明细");
const amazonRows = data.amazon_transactions.map((r) => [
  r.site,
  r.month,
  r.date,
  r.type,
  r.description,
  r.total_original,
  r.income_component,
  r.expense_component,
  r.transfer_component,
  r.ad_component,
  r.source_file,
]);
writeTable(amazonSheet, 0, 0, ["站点", "月份", "日期", "类型", "描述", "总额原币", "收入项", "费用项", "转款项", "广告项", "来源文件"], amazonRows, "AmazonTxTable");
numFormat(amazonSheet.getRange(`F2:J${amazonRows.length + 1}`));
amazonSheet.getRange("E:E").format.wrapText = true;
amazonSheet.freezePanes.freezeRows(1);

const bankSheet = workbook.worksheets.add("国内流水明细");
const bankRows = data.bank_rows.map((r) => [r.date, r.payee, r.category, r.description, r.amount_rmb, r.source_file]);
writeTable(bankSheet, 0, 0, ["日期", "收款方", "分类", "摘要", "金额RMB", "来源文件"], bankRows, "BankRowsTable");
moneyFormat(bankSheet.getRange(`E2:E${bankRows.length + 1}`));
bankSheet.freezePanes.freezeRows(1);

const ccSheet = workbook.worksheets.add("信用卡扣款");
const ccRows = data.credit_card_rows.map((r) => [
  r.bill_month,
  r.transaction_date,
  r.posting_date,
  r.description,
  r.foreign_amount,
  r.currency,
  r.rate,
  r.amount_rmb,
  r.card_tail,
  r.raw_line,
]);
writeTable(ccSheet, 0, 0, ["账单月", "交易日", "记账日", "商户摘要", "外币金额", "币种", "汇率", "金额RMB", "卡尾号", "原流水"], ccRows, "CreditCardTable");
numFormat(ccSheet.getRange(`E2:G${ccRows.length + 1}`));
moneyFormat(ccSheet.getRange(`H2:H${ccRows.length + 1}`));
ccSheet.freezePanes.freezeRows(1);

const wfSheet = workbook.worksheets.add("万里汇流水");
const wfRows = data.worldfirst_rows.map((r) => [
  r.date,
  r.type,
  r.description,
  r.currency,
  r.debit,
  r.credit,
  r.rate,
  r.amount_rmb,
  r.payee,
  r.source_file,
]);
writeTable(wfSheet, 0, 0, ["日期", "类型", "描述", "币种", "借记", "贷记", "汇率", "转入RMB", "收款人", "来源文件"], wfRows, "WorldFirstTable");
numFormat(wfSheet.getRange(`E2:H${wfRows.length + 1}`));
wfSheet.getRange("C:C").format.wrapText = true;
wfSheet.freezePanes.freezeRows(1);

const reviewSheet = workbook.worksheets.add("未分类待确认");
writeTable(reviewSheet, 0, 0, ["日期", "收款方", "当前分类", "摘要", "金额RMB", "建议动作"], data.unclassified_bank_rows.map((r) => [
  r.date,
  r.payee,
  r.category,
  r.description,
  r.amount_rmb,
  "请确认归属并写回 config.yaml/domestic_rules",
]), "UnclassifiedTable");
if (data.unclassified_bank_rows.length > 0) {
  moneyFormat(reviewSheet.getRange(`E2:E${data.unclassified_bank_rows.length + 1}`));
}
reviewSheet.freezePanes.freezeRows(1);

const sourceSheet = workbook.worksheets.add("来源与校验");
writeTable(sourceSheet, 0, 0, ["区域", "项目", "文件数/行数", "路径"], data.source_files.map((r) => [r.area, r.item, r.files, r.path]), "SourcesTable");
writeTable(sourceSheet, data.source_files.length + 4, 0, ["检查项", "状态", "说明"], data.checks.map((r) => [r.check, r.status, r.detail]), "ChecksTable");
sourceSheet.getRange(`B${data.source_files.length + 6}:B${data.source_files.length + 5 + data.checks.length}`).format = {
  font: { bold: true },
};
sourceSheet.freezePanes.freezeRows(1);

for (const sheet of workbook.worksheets.items) {
  const used = sheet.getUsedRange();
  if (used) {
    used.format.font = { name: "Microsoft YaHei", size: 10 };
    used.format.autofitColumns();
  }
}

const preview = await workbook.render({ sheetName: "总览", autoCrop: "all", scale: 1, format: "png" });
await fs.writeFile(path.join(reportDir, `${basename}.preview.png`), new Uint8Array(await preview.arrayBuffer()));

const errors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 300 },
  summary: "final formula error scan",
});
console.log(errors.ndjson);

const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(path.join(reportDir, data.xlsx_name));
console.log(`[DONE] ${path.join(reportDir, data.xlsx_name)}`);
