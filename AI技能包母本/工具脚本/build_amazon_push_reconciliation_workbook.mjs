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
const basename = `${periodLabel}亚马逊推送数据核对`;
const sourcePath = path.join(reportDir, `${basename}.source.json`);
try {
  await fs.access(sourcePath);
} catch {
  console.log(`[SKIP] ${sourcePath} not found; skip Amazon push reconciliation workbook`);
  process.exit(0);
}
const data = JSON.parse(await fs.readFile(sourcePath, "utf8"));

const workbook = Workbook.create();

function writeTable(sheet, rangeStart, headers, rows) {
  const matrix = [headers, ...rows];
  const range = sheet.getRangeByIndexes(rangeStart.row, rangeStart.col, matrix.length, headers.length);
  range.values = matrix;
  range.format = {
    font: { name: "Microsoft YaHei", size: 10 },
    borders: { preset: "all", style: "thin", color: "#D9E2EC" },
    verticalAlignment: "middle",
  };
  sheet.getRangeByIndexes(rangeStart.row, rangeStart.col, 1, headers.length).format = {
    fill: "#EEF2FF",
    font: { name: "Microsoft YaHei", size: 10, bold: true, color: "#312E81" },
    borders: { preset: "all", style: "thin", color: "#CBD5E1" },
  };
  return range;
}

function moneyFormat(range) {
  range.format.numberFormat = "#,##0.00;[Red]-#,##0.00;-";
}

function styleSheet(sheet) {
  sheet.showGridLines = false;
  const used = sheet.getUsedRange();
  if (used) {
    used.format.autofitColumns();
  }
  sheet.freezePanes.freezeRows(1);
}

const summary = workbook.worksheets.add("核对总览");
summary.showGridLines = false;
summary.getRange("A1:N1").merge();
summary.getRange("A1").values = [[`${data.period_label} 亚马逊推送数据核对`]];
summary.getRange("A1").format = { font: { name: "Microsoft YaHei", bold: true, size: 18, color: "#111827" } };
summary.getRange("A2:N2").merge();
summary.getRange("A2").values = [[`生成时间：${data.generated_at}；数据目录：${data.push_dir}`]];
summary.getRange("A2").format = { font: { name: "Microsoft YaHei", color: "#64748B" } };

writeTable(
  summary,
  { row: 3, col: 0 },
  ["Marketplace", "站点", "官方收入总额", "官方收入净额", "系统自算收入", "净额差异", "财务外包表收入", "总额差异", "官方佣金/服务费", "系统费用", "费用差异", "外包表广告+平台费", "费用差异", "状态", "说明"],
  data.comparisons.map((r) => [
    r.marketplace,
    r.site_name,
    r.official_total_revenue,
    r.official_net_income,
    r.self_income ?? "",
    r.diff_official_net_vs_self_income ?? "",
    r.accountant_income ?? "",
    r.diff_official_total_vs_accountant_income ?? "",
    r.official_platform_fees,
    r.self_fee_total ?? "",
    r.diff_official_fee_vs_self_fee ?? "",
    r.accountant_fee_total ?? "",
    r.diff_official_fee_vs_accountant_fee ?? "",
    r.status,
    r.notes,
  ]),
);
moneyFormat(summary.getRange(`C5:M${4 + Math.max(data.comparisons.length, 1)}`));
summary.getRange(`N5:N${4 + Math.max(data.comparisons.length, 1)}`).format = { font: { bold: true } };
styleSheet(summary);

const official = workbook.worksheets.add("官方总表");
writeTable(
  official,
  { row: 0, col: 0 },
  ["MCID", "Marketplace", "站点", "季度", "官方收入总额", "官方退款", "官方收入净额", "官方佣金/服务费", "订单数", "来源"],
  data.official_summary.map((r) => [
    r.mcid,
    r.marketplace,
    r.site_name,
    r.quarter,
    r.official_total_revenue,
    r.official_refund,
    r.official_net_income,
    r.official_platform_fees,
    r.official_orders,
    r.source_file,
  ]),
);
moneyFormat(official.getRange(`E2:H${1 + Math.max(data.official_summary.length, 1)}`));
styleSheet(official);

const checks = workbook.worksheets.add("官方明细复核");
writeTable(
  checks,
  { row: 0, col: 0 },
  ["Marketplace", "总表收入", "明细销售", "差异", "总表退款", "明细退货", "差异", "总表净额", "明细净额", "差异", "总表佣金服务费", "明细费用", "差异", "状态"],
  data.detail_checks.map((r) => [
    r.marketplace,
    r.official_total_revenue,
    r.detail_sales_cny,
    r.sales_diff,
    r.official_refund,
    r.detail_return_abs_cny,
    r.refund_diff,
    r.official_net_income,
    r.detail_net_cny,
    r.net_diff,
    r.official_platform_fees,
    r.detail_fee_total_cny,
    r.fee_diff,
    r.status,
  ]),
);
moneyFormat(checks.getRange(`B2:M${1 + Math.max(data.detail_checks.length, 1)}`));
styleSheet(checks);

const revenue = workbook.worksheets.add("收入明细汇总");
writeTable(
  revenue,
  { row: 0, col: 0 },
  ["Marketplace", "Activity", "原币金额", "人民币金额", "订单数", "行数", "来源"],
  data.revenue_breakdown.map((r) => [r.marketplace, r.activity, r.amount_original, r.amount_cny, r.order_count, r.row_count, r.source_file]),
);
moneyFormat(revenue.getRange(`C2:D${1 + Math.max(data.revenue_breakdown.length, 1)}`));
styleSheet(revenue);

const fees = workbook.worksheets.add("费用明细汇总");
writeTable(
  fees,
  { row: 0, col: 0 },
  ["Marketplace", "费用类型", "中文", "原币金额", "人民币金额", "行数", "来源"],
  data.fee_breakdown.map((r) => [r.marketplace, r.fee_description, r.fee_description_chinese, r.fee_total_original, r.fee_total_cny, r.row_count, r.source_file]),
);
moneyFormat(fees.getRange(`D2:E${1 + Math.max(data.fee_breakdown.length, 1)}`));
styleSheet(fees);

const tablePreview = await workbook.inspect({
  kind: "table",
  sheetId: "核对总览",
  range: "A1:O20",
  include: "values,formulas",
  tableMaxRows: 20,
  tableMaxCols: 15,
  maxChars: 12000,
});
console.log(tablePreview.ndjson);

const errors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 300 },
  summary: "formula error scan",
});
console.log(errors.ndjson);

const previewRanges = [
  { sheet: summary, range: "A1:O8", suffix: "summary" },
  { sheet: official, range: "A1:J8", suffix: "official" },
  { sheet: checks, range: "A1:N8", suffix: "detail-checks" },
  { sheet: revenue, range: "A1:G10", suffix: "revenue" },
  { sheet: fees, range: "A1:G10", suffix: "fees" },
];
for (const item of previewRanges) {
  const sheetPreview = await workbook.render({ sheetName: item.sheet.name, range: item.range, scale: 2, format: "png" });
  await fs.writeFile(path.join(reportDir, `${basename}.preview.${item.suffix}.png`), new Uint8Array(await sheetPreview.arrayBuffer()));
}

const preview = await workbook.render({ sheetName: "核对总览", range: "A1:O8", scale: 2, format: "png" });
await fs.writeFile(path.join(reportDir, `${basename}.preview.png`), new Uint8Array(await preview.arrayBuffer()));

const output = await SpreadsheetFile.exportXlsx(workbook);
await output.save(path.join(reportDir, data.outputs.xlsx));
console.log(`[DONE] ${path.join(reportDir, data.outputs.xlsx)}`);
