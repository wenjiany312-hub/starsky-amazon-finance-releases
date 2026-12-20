import fs from "node:fs/promises";
import path from "node:path";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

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
const basename = `${periodLabel}网店收入数据_终版含VAT`;
const sourcePath = path.join(reportDir, `${basename}.source.json`);
const templatePath = path.join(root, "测试数据", "网店收入数据Q1_终版含VAT.xlsx");

const data = JSON.parse(await fs.readFile(sourcePath, "utf8"));
const input = await FileBlob.load(templatePath);
const workbook = await SpreadsheetFile.importXlsx(input);
const sheet = workbook.worksheets.getItem("数据");

function valueOrBlank(value) {
  return value === null || value === undefined ? "" : value;
}

const bodyRows = data.rows.map((row) => [
  row.seq,
  row.platform,
  row.store,
  row.company,
  row.jan,
  row.feb,
  row.mar,
  row.income,
  valueOrBlank(row.purchase_cost),
  row.ad_fee,
  row.platform_fee,
  valueOrBlank(row.labor),
  valueOrBlank(row.reimbursement_fee),
  valueOrBlank(row.amazon_support_fee),
  row.profit,
]);

const total = data.total;
bodyRows.push([
  "合计",
  "",
  "",
  "",
  "",
  "",
  "",
  "",
  total.purchase_cost,
  "",
  "",
  total.labor,
  total.reimbursement_fee,
  total.amazon_support_fee,
  "",
]);

// Preserve the VAT-final workbook's layout, merged cells, widths, fills, borders,
// and hidden workbook metadata. Only values/formulas inside the delivery table
// are replaced.
sheet.getRange("A1").values = [[data.notes.line1]];
sheet.getRange("A2").values = [[data.notes.line2]];
sheet.getRange("A3:O3").values = [data.headers];
sheet.getRange("A5:O8").values = bodyRows;
sheet.getRange("P3:Q8").clear({ applyTo: "contents" });
sheet.getRange("H7").formulas = [["=E7+F7+G7"]];
sheet.getRange("O7").formulas = [["=H7-I7-J7-K7-L7-M7-N7"]];
sheet.getRange("E8:H8").formulas = [["=SUM(E5:E7)", "=SUM(F5:F7)", "=SUM(G5:G7)", "=SUM(H5:H7)"]];
sheet.getRange("J8:K8").formulas = [["=SUM(J5:J7)", "=SUM(K5:K7)"]];
sheet.getRange("O8").formulas = [["=H8-I8-J8-K8-L8-M8-N8"]];

const noteRows = [
  ["成本确认口径说明"],
  ...data.source_notes.map((note) => [note]),
];
sheet.getRange(`A10:A${9 + noteRows.length}`).values = noteRows;

const tablePreview = await workbook.inspect({
  kind: "table",
  sheetId: "数据",
  range: "A1:O12",
  include: "values,formulas",
  tableMaxRows: 12,
  tableMaxCols: 15,
  maxChars: 12000,
});
console.log(tablePreview.ndjson);

const errors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 300 },
  summary: "final formula error scan",
});
console.log(errors.ndjson);

const preview = await workbook.render({ sheetName: "数据", range: "A1:O8", scale: 2, format: "png" });
await fs.writeFile(path.join(reportDir, `${basename}.preview.png`), new Uint8Array(await preview.arrayBuffer()));

const output = await SpreadsheetFile.exportXlsx(workbook);
const outputPath = path.join(reportDir, data.outputs.xlsx);
try {
  await output.save(outputPath);
  console.log(`[DONE] ${outputPath}`);
} catch (error) {
  if (error?.code !== "EBUSY") {
    throw error;
  }
  const fallbackPath = path.join(reportDir, `${basename}_含公司报销费用.xlsx`);
  await output.save(fallbackPath);
  console.log(`[WARN] 原工作簿被占用，已另存为 ${fallbackPath}`);
}
