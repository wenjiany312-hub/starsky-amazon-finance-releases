import fs from "node:fs/promises";
import path from "node:path";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const root = process.cwd();
const configText = await fs.readFile(path.join(root, "config.yaml"), "utf8").catch(() => "");
const periodKey = (configText.match(/^period:\s*(\d{4}Q[1-4])/m) || [])[1];
const configPeriodLabel = (configText.match(/^period_label:\s*(.+)$/m) || [])[1]?.trim().replace(/^['"]|['"]$/g, "");
const reportDir = path.join(root, "生成报表", periodKey || "");
const periodLabel = process.env.PERIOD_LABEL || configPeriodLabel || "2026年Q1";
const basename = `${periodLabel}财务外包数据汇总表`;
const input = await FileBlob.load(path.join(reportDir, `${basename}.xlsx`));
const workbook = await SpreadsheetFile.importXlsx(input);

const sheets = await workbook.inspect({
  kind: "sheet",
  include: "id,name",
  maxChars: 4000,
});
console.log(sheets.ndjson);

const errors = await workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 300 },
  summary: "formula error scan",
});
console.log(errors.ndjson);

const renderRanges = {
  "总览": undefined,
  "站点月度汇总": undefined,
  "亚马逊交易明细": "A1:K40",
  "国内流水明细": undefined,
  "信用卡扣款": undefined,
  "万里汇流水": "A1:J40",
  "未分类待确认": undefined,
  "来源与校验": undefined,
};

for (const [name, range] of Object.entries(renderRanges)) {
  const preview = await workbook.render({
    sheetName: name,
    ...(range ? { range } : { autoCrop: "all" }),
    scale: 0.5,
    format: "png",
  });
  await fs.writeFile(
    path.join(reportDir, `${basename}.${name}.preview.png`),
    new Uint8Array(await preview.arrayBuffer()),
  );
}

console.log("rendered=8");
