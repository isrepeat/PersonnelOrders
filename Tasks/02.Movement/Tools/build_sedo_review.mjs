import fs from "node:fs/promises";
import { execFileSync } from "node:child_process";
import { dirname } from "node:path";
import { fileURLToPath } from "node:url";

import { SpreadsheetFile, Workbook } from "@oai/artifact-tool";

import { addSupplementary, prepareSupplementary } from "./review_supplementary.mjs";

const [inputPath, outputPath, previewPath, pythonPath] = process.argv.slice(2);
if (!inputPath || !outputPath || !previewPath || !pythonPath) {
  throw new Error("Укажите входной JSON, новую книгу XLSX, превью PNG и путь к Python.");
}
const payload = JSON.parse(await fs.readFile(inputPath, "utf8"));
const { orderNumber, orderDate, problems, coverage, version = "v1" } = payload;
const sourceCount = Math.max(1, ...problems.map(row => row.sources?.length ?? 0));
const sourceHeaders = Array.from({ length: sourceCount }, (_, index) => `PDF ${index + 1}`);
const versionedProblems = problems.map(row => ({
  "Додано у версії": version,
  ...row,
  ...Object.fromEntries(sourceHeaders.map((header, index) => [
    header, row.sources?.[index]?.label ?? (index === 0 && !row.sources?.length ? "PDF не знайдено" : ""),
  ])),
}));
const groups = prepareSupplementary({ problems: versionedProblems }, [], orderNumber, orderDate);
const workbook = Workbook.create();
addSupplementary(workbook, groups, version, ["Проблеми"], sourceHeaders);
const sheet = workbook.worksheets.getItem("Проблеми");
const firstSourceColumn = 7;
const coverageRange = sheet.getRangeByIndexes(1, 0, 1, firstSourceColumn + sourceCount);
sheet.getRange("A1").values = [[`СЕДО · Проблеми звірки наказу №${orderNumber} від ${orderDate}`]];
coverageRange.merge();
sheet.getRange("A2").values = [[coverage]];
coverageRange.format.wrapText = true;
coverageRange.format.rowHeight = 32;
problems.forEach((row, rowIndex) => row.sources?.forEach((_, sourceIndex) => {
  sheet.getRangeByIndexes(rowIndex + 4, firstSourceColumn + sourceIndex, 1, 1).format.font = {
    name: "Arial", size: 11, color: "#F0B56A", underline: "single",
  };
}));
await fs.mkdir(dirname(previewPath), { recursive: true });
const lastColumn = String.fromCharCode(64 + firstSourceColumn + sourceCount);
const preview = await workbook.render({ sheetName: "Проблеми", range: `A1:${lastColumn}${Math.max(5, problems.length + 4)}`, scale: 0.8, format: "png" });
await fs.writeFile(previewPath, new Uint8Array(await preview.arrayBuffer()));
const result = await SpreadsheetFile.exportXlsx(workbook);
await fs.mkdir(dirname(outputPath), { recursive: true });
const reserved = await fs.open(outputPath, "wx");
await reserved.close();
try {
  await result.save(outputPath);
  execFileSync(pythonPath, [fileURLToPath(new URL("set_workbook_zoom.py", import.meta.url)), outputPath]);
  execFileSync(pythonPath, [fileURLToPath(new URL("link_sedo_sources.py", import.meta.url)), inputPath, outputPath]);
} catch (error) {
  await fs.rm(outputPath);
  throw error;
}