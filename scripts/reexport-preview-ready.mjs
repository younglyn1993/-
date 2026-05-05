import fs from "node:fs/promises";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const inputPath = "D:/자동화/-/downloads/attendance_processed_with_f_risk.xlsx";
const outputDir = "D:/자동화/-/outputs";
const outputPath = `${outputDir}/attendance_processed_preview_ready.xlsx`;

await fs.mkdir(outputDir, { recursive: true });

const input = await FileBlob.load(inputPath);
const workbook = await SpreadsheetFile.importXlsx(input);
const exported = await SpreadsheetFile.exportXlsx(workbook);
await exported.save(outputPath);

const stat = await fs.stat(outputPath);
console.log(JSON.stringify({ outputPath, size: stat.size, modified: stat.mtime.toISOString() }, null, 2));
