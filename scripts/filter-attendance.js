import fs from "node:fs/promises";
import path from "node:path";

const REMOTE_TYPES = new Set([
  "\uC6D0\uACA9\uC218\uC5C5",
  "\uD63C\uD569\uC218\uC5C5",
]);

const REMOVABLE_COLUMNS = new Set([
  "\uD558\uC704\uACC4\uC8151",
  "\uD558\uC704\uACC4\uC8152",
  "\uB144\uB3C4",
  "\uD559\uAE30",
  "\uACFC\uBAA9 \uCF54\uB4DC",
  "\uC139\uC158",
  "\uACFC\uBAA9 SIS ID",
  "Canvas \uACFC\uBAA9 ID",
  "\uC2DC\uC218",
  "\uAD50\uC218\uBA85",
  "\uAD50\uC218ID",
  "\uBE44\uACE0",
  "\uC18C\uC18D1",
  "\uC18C\uC18D2",
  "\uC18C\uC18D3",
]);

const TYPE_COLUMN = "\uD558\uC704\uACC4\uC8153";
const RENAMED_TYPE_COLUMN = "\uC218\uC5C5\uBC29\uC2DD";
const FILTER_SUFFIX = "\uC6D0\uACA9\uD63C\uD569\uD544\uD130";
const reportDateInput = process.env.REPORT_DATE || "";
const WEEK_CLOSE_DATES = [
  { week: 1, closeDate: "2026-03-23" },
  { week: 2, closeDate: "2026-03-23" },
  { week: 3, closeDate: "2026-03-30" },
  { week: 4, closeDate: "2026-04-06" },
  { week: 5, closeDate: "2026-04-13" },
  { week: 6, closeDate: "2026-04-20" },
  { week: 7, closeDate: "2026-04-27" },
  { week: 8, closeDate: "2026-05-04" },
  { week: 9, closeDate: "2026-05-11" },
  { week: 10, closeDate: "2026-05-18" },
  { week: 11, closeDate: "2026-05-25" },
  { week: 12, closeDate: "2026-06-01" },
  { week: 13, closeDate: "2026-06-08" },
  { week: 14, closeDate: "2026-06-15" },
  { week: 15, closeDate: "2026-06-22" },
];

function parseCsvLine(line) {
  const values = [];
  let current = "";
  let inQuotes = false;

  for (let i = 0; i < line.length; i += 1) {
    const char = line[i];

    if (char === '"') {
      if (inQuotes && line[i + 1] === '"') {
        current += '"';
        i += 1;
      } else {
        inQuotes = !inQuotes;
      }
      continue;
    }

    if (char === "," && !inQuotes) {
      values.push(current);
      current = "";
      continue;
    }

    current += char;
  }

  values.push(current);
  return values;
}

function serializeCsvValue(value) {
  const text = String(value ?? "");
  if (/[",\r\n]/.test(text)) {
    return `"${text.replace(/"/g, '""')}"`;
  }
  return text;
}

function serializeCsvRow(values) {
  return values.map(serializeCsvValue).join(",");
}

function isAttendanceColumn(header) {
  return /^\d+\uC8FC\uCC28\d+\uCC28\uC2DC$/.test(header);
}

function getWeekNumber(header) {
  const match = header.match(/^(\d+)\uC8FC\uCC28\d+\uCC28\uC2DC$/);
  return match ? Number(match[1]) : null;
}

function transformAttendanceValue(value) {
  const trimmed = String(value ?? "").trim();
  if (trimmed === "2") {
    return "\u25CB";
  }
  if (trimmed === "1") {
    return "\u25B3";
  }
  if (trimmed === "0") {
    return "\uACB0\uC11D";
  }
  if (trimmed === "-") {
    return "\uBBF8\uACB0";
  }
  return value ?? "";
}

function resolveReportDate() {
  if (reportDateInput) {
    return reportDateInput;
  }

  const now = new Date();
  const year = now.getFullYear();
  const month = String(now.getMonth() + 1).padStart(2, "0");
  const day = String(now.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

function resolveClosedWeek(reportDate) {
  let closedWeek = 0;

  for (const item of WEEK_CLOSE_DATES) {
    if (reportDate > item.closeDate) {
      closedWeek = item.week;
    }
  }

  return closedWeek;
}

async function resolveInputFile() {
  const cliPath = process.argv[2];
  if (cliPath) {
    return path.resolve(cliPath);
  }

  const downloadDir = path.resolve("downloads");
  const entries = await fs.readdir(downloadDir, { withFileTypes: true });
  const csvFiles = await Promise.all(
    entries
      .filter((entry) => entry.isFile() && entry.name.toLowerCase().endsWith(".csv"))
      .map(async (entry) => {
        const fullPath = path.join(downloadDir, entry.name);
        const stat = await fs.stat(fullPath);
        return { fullPath, mtimeMs: stat.mtimeMs };
      }),
  );

  csvFiles.sort((a, b) => b.mtimeMs - a.mtimeMs);
  if (!csvFiles.length) {
    throw new Error("No CSV files found in the downloads directory.");
  }

  return csvFiles[0].fullPath;
}

const inputFile = await resolveInputFile();
const raw = await fs.readFile(inputFile, "utf8");
const lines = raw.replace(/^\uFEFF/, "").split(/\r?\n/).filter((line) => line.length > 0);
const reportDate = resolveReportDate();
const closedWeek = resolveClosedWeek(reportDate);

if (!lines.length) {
  throw new Error("The CSV file is empty.");
}

const headers = parseCsvLine(lines[0]);
const typeIndex = headers.indexOf(TYPE_COLUMN);
if (typeIndex === -1) {
  throw new Error(`Could not find the "${TYPE_COLUMN}" column.`);
}

const keepColumns = headers
  .map((header, index) => ({ header, index }))
  .filter(({ header }) => {
    if (!isAttendanceColumn(header)) {
      return true;
    }

    const weekNumber = getWeekNumber(header);
    return weekNumber !== null && weekNumber <= closedWeek;
  })
  .filter(({ header }) => !REMOVABLE_COLUMNS.has(header))
  .map(({ header, index }) => ({
    header: header === TYPE_COLUMN ? RENAMED_TYPE_COLUMN : header,
    index,
    isAttendance: isAttendanceColumn(header),
  }));

const filteredRows = [];
for (const line of lines.slice(1)) {
  const values = parseCsvLine(line);
  const classType = (values[typeIndex] || "").trim();
  if (!REMOTE_TYPES.has(classType)) {
    continue;
  }

  const row = keepColumns.map(({ index, isAttendance }) => {
    const value = values[index] ?? "";
    return isAttendance ? transformAttendanceValue(value) : value;
  });
  filteredRows.push(row);
}

const outputHeaders = keepColumns.map(({ header }) => header);
const outputLines = [
  serializeCsvRow(outputHeaders),
  ...filteredRows.map((row) => serializeCsvRow(row)),
];

const parsedInput = path.parse(inputFile);
const outputFile = path.join(parsedInput.dir, `${parsedInput.name}_${FILTER_SUFFIX}.csv`);
await fs.writeFile(outputFile, `\uFEFF${outputLines.join("\r\n")}\r\n`, "utf8");

console.log(
  JSON.stringify(
    {
      inputFile,
      outputFile,
      totalRows: Math.max(lines.length - 1, 0),
      filteredRows: filteredRows.length,
      keptColumns: outputHeaders.length,
      reportDate,
      closedWeek,
    },
    null,
    2,
  ),
);
