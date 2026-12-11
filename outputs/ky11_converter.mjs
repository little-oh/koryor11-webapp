import fs from "node:fs/promises";
import path from "node:path";
import ExcelJS from "exceljs";

import shared from "./ky11_core.cjs";

const { convertWorkbook, buildOutputFileName, parseCsvLine, collectNamesFromRows,
  excelColumnName, findBestNameColumn } = shared;

function resolveOutputPath(outputPath, records) {
  const dir = path.dirname(outputPath);
  const base = path.basename(outputPath);
  if (/demo-customer/i.test(base)) return path.join(dir, buildOutputFileName(records));
  return outputPath;
}

async function loadCustomerNamesFromCsv(customerPath) {
  const bytes = await fs.readFile(customerPath);
  const text = new TextDecoder("utf-8").decode(bytes).replace(/^\uFEFF/, "");
  const rows = text
    .split(/\r?\n/)
    .map(parseCsvLine)
    .filter((row) => row.some(Boolean));
  const bestColumn = findBestNameColumn(rows, 0, Math.min(10, Math.max(1, rows[0]?.length || 1)));
  return {
    names: collectNamesFromRows(rows, bestColumn.columnIndex),
    stats: {
      sheetName: "CSV",
      columnLabel: excelColumnName(bestColumn.columnIndex + 1),
      usableCount: bestColumn.usableCount,
      uniqueCount: bestColumn.uniqueCount,
      sampleNames: bestColumn.sampleNames,
    },
  };
}

async function loadCustomerNames(customerPath) {
  const result = await loadCustomerNamesDetailed(customerPath);
  return result.names;
}

async function loadCustomerNamesDetailed(customerPath) {
  if (!customerPath) {
    return {
      names: [],
      stats: { sheetName: "", columnLabel: "A", usableCount: 0, uniqueCount: 0, sampleNames: [] },
    };
  }
  if (customerPath.toLowerCase().endsWith(".csv")) return loadCustomerNamesFromCsv(customerPath);

  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.readFile(customerPath);
  const worksheet = workbook.worksheets[0];
  if (!worksheet) {
    return {
      names: [],
      stats: { sheetName: "", columnLabel: "A", usableCount: 0, uniqueCount: 0, sampleNames: [] },
    };
  }

  const rows = [];
  for (let r = 1; r <= worksheet.rowCount; r += 1) {
    const row = worksheet.getRow(r);
    const values = [];
    for (let c = 1; c <= Math.min(10, Math.max(1, row.cellCount)); c += 1) {
      values[c] = row.getCell(c).value;
    }
    rows.push(values);
  }

  const bestColumn = findBestNameColumn(rows, 1, 10);
  return {
    names: collectNamesFromRows(rows, bestColumn.columnIndex),
    stats: {
      sheetName: worksheet.name,
      columnLabel: excelColumnName(bestColumn.columnIndex),
      usableCount: bestColumn.usableCount,
      uniqueCount: bestColumn.uniqueCount,
      sampleNames: bestColumn.sampleNames,
    },
  };
}

async function convert(inputPath, outputPath, config = {}) {
  const sourceWorkbook = new ExcelJS.Workbook();
  await sourceWorkbook.xlsx.readFile(inputPath);
  const { workbook, records, recordIssues } = convertWorkbook(sourceWorkbook, ExcelJS, config);
  const resolvedOutputPath = resolveOutputPath(outputPath, records);
  await fs.mkdir(path.dirname(resolvedOutputPath), { recursive: true });
  await workbook.xlsx.writeFile(resolvedOutputPath);
  return { records, recordIssues, outputPath: resolvedOutputPath };
}

export { convert, loadCustomerNames, loadCustomerNamesDetailed };
