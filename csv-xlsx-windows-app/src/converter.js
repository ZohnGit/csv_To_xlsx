const fs = require("node:fs/promises");
const path = require("node:path");
const XLSX = require("xlsx");

const DELIMITER_CANDIDATES = [",", ";", "\t", "|"];

function countUtf16Nulls(buffer) {
  let oddNulls = 0;
  let evenNulls = 0;

  for (let i = 0; i < Math.min(buffer.length, 512); i += 1) {
    if (buffer[i] === 0) {
      if (i % 2 === 0) {
        evenNulls += 1;
      } else {
        oddNulls += 1;
      }
    }
  }

  return { oddNulls, evenNulls };
}

function decodeBuffer(buffer) {
  if (buffer.length >= 3 && buffer[0] === 0xef && buffer[1] === 0xbb && buffer[2] === 0xbf) {
    return { text: buffer.toString("utf8"), encoding: "utf-8-bom" };
  }

  const { oddNulls, evenNulls } = countUtf16Nulls(buffer);
  if (oddNulls > 8 || evenNulls > 8) {
    return { text: buffer.toString("utf16le"), encoding: "utf-16le" };
  }

  const utf8Text = buffer.toString("utf8");
  if (!utf8Text.includes("\uFFFD")) {
    return { text: utf8Text, encoding: "utf-8" };
  }

  return { text: buffer.toString("latin1"), encoding: "latin1" };
}

function splitPreviewLines(text) {
  return text
    .replace(/\r\n/g, "\n")
    .replace(/\r/g, "\n")
    .split("\n")
    .filter((line) => line.length > 0)
    .slice(0, 10);
}

function countDelimiterHits(line, delimiter) {
  let count = 0;
  let inQuotes = false;

  for (let i = 0; i < line.length; i += 1) {
    const char = line[i];
    const next = line[i + 1];

    if (char === '"') {
      if (inQuotes && next === '"') {
        i += 1;
      } else {
        inQuotes = !inQuotes;
      }
      continue;
    }

    if (!inQuotes && char === delimiter) {
      count += 1;
    }
  }

  return count;
}

function detectDelimiter(text) {
  const previewLines = splitPreviewLines(text);
  let bestDelimiter = ",";
  let bestScore = -1;

  for (const delimiter of DELIMITER_CANDIDATES) {
    const counts = previewLines.map((line) => countDelimiterHits(line, delimiter));
    const nonZeroCounts = counts.filter((value) => value > 0);

    if (nonZeroCounts.length === 0) {
      continue;
    }

    const average = nonZeroCounts.reduce((sum, value) => sum + value, 0) / nonZeroCounts.length;
    const consistencyPenalty = Math.max(...nonZeroCounts) - Math.min(...nonZeroCounts);
    const score = average * 10 - consistencyPenalty;

    if (score > bestScore) {
      bestScore = score;
      bestDelimiter = delimiter;
    }
  }

  return bestDelimiter;
}

function parseCsv(text, delimiter) {
  const rows = [];
  let row = [];
  let cell = "";
  let inQuotes = false;

  for (let i = 0; i < text.length; i += 1) {
    const char = text[i];
    const next = text[i + 1];

    if (char === '"') {
      if (inQuotes && next === '"') {
        cell += '"';
        i += 1;
      } else {
        inQuotes = !inQuotes;
      }
      continue;
    }

    if (!inQuotes && char === delimiter) {
      row.push(cell);
      cell = "";
      continue;
    }

    if (!inQuotes && (char === "\n" || char === "\r")) {
      row.push(cell);
      cell = "";
      rows.push(row);
      row = [];

      if (char === "\r" && next === "\n") {
        i += 1;
      }
      continue;
    }

    cell += char;
  }

  if (cell.length > 0 || row.length > 0) {
    row.push(cell);
    rows.push(row);
  }

  return rows.filter((currentRow, index, allRows) => {
    if (index !== allRows.length - 1) {
      return true;
    }
    return !(currentRow.length === 1 && currentRow[0] === "");
  });
}

function sanitizeSheetName(name) {
  const sanitized = name
    .replace(/[\\/*?:[\]]/g, "_")
    .replace(/\s+/g, " ")
    .trim();

  return (sanitized || "Sheet").slice(0, 31);
}

function makeUniqueSheetName(baseName, usedNames) {
  let candidate = sanitizeSheetName(baseName);
  let counter = 1;

  while (usedNames.has(candidate)) {
    const suffix = `_${counter}`;
    const truncated = candidate.slice(0, Math.max(1, 31 - suffix.length));
    candidate = `${truncated}${suffix}`;
    counter += 1;
  }

  usedNames.add(candidate);
  return candidate;
}

function estimateColumnWidth(rows, columnIndex) {
  let maxLength = 10;

  for (const row of rows) {
    const value = row[columnIndex] ?? "";
    const length = String(value).length;
    maxLength = Math.max(maxLength, Math.min(length + 2, 60));
  }

  return { wch: maxLength };
}

function normalizeRows(rows) {
  const maxCols = rows.reduce((max, row) => Math.max(max, row.length), 0);
  return rows.map((row) => {
    const next = [...row];
    while (next.length < maxCols) {
      next.push("");
    }
    return next;
  });
}

function buildWorksheet(rows) {
  const normalizedRows = normalizeRows(rows);
  const worksheet = XLSX.utils.aoa_to_sheet(normalizedRows, { cellDates: false });
  const colCount = normalizedRows.reduce((max, row) => Math.max(max, row.length), 0);

  worksheet["!cols"] = Array.from({ length: colCount }, (_, index) =>
    estimateColumnWidth(normalizedRows, index)
  );

  if (normalizedRows.length > 0 && colCount > 0) {
    worksheet["!autofilter"] = {
      ref: XLSX.utils.encode_range({
        s: { r: 0, c: 0 },
        e: { r: normalizedRows.length - 1, c: colCount - 1 }
      })
    };
  }

  return {
    worksheet,
    rowCount: normalizedRows.length,
    colCount
  };
}

async function readCsvFile(filePath) {
  const buffer = await fs.readFile(filePath);
  const { text, encoding } = decodeBuffer(buffer);
  const delimiter = detectDelimiter(text);
  const rows = parseCsv(text, delimiter);

  return {
    filePath,
    fileName: path.basename(filePath),
    encoding,
    delimiter,
    rows
  };
}

async function convertCsvFilesToXlsx({ inputPaths, outputPath }) {
  const workbook = XLSX.utils.book_new();
  const usedNames = new Set();
  const details = [];

  for (const inputPath of inputPaths) {
    const parsed = await readCsvFile(inputPath);
    const baseName = path.parse(parsed.fileName).name;
    const sheetName = makeUniqueSheetName(baseName, usedNames);
    const { worksheet, rowCount, colCount } = buildWorksheet(parsed.rows);

    XLSX.utils.book_append_sheet(workbook, worksheet, sheetName);

    details.push({
      fileName: parsed.fileName,
      sheetName,
      encoding: parsed.encoding,
      delimiter: parsed.delimiter === "\t" ? "\\t" : parsed.delimiter,
      rowCount,
      colCount
    });
  }

  await fs.mkdir(path.dirname(outputPath), { recursive: true });
  XLSX.writeFile(workbook, outputPath, { bookType: "xlsx" });

  return {
    outputPath,
    workbookSheetCount: details.length,
    mode: details.length > 1 ? "merge" : "single",
    details
  };
}

module.exports = {
  convertCsvFilesToXlsx
};
