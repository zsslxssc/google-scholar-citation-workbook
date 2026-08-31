import fs from "node:fs/promises";
import path from "node:path";
import { createHash } from "node:crypto";
import { FileBlob, SpreadsheetFile, Workbook } from "@oai/artifact-tool";

const args = process.argv.slice(2);
const valueFor = (flag) => {
  const index = args.indexOf(flag);
  return index >= 0 ? args[index + 1] : undefined;
};
const inputArg = valueFor("--input");
const outputArg = valueFor("--output");
const outputStrippedArg = valueFor("--output-stripped");
const previewArg = valueFor("--preview-dir");
const shuffleSeedArg = valueFor("--shuffle-seed");
if (!inputArg || !outputArg) {
  throw new Error(
    "Usage: node build_workbook.mjs --input verified_results.json --output full.xlsx [--output-stripped updated.xlsx] [--shuffle-seed seed] [--preview-dir previews]",
  );
}

const inputPath = path.resolve(inputArg);
const outputPath = path.resolve(outputArg);
const outputStrippedPath = outputStrippedArg ? path.resolve(outputStrippedArg) : undefined;
const previewDir = path.resolve(previewArg ?? path.join(path.dirname(inputPath), "previews"));
const verified = JSON.parse(await fs.readFile(inputPath, "utf8"));
if (!Array.isArray(verified.sheets) || verified.sheets.length === 0) {
  throw new Error("verified_results.json has no sheets");
}
for (const result of verified.sheets) {
  if (!result.sheetName || !Array.isArray(result.retained)) {
    throw new Error("Each sheet needs sheetName and retained[]");
  }
}

const topHeaderFormat = {
  fill: "#245B88",
  font: { bold: true, color: "#FFFFFF", size: 11 },
  horizontalAlignment: "center",
  verticalAlignment: "center",
  wrapText: true,
  borders: { preset: "outside", style: "thin", color: "#D7E4F0" },
};
const sectionHeaderFormat = {
  fill: "#2F7DBB",
  font: { bold: true, color: "#FFFFFF", size: 11 },
  horizontalAlignment: "center",
  verticalAlignment: "center",
  wrapText: true,
  borders: { preset: "outside", style: "thin", color: "#D7E4F0" },
};

const normalizeTitle = (value) => String(value ?? "")
  .normalize("NFKC")
  .toLowerCase()
  .replace(/^\s*\[(?:pdf|html|citation)\]\s*/i, "")
  .replace(/[\u2010-\u2015\u2212]/g, "-")
  .replace(/[^\p{L}\p{N}]+/gu, " ")
  .replace(/\s+/g, " ")
  .trim();

const hashHex = (value) => createHash("sha256").update(value).digest("hex");

const globalSeedInput = verified.sheets.map((result) => [
  result.sheetName,
  result.customerTitle ?? "",
  ...result.retained.map((item) => normalizeTitle(item.title)).sort(),
].join("\u001f")).join("\u001e");
const contentSeed = hashHex(globalSeedInput);
const shuffleSeed = hashHex(`${shuffleSeedArg ?? "google-scholar-citation-workbook-v1"}|${contentSeed}`);

const randomFromSeed = (seed) => {
  let state = Number.parseInt(seed.slice(0, 8), 16) >>> 0;
  return () => {
    state = (state + 0x6D2B79F5) | 0;
    let t = Math.imul(state ^ (state >>> 15), 1 | state);
    t ^= t + Math.imul(t ^ (t >>> 7), 61 | t);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
};

const shuffledRetained = (result) => {
  const items = result.retained.map((item) => ({ ...item }));
  if (items.length < 2) return items;
  const keys = items.map((item) => normalizeTitle(item.title));
  const sheetSeed = hashHex([
    shuffleSeed,
    result.sheetName,
    result.customerTitle ?? "",
    ...[...keys].sort(),
  ].join("\u001f"));
  const random = randomFromSeed(sheetSeed);
  for (let index = items.length - 1; index > 0; index -= 1) {
    const swapIndex = Math.floor(random() * (index + 1));
    [items[index], items[swapIndex]] = [items[swapIndex], items[index]];
  }
  if (items.every((item, index) => normalizeTitle(item.title) === keys[index])) {
    [items[0], items[1]] = [items[1], items[0]];
  }
  return items;
};

const createWorkbook = (variant) => {
  const stripped = variant === "stripped";
  const lastColumn = stripped ? "B" : "D";
  const workbook = Workbook.create();
  for (const result of verified.sheets) {
    const sheet = workbook.worksheets.add(result.sheetName);
    const retained = stripped ? shuffledRetained(result) : result.retained;
    const dataLastRow = Math.max(5, 4 + retained.length);
    const visibleLastRow = Math.max(4, 4 + retained.length);
    sheet.showGridLines = false;
    sheet.freezePanes.freezeRows(4);
    sheet.getRange(`A1:${lastColumn}1`).values = [[
      "客户文章参考文献",
      "已生效数量",
      ...(stripped ? [] : ["客户文章标题", "客户文章被引用明细"]),
    ]];
    sheet.getRange(`A2:${lastColumn}2`).values = [[
      result.customerCitation ?? "",
      null,
      ...(stripped ? [] : [result.customerTitle ?? "", result.customerCitedByUrl ?? ""]),
    ]];
    sheet.getRange("B2").formulas = [[`=COUNTA(A5:A${dataLastRow})`]];
    sheet.getRange(`A4:${lastColumn}4`).values = [[
      "引用该客户文章的论文名称",
      "期刊名称",
      ...(stripped ? [] : ["期刊域名", "Google Scholar 核验链接"]),
    ]];
    if (retained.length > 0) {
      sheet.getRange(`A5:${lastColumn}${visibleLastRow}`).values = retained.map((item) => [
        item.title ?? "",
        item.journal ?? "",
        ...(stripped ? [] : [item.domain ?? "", item.verificationUrl ?? ""]),
      ]);
    }
    sheet.getRange(`A1:${lastColumn}1`).format = topHeaderFormat;
    sheet.getRange(`A4:${lastColumn}4`).format = sectionHeaderFormat;
    sheet.getRange(`A2:${lastColumn}2`).format = {
      font: { color: "#111827", size: 10 },
      verticalAlignment: "top",
      wrapText: true,
      borders: { bottom: { style: "thin", color: "#D7E4F0" } },
    };
    sheet.getRange("B2").format = {
      font: { bold: true, color: "#C00000", size: 16 },
      horizontalAlignment: "center",
      verticalAlignment: "center",
      numberFormat: "#,##0",
    };
    if (!stripped) sheet.getRange("D2").format.font = { color: "#2563EB", size: 9 };
    if (retained.length > 0) {
      sheet.getRange(`A5:${lastColumn}${visibleLastRow}`).format = {
        font: { color: "#111827", size: 10 },
        verticalAlignment: "top",
        wrapText: true,
        borders: {
          insideHorizontal: { style: "thin", color: "#D7E4F0" },
          bottom: { style: "thin", color: "#D7E4F0" },
        },
      };
      if (!stripped) sheet.getRange(`D5:D${visibleLastRow}`).format.font = { color: "#2563EB", size: 9 };
      for (let row = 5; row <= visibleLastRow; row += 1) {
        if (row % 2 === 1) sheet.getRange(`A${row}:${lastColumn}${row}`).format.fill = "#F2F7FB";
      }
    }
    sheet.getRange(`A1:A${visibleLastRow}`).format.columnWidthPx = 520;
    sheet.getRange(`B1:B${visibleLastRow}`).format.columnWidthPx = 350;
    if (!stripped) {
      sheet.getRange(`C1:C${visibleLastRow}`).format.columnWidthPx = 210;
      sheet.getRange(`D1:D${visibleLastRow}`).format.columnWidthPx = 540;
    }
    sheet.getRange(`A1:${lastColumn}1`).format.rowHeightPx = 34;
    sheet.getRange(`A2:${lastColumn}2`).format.rowHeightPx = 96;
    sheet.getRange(`A3:${lastColumn}3`).format.rowHeightPx = 16;
    sheet.getRange(`A4:${lastColumn}4`).format.rowHeightPx = 36;
    if (retained.length > 0) {
      sheet.getRange(`A5:${lastColumn}${visibleLastRow}`).format.rowHeightPx = 72;
    }
  }
  return workbook;
};

const formulaErrorScan = async (workbook) => workbook.inspect({
  kind: "match",
  searchTerm: "#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A",
  options: { useRegex: true, maxResults: 100 },
  summary: "formula error scan",
  maxChars: 5000,
});

const renderWorkbook = async (workbook, directory) => {
  await fs.mkdir(directory, { recursive: true });
  for (const result of verified.sheets) {
    const preview = await workbook.render({
      sheetName: result.sheetName,
      autoCrop: "all",
      scale: 1,
      format: "png",
    });
    await fs.writeFile(
      path.join(directory, `${result.sheetName}.png`),
      new Uint8Array(await preview.arrayBuffer()),
    );
  }
};

const exportAndVerify = async (workbook, destination, variant) => {
  await fs.mkdir(path.dirname(destination), { recursive: true });
  const output = await SpreadsheetFile.exportXlsx(workbook);
  await output.save(destination);
  const exported = await SpreadsheetFile.importXlsx(await FileBlob.load(destination));
  let totalRows = 0;
  const checks = [];
  const stripped = variant === "stripped";
  for (const expected of verified.sheets) {
    const sheet = exported.worksheets.getItem(expected.sheetName);
    const retained = stripped ? shuffledRetained(expected) : expected.retained;
    const visibleLastRow = Math.max(4, 4 + retained.length);
    const dataLastRow = Math.max(5, 4 + retained.length);
    const lastColumn = stripped ? "B" : "D";
    const values = sheet.getRange(`A1:${lastColumn}${visibleLastRow}`).values;
    const titles = values.slice(4).map((row) => row[0]).filter(Boolean);
    const links = stripped ? [] : values.slice(4).map((row) => row[3]).filter(Boolean);
    const formula = sheet.getRange("B2").formulas[0][0];
    if (values[1][1] !== retained.length) {
      throw new Error(`${expected.sheetName}: count mismatch (${variant})`);
    }
    if (formula !== `=COUNTA(A5:A${dataLastRow})`) {
      throw new Error(`${expected.sheetName}: formula mismatch (${variant})`);
    }
    if (titles.length !== new Set(titles.map(normalizeTitle)).size) {
      throw new Error(`${expected.sheetName}: duplicate title (${variant})`);
    }
    if (!stripped && (links.length !== titles.length || links.some((url) => !url.includes("cites=") || !url.includes("q=")))) {
      throw new Error(`${expected.sheetName}: invalid verification link`);
    }
    totalRows += titles.length;
    checks.push({ sheet: expected.sheetName, count: titles.length });
  }
  return { totalRows, checks };
};

const fullWorkbook = createWorkbook("full");
const fullFormulaErrors = await formulaErrorScan(fullWorkbook);
await renderWorkbook(fullWorkbook, path.join(previewDir, "full"));
const fullStats = await exportAndVerify(fullWorkbook, outputPath, "full");

let strippedStats;
let strippedFormulaErrors;
if (outputStrippedPath) {
  const strippedWorkbook = createWorkbook("stripped");
  strippedFormulaErrors = await formulaErrorScan(strippedWorkbook);
  await renderWorkbook(strippedWorkbook, path.join(previewDir, "stripped"));
  strippedStats = await exportAndVerify(strippedWorkbook, outputStrippedPath, "stripped");
  if (strippedStats.totalRows !== fullStats.totalRows) {
    throw new Error("stripped workbook total differs from full workbook");
  }
}

console.log(JSON.stringify({
  outputPath,
  outputStrippedPath,
  previewDir,
  shuffleSeed,
  full: fullStats,
  stripped: strippedStats ?? null,
  formulaErrors: {
    full: fullFormulaErrors.ndjson,
    stripped: strippedFormulaErrors?.ndjson ?? null,
  },
}, null, 2));
