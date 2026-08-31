import fs from "node:fs/promises";
import path from "node:path";
import { FileBlob, SpreadsheetFile } from "@oai/artifact-tool";

const usage = "Usage: node prepare_inputs.mjs --output merged_inputs.json [--merge-by sheet-name|customer-title] input1.xlsx [input2.xlsx ...]";
const args = process.argv.slice(2);
const outputFlag = args.indexOf("--output");
if (outputFlag < 0 || !args[outputFlag + 1]) throw new Error(usage);
const outputPath = path.resolve(args[outputFlag + 1]);
const mergeByFlag = args.indexOf("--merge-by");
const mergeBy = mergeByFlag >= 0 ? args[mergeByFlag + 1] : "sheet-name";
if (!["sheet-name", "customer-title"].includes(mergeBy)) throw new Error(usage);
const ignoredArgIndexes = new Set([outputFlag, outputFlag + 1]);
if (mergeByFlag >= 0) {
  ignoredArgIndexes.add(mergeByFlag);
  ignoredArgIndexes.add(mergeByFlag + 1);
}
const inputPaths = args
  .filter((_, index) => !ignoredArgIndexes.has(index))
  .map((value) => path.resolve(value));
if (inputPaths.length === 0) throw new Error(usage);

const normalize = (value) => String(value ?? "")
  .normalize("NFKC")
  .toLowerCase()
  .replace(/[\u2010-\u2015\u2212]/g, "-")
  .replace(/^\s*\[[^\]]+\]\s*/u, "")
  .replace(/[^\p{L}\p{N}]+/gu, " ")
  .trim()
  .replace(/\s+/g, " ");

const extractApaTitle = (citation) => {
  const text = String(citation ?? "").replace(/\s+/gu, " ").trim();
  const quotedTitle = text.match(/["“”]([^"“”]{4,300})["”]/u);
  if (quotedTitle?.[1]) return quotedTitle[1].trim().replace(/[.]+$/u, "");
  const yearMatch = text.match(/\((?:19|20)\d{2}[a-z]?(?:,\s*[^)]*)?\)\s*\.?\s*/iu)
    ?? text.match(/\b(?:19|20)\d{2}[a-z]?\.\s*/iu);
  if (yearMatch) {
    const tail = text.slice(yearMatch.index + yearMatch[0].length).trim();
    const preprintTitleMatch = tail.match(/^(.+?)\.\s*(?=(?:arXiv|bioRxiv)\s+preprint\b)/iu);
    if (preprintTitleMatch) return preprintTitleMatch[1].trim().replace(/[.]+$/u, "");
    const titleMatch = tail.match(
      /^(.+?)\.\s*(?=[A-Za-z][^.]{1,180},\s*(?:\d{4}(?:-\d{2})?|\d{1,4}(?:\s*\(\s*\d+\s*\))?))/u,
    );
    if (titleMatch?.[1]) return titleMatch[1].trim().replace(/[.]+$/u, "");
    const sentenceTitle = tail.match(/^(.+?)(?:\.\s+|$)/u);
    if (sentenceTitle?.[1] && sentenceTitle[1].length >= 4) {
      return sentenceTitle[1].trim().replace(/[.]+$/u, "");
    }
  }
  const venuePattern = "(?:ACM|IEEE|Journal|Proceedings|Conference|Transactions|Scientific Reports|Nature|Springer|Elsevier|Frontiers|Cell|Philosophical|arXiv|bioRxiv|Proj\\. Rep\\.|Available at)";
  const authorTail = text.match(new RegExp(`(?:&|and|et al\\.)\\s+[^.!?]{1,120}?\\.\\s+(.+?)(?=\\.\\s+${venuePattern}\\b|$)`, "iu"));
  if (authorTail?.[1] && authorTail[1].length >= 4) return authorTail[1].trim().replace(/[.]+$/u, "");
  const sentence = text.match(/^(.+?)(?:\.\s+|$)/u);
  if (sentence?.[1] && !/^[A-Z][a-z]+,\s+[A-Z]/u.test(sentence[1])) {
    return sentence[1].trim().replace(/[.]+$/u, "");
  }
  return text.replace(/\s+(?:19|20)\d{2}[a-z]?\.?$/iu, "").trim();
};

const parsedBooks = [];
for (let fileIndex = 0; fileIndex < inputPaths.length; fileIndex += 1) {
  const inputPath = inputPaths[fileIndex];
  const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(inputPath));
  const sheets = [];
  for (const worksheet of workbook.worksheets.items) {
    const values = worksheet.getUsedRange()?.values ?? [];
    if (values.length === 0) continue;
    let sectionRow = values.findIndex((row) => {
      const label = normalize(row?.[0]);
      return label.includes("引用") && label.includes("论文名称");
    });
    if (sectionRow < 0 && values.length >= 5) sectionRow = 3;
    if (sectionRow < 0) {
      throw new Error(`${path.basename(inputPath)} / ${worksheet.name}: citing-paper section header not found`);
    }
    const candidates = values.slice(sectionRow + 1)
      .filter((row) => row?.[0])
      .map((row) => ({
        key: normalize(row[0]),
        title: String(row[0]),
        journal: String(row[1] ?? ""),
        domain: String(row[2] ?? ""),
      }));
    const customerCitation = String(values[1]?.[0] ?? "");
    const explicitTitle = String(values[1]?.[2] ?? "").trim();
    const customerTitle = explicitTitle || extractApaTitle(customerCitation);
    sheets.push({
      sheetName: worksheet.name,
      customerCitation,
      customerTitle,
      candidates,
    });
  }
  parsedBooks.push({ inputPath, fileIndex, sheets });
}

const mergedBySheet = new Map();
const order = [];
const usedSheetNames = new Set();
for (const book of parsedBooks) {
  for (const sourceSheet of book.sheets) {
    const mergeKey = mergeBy === "customer-title"
      ? normalize(sourceSheet.customerTitle)
      : sourceSheet.sheetName;
    let merged = mergedBySheet.get(mergeKey);
    if (!merged) {
      let outputSheetName = sourceSheet.sheetName;
      let suffix = 2;
      while (usedSheetNames.has(outputSheetName)) {
        outputSheetName = `${sourceSheet.sheetName}_${suffix}`;
        suffix += 1;
      }
      usedSheetNames.add(outputSheetName);
      merged = {
        sheetName: outputSheetName,
        customerCitation: "",
        customerTitle: "",
        sourceFiles: [],
        sourceSheets: [],
        candidatesByKey: new Map(),
      };
      mergedBySheet.set(mergeKey, merged);
      order.push(mergeKey);
    }
    merged.sourceFiles.push(path.basename(book.inputPath));
    merged.sourceSheets.push(`${path.basename(book.inputPath)}:${sourceSheet.sheetName}`);
    if (sourceSheet.customerTitle) {
      if (merged.customerTitle && normalize(merged.customerTitle) !== normalize(sourceSheet.customerTitle)) {
        throw new Error(
          `${sourceSheet.sheetName}: conflicting customer titles: "${merged.customerTitle}" vs "${sourceSheet.customerTitle}"`,
        );
      }
      merged.customerTitle = sourceSheet.customerTitle;
    }
    if (sourceSheet.customerCitation) merged.customerCitation = sourceSheet.customerCitation;
    for (const candidate of sourceSheet.candidates) {
      const existing = merged.candidatesByKey.get(candidate.key);
      if (!existing) {
        merged.candidatesByKey.set(candidate.key, {
          ...candidate,
          sourceFiles: [path.basename(book.inputPath)],
        });
      } else {
        existing.title = candidate.title || existing.title;
        existing.journal = candidate.journal || existing.journal;
        existing.domain ||= candidate.domain;
        const sourceName = path.basename(book.inputPath);
        if (!existing.sourceFiles.includes(sourceName)) existing.sourceFiles.push(sourceName);
      }
    }
  }
}

const sheets = order.map((sheetName) => {
  const merged = mergedBySheet.get(sheetName);
  if (!merged.customerTitle) throw new Error(`${sheetName}: customer title is missing from all inputs`);
  return {
    sheetName: merged.sheetName,
    customerCitation: merged.customerCitation,
    customerTitle: merged.customerTitle,
    sourceFiles: merged.sourceFiles,
    sourceSheets: merged.sourceSheets,
    candidates: [...merged.candidatesByKey.values()],
  };
});

const result = {
  generatedAt: new Date().toISOString(),
  mergeBy,
  sourceFiles: inputPaths,
  sheets,
  totalRelationships: sheets.reduce((sum, sheet) => sum + sheet.candidates.length, 0),
  uniqueCandidateTitles: new Set(
    sheets.flatMap((sheet) => sheet.candidates.map((candidate) => candidate.key)),
  ).size,
};

await fs.mkdir(path.dirname(outputPath), { recursive: true });
await fs.writeFile(outputPath, JSON.stringify(result, null, 2));
console.log(JSON.stringify({
  outputPath,
  sheets: sheets.map((sheet) => ({ sheet: sheet.sheetName, candidates: sheet.candidates.length })),
  totalRelationships: result.totalRelationships,
  uniqueCandidateTitles: result.uniqueCandidateTitles,
}, null, 2));
