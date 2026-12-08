import { promises as fs } from "node:fs";
import path from "node:path";
import mammoth from "mammoth";
import { JSDOM } from "jsdom";
import type { ExtractResult, TableObj } from "./types.js";

/**
 * 解析單一 .docx 檔，回傳所有表格的結構化資料。
 * 演算法與原 HTML 版本一致：
 *   - 用 rowspan/colspan 展開 grid
 *   - headerRowCount = max(TH 計數, 結構偵測值)
 *     · TH 計數：連續開頭含 <th> 的列數
 *     · 結構偵測：從 row 0 起，cell 的 rowspan>1 或 colspan>1 暗示下一列仍是
 *       header（mammoth 不一定會把多列 header 全標成 <th>，所以需要這個輔助）
 *   - colCount 取所有列的最大寬度，鋸齒列補空字串
 */
function normalizeText(text: string): string {
  return text.replace(/[\r\n\t]+/g, " ").replace(/\s+/g, " ").trim();
}

/** 擷取儲存格文字，並排除內層巢狀 <table> 以免文字重疊 */
function extractCellText(cell: Element): string {
  if (!cell.querySelector("table")) {
    return normalizeText(cell.textContent || "");
  }
  const clone = cell.cloneNode(true) as Element;
  clone.querySelectorAll("table").forEach((nested) => nested.remove());
  return normalizeText(clone.textContent || "");
}

/** 往表格前方尋找最近的標題或短說明段落，作為表格識別名稱 */
function extractContextHeading(tableEl: Element): string | undefined {
  let prev = tableEl.previousElementSibling;
  let steps = 0;
  while (prev && steps < 3) {
    if (prev.tagName === "TABLE") break;
    const text = normalizeText(prev.textContent || "");
    if (text) {
      return text.length > 80 ? text.slice(0, 80) + "…" : text;
    }
    prev = prev.previousElementSibling;
    steps++;
  }
  return undefined;
}

export interface ExtractOptions {
  /** 若設定（≥0），只回傳 header + 前 previewRows 筆資料列以節省 token；rowCount 仍為真實總列數 */
  previewRows?: number;
}

export function extractTablesFromHtml(html: string, options: ExtractOptions = {}): TableObj[] {
  const dom = new JSDOM(html);
  try {
    const doc = dom.window.document;
    const htmlTables = doc.querySelectorAll("table");
    const tables: TableObj[] = [];

    htmlTables.forEach((tableEl) => {
      // 只取本層的列/格，巢狀表格另外當成一張表解析
      const rows = tableEl.querySelectorAll(
        ":scope > tr, :scope > thead > tr, :scope > tbody > tr, :scope > tfoot > tr"
      );
      const grid: string[][] = [];
      let autoHeaderRowCount = 0;
      let headerStreak = true;

      rows.forEach((row, rIdx) => {
        if (!grid[rIdx]) grid[rIdx] = [];
        const cells = row.querySelectorAll(":scope > th, :scope > td");
        let hasTh = false;
        let cIdx = 0;

        cells.forEach((cell) => {
          if (cell.tagName === "TH") hasTh = true;
          while (grid[rIdx][cIdx] !== undefined) cIdx++;
          const rowspan = Math.max(1, parseInt(cell.getAttribute("rowspan") || "1", 10) || 1);
          const colspan = Math.max(1, parseInt(cell.getAttribute("colspan") || "1", 10) || 1);
          const cleanText = extractCellText(cell);
          for (let r = 0; r < rowspan; r++) {
            for (let c = 0; c < colspan; c++) {
              if (!grid[rIdx + r]) grid[rIdx + r] = [];
              grid[rIdx + r][cIdx + c] = cleanText;
            }
          }
          cIdx += colspan;
        });

        if (headerStreak && hasTh) autoHeaderRowCount++;
        else headerStreak = false;
      });

      const rowsJson = grid.filter((r) => r && r.length > 0);
      if (rowsJson.length === 0) return;

      const colCount = rowsJson.reduce((max, r) => Math.max(max, r.length), 0);
      rowsJson.forEach((r) => {
        for (let i = 0; i < colCount; i++) if (r[i] === undefined) r[i] = "";
      });

      // 結構偵測：從 row 0 往下走，只要該列 cell 有 rowspan>1 或 colspan>1，
      // 就把 header 範圍延伸到下一列
      let structuralEnd = 0;
      for (let rIdx = 0; rIdx < rows.length; rIdx++) {
        if (rIdx > structuralEnd) break;
        const cells = rows[rIdx].querySelectorAll(":scope > th, :scope > td");
        let hasColspan = false;
        cells.forEach((cell) => {
          const rs = Math.max(1, parseInt(cell.getAttribute("rowspan") || "1", 10) || 1);
          const cs = Math.max(1, parseInt(cell.getAttribute("colspan") || "1", 10) || 1);
          if (cs > 1) hasColspan = true;
          const extent = rIdx + rs - 1;
          if (extent > structuralEnd) structuralEnd = extent;
        });
        if (hasColspan && rIdx + 1 > structuralEnd) structuralEnd = rIdx + 1;
      }
      const structuralCount = structuralEnd + 1;

      autoHeaderRowCount = Math.max(autoHeaderRowCount, structuralCount);
      if (autoHeaderRowCount === 0) autoHeaderRowCount = 1;
      if (autoHeaderRowCount >= rowsJson.length) autoHeaderRowCount = 1;

      const title = extractContextHeading(tableEl);
      const data =
        options.previewRows !== undefined && options.previewRows >= 0
          ? rowsJson.slice(0, autoHeaderRowCount + options.previewRows)
          : rowsJson;

      const tableObj: TableObj = {
        tableIndex: tables.length + 1,
        rowCount: rowsJson.length,
        colCount,
        data,
        headerRowCount: autoHeaderRowCount,
      };
      if (title) tableObj.title = title;
      tables.push(tableObj);
    });

    return tables;
  } finally {
    dom.window.close();
  }
}

export async function extractTablesFromDocx(
  docxPath: string,
  options: ExtractOptions = {}
): Promise<ExtractResult> {
  const abs = path.resolve(docxPath);
  const stat = await fs.stat(abs);
  if (!stat.isFile()) {
    throw new Error(`指定的路徑不是檔案：${abs}`);
  }
  if (path.extname(abs).toLowerCase() !== ".docx") {
    throw new Error(`僅支援 .docx 檔案，收到：${path.basename(abs)}`);
  }

  const buffer = await fs.readFile(abs);
  const result = await mammoth.convertToHtml({ buffer });
  const tables = extractTablesFromHtml(result.value, options);

  return {
    fileName: path.basename(abs, path.extname(abs)),
    filePath: abs,
    tableCount: tables.length,
    tables,
  };
}

export interface BatchExtractResult {
  files: ExtractResult[];
  errors: Array<{ path: string; error: string }>;
}

/**
 * 批次解析多個 .docx 檔或資料夾（自動掃描資料夾內非暫存的 .docx 檔）。
 */
export async function extractTablesBatch(
  paths: string[],
  options: ExtractOptions = {}
): Promise<BatchExtractResult> {
  const files: ExtractResult[] = [];
  const errors: Array<{ path: string; error: string }> = [];
  const resolvedDocxPaths: string[] = [];

  for (const inputPath of paths) {
    const abs = path.resolve(inputPath);
    try {
      const stat = await fs.stat(abs);
      if (stat.isDirectory()) {
        const entries = await fs.readdir(abs);
        entries
          .filter((name) => name.toLowerCase().endsWith(".docx") && !name.startsWith("~$"))
          .sort()
          .forEach((name) => resolvedDocxPaths.push(path.join(abs, name)));
      } else {
        resolvedDocxPaths.push(abs);
      }
    } catch (err) {
      errors.push({
        path: inputPath,
        error: err instanceof Error ? err.message : String(err),
      });
    }
  }

  for (const docxPath of resolvedDocxPaths) {
    try {
      files.push(await extractTablesFromDocx(docxPath, options));
    } catch (err) {
      errors.push({
        path: docxPath,
        error: err instanceof Error ? err.message : String(err),
      });
    }
  }

  return { files, errors };
}
