import { promises as fs } from "node:fs";
import path from "node:path";
import type { TableObj } from "./types.js";

// ===== CSV =====

function csvEscape(value: unknown): string {
  const s = String(value ?? "");
  if (/[",\r\n]/.test(s)) {
    return '"' + s.replace(/"/g, '""') + '"';
  }
  return s;
}

export interface CsvOptions {
  /** 是否加上 UTF-8 BOM（\uFEFF），讓 Excel 開啟中文不亂碼 */
  includeBom?: boolean;
}

/**
 * 把表格資料轉成 CSV 文字。
 *   - 用 CRLF 行尾（Excel 友善）
 *   - 含逗號 / 雙引號 / 換行的欄位以雙引號包覆並 escape
 *   - 預設不含 BOM；可設 includeBom: true 加上 \uFEFF
 */
export function tableToCsv(table: TableObj, options: CsvOptions = {}): string {
  if (!table || !table.data) return "";
  const body = table.data.map((row) => row.map(csvEscape).join(",")).join("\r\n");
  return options.includeBom ? "\uFEFF" + body : body;
}

// ===== Markdown =====

function mdEscape(value: unknown): string {
  return String(value ?? "").replace(/\|/g, "\\|").replace(/\r?\n/g, "<br>");
}

/**
 * 把表格資料轉成 GFM Markdown 表格。
 * 多列 header（headerRowCount > 1）會合併成單列：同欄裡因 rowspan 展開造成
 * 的重複文字會 dedup 後用 <br> 串接。
 */
export function tableToMarkdown(table: TableObj): string {
  if (!table || !table.data || table.data.length === 0) return "";
  const { data } = table;
  const cols = data[0].length;
  const hrc = Math.max(1, Math.min(table.headerRowCount || 1, data.length));

  let headerCells: string[];
  if (hrc > 1) {
    headerCells = Array.from({ length: cols }, (_, c) => {
      const parts: string[] = [];
      for (let r = 0; r < hrc; r++) {
        const cell = data[r]?.[c] ?? "";
        if (cell && !parts.includes(String(cell))) parts.push(String(cell));
      }
      return parts.join("<br>");
    });
  } else {
    headerCells = (data[0] || []).map((c) => String(c ?? ""));
  }

  const lines: string[] = [];
  lines.push("| " + headerCells.map(mdEscape).join(" | ") + " |");
  lines.push("|" + headerCells.map(() => " --- ").join("|") + "|");
  for (let r = hrc; r < data.length; r++) {
    const row = Array.from({ length: cols }, (_, c) => data[r]?.[c] ?? "");
    lines.push("| " + row.map(mdEscape).join(" | ") + " |");
  }
  return lines.join("\n") + "\n";
}

// ===== File Export =====

export type ExportFormat = "csv" | "markdown" | "json";

export interface ExportFileOptions {
  format?: ExportFormat;
  /** CSV 是否加上 UTF-8 BOM（寫檔預設 true，方便 Excel 直接開啟） */
  includeBom?: boolean;
}

export async function exportTableToFile(
  table: TableObj,
  outputPath: string,
  options: ExportFileOptions = {}
): Promise<{ outputPath: string; format: ExportFormat; bytes: number }> {
  const abs = path.resolve(outputPath);
  const ext = path.extname(abs).toLowerCase();
  const format: ExportFormat =
    options.format ??
    (ext === ".csv" ? "csv" : ext === ".md" || ext === ".markdown" ? "markdown" : "json");

  let content: string;
  if (format === "csv") {
    content = tableToCsv(table, { includeBom: options.includeBom ?? true });
  } else if (format === "markdown") {
    content = tableToMarkdown(table);
  } else {
    content = JSON.stringify(table, null, 2) + "\n";
  }

  await fs.mkdir(path.dirname(abs), { recursive: true });
  await fs.writeFile(abs, content, "utf8");
  return {
    outputPath: abs,
    format,
    bytes: Buffer.byteLength(content, "utf8"),
  };
}
