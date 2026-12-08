#!/usr/bin/env node
import { McpServer } from "@modelcontextprotocol/sdk/server/mcp.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { z } from "zod";
import { extractTablesFromDocx, extractTablesBatch } from "./parse.js";
import { mergeTables } from "./merge.js";
import { tableToCsv, tableToMarkdown, exportTableToFile } from "./format.js";
import type { TableObj } from "./types.js";

const server = new McpServer(
  { name: "word-table-extractor", version: "0.1.0" },
  {
    capabilities: { tools: {} },
    instructions:
      "提供 Word (.docx) 表格抽取、批次盤點、跨檔合併與匯出落地。\n\n" +
      "## 工具\n" +
      "- `extract_tables`：單一 .docx → 所有表格（支援 previewRows 只看表頭與前幾列，省 token）\n" +
      "- `extract_tables_batch`：多個 .docx 或資料夾路徑 → 一次盤點所有表格\n" +
      "- `merge_docx_tables`：直接指定多個 `{ docxPath, tableIndex }` 跨檔合併，可選加來源欄並直接寫入檔案（推薦：不需把大表格塞進 context）\n" +
      "- `merge_tables`：多張表 JSON → 合併後表格 + warnings\n" +
      "- `table_to_csv` / `table_to_markdown`：單張表 → CSV / GFM Markdown 文字\n" +
      "- `export_table_to_file`：將表格直接寫出為 .csv / .md / .json 檔\n\n" +
      "## 推薦工作流（省 Token）\n" +
      "1. 用 `extract_tables_batch({ paths: [...], previewRows: 2 })` 快速檢視所有檔案的表頭、title 與欄數。\n" +
      "2. 確認要合併的 `(docxPath, tableIndex)` 清單後，直接呼叫 `merge_docx_tables`（可視需要指定 `outputPath` 直接存成 CSV/MD/JSON）。\n" +
      "3. 若回傳的 `warnings` 不為空，務必告知使用者確認。",
  }
);

const tableSchema = z.object({
  tableIndex: z.number().int().min(1),
  title: z.string().optional(),
  rowCount: z.number().int().min(0),
  colCount: z.number().int().min(0),
  headerRowCount: z.number().int().min(1),
  data: z.array(z.array(z.string())),
  sourceBoundaries: z.array(z.number().int().min(0)).optional(),
});

server.registerTool(
  "extract_tables",
  {
    title: "Extract tables from Word .docx",
    description:
      "解析指定路徑的 .docx 檔，回傳所有偵測到的表格。\n" +
      "每張表包含：\n" +
      "- tableIndex：在該檔案中是第幾張表（1-based）\n" +
      "- rowCount / colCount：列數與欄數\n" +
      "- headerRowCount：結合 TH 計數與 rowspan/colspan 結構偵測自動推算\n" +
      "- data：已展開 rowspan/colspan 的二維字串陣列\n\n" +
      "後續若要合併多張表，請先比對各表的 colCount 與 data[0..headerRowCount-1]" +
      "（header 文字）以判斷是否同類。",
    inputSchema: {
      docxPath: z
        .string()
        .min(1)
        .describe("本機 .docx 檔案的絕對或相對路徑"),
      previewRows: z
        .number()
        .int()
        .min(0)
        .optional()
        .describe("可選：只回傳 header + 前 N 筆資料列以節省 token（rowCount 仍為真實總列數）"),
    },
  },
  async ({ docxPath, previewRows }) => {
    try {
      const result = await extractTablesFromDocx(docxPath, { previewRows });
      return {
        content: [
          { type: "text", text: JSON.stringify(result, null, 2) },
        ],
      };
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      return {
        isError: true,
        content: [{ type: "text", text: `extract_tables 失敗：${msg}` }],
      };
    }
  }
);

server.registerTool(
  "merge_tables",
  {
    title: "Merge multiple tables",
    description:
      "合併多張表格。表的陣列順序即合併順序：第 1 張的 header 會被保留，" +
      "後續每張跳過 headerRowCount 列。\n\n" +
      "## 行為\n" +
      "- 預設 headerRowCount = max(所有表的 headerRowCount)，避免個別表偵測失準。\n" +
      "- sourceBoundaries 記錄每張表貢獻內容的起始 row index，供呼叫端在" +
      "渲染時避免 rowspan 跨越來源表邊界。\n\n" +
      "## 防呆\n" +
      "- 硬性：colCount 不一致會 throw，請先用 extract_tables 確認。\n" +
      "- 軟性：headerRowCount 不一致、header 文字不一致時，會在 warnings " +
      "陣列中提示。warnings 不為空時應將內容告知使用者，確認是否真的要合併。\n\n" +
      "## 回傳\n" +
      "`{ table: TableObj, warnings: string[] }`",
    inputSchema: {
      tables: z
        .array(tableSchema)
        .min(2)
        .describe(
          "至少兩張表格的 JSON 陣列（通常是 extract_tables 的輸出）。" +
            "陣列順序即合併順序，第 1 張的 header 會被保留。"
        ),
      headerRowCount: z
        .number()
        .int()
        .min(1)
        .optional()
        .describe("可選：覆寫自動推算的 headerRowCount（預設為所有表的最大值）"),
      sourceNames: z
        .array(z.string())
        .optional()
        .describe(
          "可選：與 tables 等長的來源名稱陣列（如檔名）；提供時會在最前面加上「來源檔案」欄"
        ),
    },
  },
  async ({ tables, headerRowCount, sourceNames }) => {
    try {
      const merged = mergeTables(tables as TableObj[], { headerRowCount, sourceNames });
      return {
        content: [
          {
            type: "text",
            text: JSON.stringify(
              { table: merged.table, warnings: merged.warnings },
              null,
              2
            ),
          },
        ],
      };
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      return {
        isError: true,
        content: [{ type: "text", text: `merge_tables 失敗：${msg}` }],
      };
    }
  }
);

server.registerTool(
  "table_to_csv",
  {
    title: "Convert TableObj to CSV text",
    description:
      "把單張表格（通常是 extract_tables 或 merge_tables 的輸出）轉成 CSV 文字。\n" +
      "- 用 CRLF 行尾（Excel 友善）\n" +
      "- 含逗號 / 雙引號 / 換行的欄位自動以雙引號包覆並 escape\n" +
      "- 回傳純文字，不含 BOM；若需在 Excel 開檔不亂碼，存檔時自行加上 \\uFEFF",
    inputSchema: {
      table: tableSchema.describe(
        "要轉換的表格（從 extract_tables 或 merge_tables 取得）"
      ),
      includeBom: z
        .boolean()
        .optional()
        .describe("可選：是否加上 UTF-8 BOM（\\uFEFF），讓 Excel 開啟中文不亂碼（預設 false）"),
    },
  },
  async ({ table, includeBom }) => {
    try {
      const csv = tableToCsv(table as TableObj, { includeBom });
      return { content: [{ type: "text", text: csv }] };
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      return {
        isError: true,
        content: [{ type: "text", text: `table_to_csv 失敗：${msg}` }],
      };
    }
  }
);

server.registerTool(
  "table_to_markdown",
  {
    title: "Convert TableObj to GFM Markdown table",
    description:
      "把單張表格轉成 GitHub Flavored Markdown 表格。\n" +
      "- 多列 header（headerRowCount > 1）會合併成單列：同欄裡因 rowspan 展開造成" +
      "的重複文字會 dedup 後用 <br> 串接\n" +
      "- pipe 與換行字元自動 escape",
    inputSchema: {
      table: tableSchema.describe(
        "要轉換的表格（從 extract_tables 或 merge_tables 取得）"
      ),
    },
  },
  async ({ table }) => {
    try {
      const md = tableToMarkdown(table as TableObj);
      return { content: [{ type: "text", text: md }] };
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      return {
        isError: true,
        content: [{ type: "text", text: `table_to_markdown 失敗：${msg}` }],
      };
    }
  }
);

server.registerTool(
  "extract_tables_batch",
  {
    title: "Batch extract tables from multiple .docx files or directories",
    description:
      "一次解析多個 .docx 檔案或資料夾（自動掃描資料夾內的 .docx 並忽略 ~$ 暫存檔）。\n" +
      "建議搭配 `previewRows: 2` 快速盤點所有檔案的表頭、title 與欄數，再決定要合併哪些表。",
    inputSchema: {
      paths: z
        .array(z.string().min(1))
        .min(1)
        .describe("一或多個本機 .docx 檔案路徑或資料夾路徑"),
      previewRows: z
        .number()
        .int()
        .min(0)
        .optional()
        .describe("可選：只回傳 header + 前 N 筆資料列以節省 token"),
    },
  },
  async ({ paths, previewRows }) => {
    try {
      const result = await extractTablesBatch(paths, { previewRows });
      return {
        content: [{ type: "text", text: JSON.stringify(result, null, 2) }],
      };
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      return {
        isError: true,
        content: [{ type: "text", text: `extract_tables_batch 失敗：${msg}` }],
      };
    }
  }
);

server.registerTool(
  "merge_docx_tables",
  {
    title: "Merge tables directly from .docx files (and optionally export)",
    description:
      "直接依 `{ docxPath, tableIndex }` 清單從本機 .docx 讀取並合併表格，不需將整張表透過 LLM context 傳遞。\n" +
      "若提供 `outputPath`，會直接將合併結果寫出成 .csv / .md / .json 並回傳摘要；否則回傳完整合併結果。",
    inputSchema: {
      sources: z
        .array(
          z.object({
            docxPath: z.string().min(1).describe(".docx 檔案路徑"),
            tableIndex: z.number().int().min(1).describe("該檔第幾張表（1-based）"),
            sourceName: z.string().optional().describe("可選：自訂來源欄顯示名稱（預設為檔名）"),
          })
        )
        .min(2)
        .describe("至少兩張來源表，陣列順序即合併順序"),
      headerRowCount: z.number().int().min(1).optional().describe("可選：覆寫標題列數"),
      addSourceColumn: z
        .boolean()
        .optional()
        .describe("可選：是否在最前面加上「來源檔案」欄（預設 false）"),
      outputPath: z
        .string()
        .min(1)
        .optional()
        .describe("可選：直接匯出檔案路徑（依副檔名自動判斷 .csv / .md / .json）"),
      outputFormat: z
        .enum(["csv", "markdown", "json"])
        .optional()
        .describe("可選：明確指定匯出格式"),
      includeBom: z
        .boolean()
        .optional()
        .describe("可選：CSV 寫檔是否加 UTF-8 BOM（預設 true）"),
    },
  },
  async ({ sources, headerRowCount, addSourceColumn, outputPath, outputFormat, includeBom }) => {
    try {
      const cache = new Map<string, Awaited<ReturnType<typeof extractTablesFromDocx>>>();
      const tables: TableObj[] = [];
      const sourceNames: string[] = [];

      for (const src of sources) {
        let extracted = cache.get(src.docxPath);
        if (!extracted) {
          extracted = await extractTablesFromDocx(src.docxPath);
          cache.set(src.docxPath, extracted);
        }
        const found = extracted.tables.find((t) => t.tableIndex === src.tableIndex);
        if (!found) {
          throw new Error(
            `找不到 ${extracted.fileName} 的表格 ${src.tableIndex}（該檔共有 ${extracted.tableCount} 張表）`
          );
        }
        tables.push(found);
        sourceNames.push(src.sourceName ?? extracted.fileName);
      }

      const merged = mergeTables(tables, {
        headerRowCount,
        sourceNames: addSourceColumn ? sourceNames : undefined,
      });

      if (outputPath) {
        const exported = await exportTableToFile(merged.table, outputPath, {
          format: outputFormat,
          includeBom,
        });
        return {
          content: [
            {
              type: "text",
              text: JSON.stringify(
                {
                  exported,
                  summary: {
                    rowCount: merged.table.rowCount,
                    colCount: merged.table.colCount,
                    headerRowCount: merged.table.headerRowCount,
                    sourceCount: sources.length,
                  },
                  warnings: merged.warnings,
                },
                null,
                2
              ),
            },
          ],
        };
      }

      return {
        content: [
          {
            type: "text",
            text: JSON.stringify(
              { table: merged.table, warnings: merged.warnings },
              null,
              2
            ),
          },
        ],
      };
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      return {
        isError: true,
        content: [{ type: "text", text: `merge_docx_tables 失敗：${msg}` }],
      };
    }
  }
);

server.registerTool(
  "export_table_to_file",
  {
    title: "Export TableObj directly to .csv / .md / .json file",
    description:
      "將單張表格直接寫入本機檔案（自動建立父目錄），避免大表格佔用輸出 token。CSV 預設加上 UTF-8 BOM。",
    inputSchema: {
      table: tableSchema.describe("要匯出的表格"),
      outputPath: z.string().min(1).describe("目標檔案路徑（.csv / .md / .json）"),
      format: z.enum(["csv", "markdown", "json"]).optional().describe("可選：覆寫副檔名推斷的格式"),
      includeBom: z.boolean().optional().describe("可選：CSV 是否含 UTF-8 BOM（預設 true）"),
    },
  },
  async ({ table, outputPath, format, includeBom }) => {
    try {
      const exported = await exportTableToFile(table as TableObj, outputPath, {
        format,
        includeBom,
      });
      return {
        content: [{ type: "text", text: JSON.stringify(exported, null, 2) }],
      };
    } catch (err) {
      const msg = err instanceof Error ? err.message : String(err);
      return {
        isError: true,
        content: [{ type: "text", text: `export_table_to_file 失敗：${msg}` }],
      };
    }
  }
);

async function main() {
  const transport = new StdioServerTransport();
  await server.connect(transport);
  // McpServer 透過 stdio 工作後不能往 stdout 印任何 log（會干擾 JSON-RPC frame）
  // 若需要 debug，可改用 stderr：process.stderr.write("...\n");
}

main().catch((err) => {
  process.stderr.write(`MCP server fatal: ${err instanceof Error ? err.stack : String(err)}\n`);
  process.exit(1);
});
