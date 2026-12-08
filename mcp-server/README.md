# word-table-extractor MCP server

把 [Word 表格提取與多檔合併工具](../index.html) 的核心邏輯包成 MCP server，讓支援 Model Context Protocol 的 AI agent（Claude Desktop、Claude Code、Cline …）可以直接呼叫表格抽取、合併與格式轉換功能。

## 提供的工具

| 工具 | 輸入 | 輸出 |
|---|---|---|
| `extract_tables` | `docxPath`、選填 `previewRows` | `{ fileName, filePath, tableCount, tables: [...] }` |
| `extract_tables_batch` | `paths: string[]`（檔案或資料夾）、選填 `previewRows` | `{ files: [...], errors: [...] }` |
| `merge_docx_tables` | `sources: [{ docxPath, tableIndex, sourceName? }]`、選填 `addSourceColumn`、`outputPath` | 合併結果或寫檔摘要（不需將大表經由 LLM context 傳遞） |
| `merge_tables` | `tables: TableObj[]`（≥2）、選填 `headerRowCount`、`sourceNames` | `{ table: TableObj, warnings: string[] }` |
| `table_to_csv` | `table: TableObj`、選填 `includeBom` | CSV 純文字（CRLF） |
| `table_to_markdown` | `table: TableObj` | GFM Markdown 表格文字 |
| `export_table_to_file` | `table: TableObj`、`outputPath`、選填 `format`、`includeBom` | `{ outputPath, format, bytes }` |

`TableObj` 結構：

```ts
{
  tableIndex: number;
  rowCount: number;
  colCount: number;
  headerRowCount: number;       // 自動偵測
  data: string[][];             // 已展開 rowspan/colspan 的二維陣列
  sourceBoundaries?: number[];  // 僅合併結果才有
}
```

## 安裝

```bash
cd mcp-server
npm install
npm run build
```

建置產物在 `dist/index.js`，可直接執行：

```bash
node dist/index.js
```

## 在 Claude Desktop / Claude Code 中設定

編輯設定檔（位置依平台而異）：

- macOS Claude Desktop：`~/Library/Application Support/Claude/claude_desktop_config.json`
- Claude Code：`~/.claude.json` 或專案內 `.mcp.json`

加入：

```json
{
  "mcpServers": {
    "word-table-extractor": {
      "command": "node",
      "args": ["/path/to/word-table-extractor/mcp-server/dist/index.js"]
    }
  }
}
```

重啟客戶端後即可在工具列表看到 `extract_tables` 與 `merge_tables`。

## 典型使用流程（agent 視角）

```
1. extract_tables({ docxPath: "/path/to/report-A.docx" })
   → 拿到 tables[0..N]

2. extract_tables({ docxPath: "/path/to/report-B.docx" })
   → 拿到另一組 tables

3. 從兩組裡挑出 colCount 相同的目標表

4. merge_tables({ tables: [A.tables[0], B.tables[0]] })
   → 拿到 mergedTable（含 sourceBoundaries）
```

## 注意事項

- `extract_tables` 只接受**本機檔案路徑**。若你的 agent 是雲端執行的，請先把檔案放到本機。
- `merge_tables` 會強制檢查所有表的 `colCount` 必須一致（不一致會直接回報錯誤）；若 `headerRowCount` 或 header 文字不一致則會附帶 `warnings` 提醒呼叫端確認。
- stdout 只用於 JSON-RPC，debug 訊息一律走 stderr。

## 開發

```bash
npm run dev   # tsc --watch
```
