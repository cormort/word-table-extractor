export interface TableObj {
  tableIndex: number;
  /** 表格上方擷取到的標題或說明段落（若有） */
  title?: string;
  rowCount: number;
  colCount: number;
  headerRowCount: number;
  data: string[][];
  /** 合併結果才會有：每張來源表起始 row index，用於避免 rowspan 跨越來源邊界 */
  sourceBoundaries?: number[];
}

export interface ExtractResult {
  fileName: string;
  filePath?: string;
  tableCount: number;
  tables: TableObj[];
}
