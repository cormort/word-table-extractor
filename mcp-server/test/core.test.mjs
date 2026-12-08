import test from "node:test";
import assert from "node:assert/strict";
import { promises as fs } from "node:fs";
import os from "node:os";
import path from "node:path";
import { extractTablesFromHtml, extractTablesFromDocx, extractTablesBatch } from "../dist/parse.js";
import { mergeTables } from "../dist/merge.js";
import { tableToCsv, tableToMarkdown, exportTableToFile } from "../dist/format.js";

test("extractTablesFromHtml: expands rowspan/colspan and detects multi-row headers", () => {
  const html = `
    <table>
      <tr><td rowspan="2">單位</td><td colspan="2">營運量</td></tr>
      <tr><td>Q1</td><td>Q2</td></tr>
      <tr><td>北區</td><td>10</td><td>20</td></tr>
    </table>
  `;
  const tables = extractTablesFromHtml(html);
  assert.equal(tables.length, 1);
  assert.equal(tables[0].tableIndex, 1);
  assert.equal(tables[0].rowCount, 3);
  assert.equal(tables[0].colCount, 3);
  assert.equal(tables[0].headerRowCount, 2);
  assert.deepEqual(tables[0].data, [
    ["單位", "營運量", "營運量"],
    ["單位", "Q1", "Q2"],
    ["北區", "10", "20"],
  ]);
});

test("extractTablesFromHtml: skips empty tables without leaving gaps in tableIndex", () => {
  const html = `
    <table></table>
    <table><tr><th>A</th><th>B</th></tr><tr><td>1</td><td>2</td></tr></table>
  `;
  const tables = extractTablesFromHtml(html);
  assert.equal(tables.length, 1);
  assert.equal(tables[0].tableIndex, 1);
  assert.equal(tables[0].headerRowCount, 1);
});

test("extractTablesFromDocx: rejects non-docx path and directories", async () => {
  await assert.rejects(
    () => extractTablesFromDocx("."),
    /不是檔案/
  );
  await assert.rejects(
    () => extractTablesFromDocx("package.json"),
    /僅支援 \.docx/
  );
});

test("mergeTables: merges matching tables and supports sourceNames column", () => {
  const t1 = {
    tableIndex: 1,
    rowCount: 3,
    colCount: 2,
    headerRowCount: 2,
    data: [
      ["部門", "業績"],
      ["部門", "金額"],
      ["A組", "100"],
    ],
  };
  const t2 = {
    tableIndex: 1,
    rowCount: 3,
    colCount: 2,
    headerRowCount: 2,
    data: [
      ["部門", "業績"],
      ["部門", "金額"],
      ["B組", "200"],
    ],
  };

  const { table, warnings } = mergeTables([t1, t2], {
    sourceNames: ["一月報表", "二月報表"],
  });

  assert.equal(warnings.length, 0);
  assert.equal(table.colCount, 3);
  assert.equal(table.rowCount, 4);
  assert.equal(table.headerRowCount, 2);
  assert.deepEqual(table.sourceBoundaries, [0, 3]);
  assert.deepEqual(table.data, [
    ["來源檔案", "部門", "業績"],
    ["來源檔案", "部門", "金額"],
    ["一月報表", "A組", "100"],
    ["二月報表", "B組", "200"],
  ]);
});

test("mergeTables: throws on colCount mismatch and warns on header mismatch", () => {
  const t1 = {
    tableIndex: 1,
    rowCount: 2,
    colCount: 2,
    headerRowCount: 1,
    data: [["A", "B"], ["1", "2"]],
  };
  const t2DiffCol = {
    tableIndex: 2,
    rowCount: 2,
    colCount: 3,
    headerRowCount: 1,
    data: [["A", "B", "C"], ["1", "2", "3"]],
  };
  assert.throws(() => mergeTables([t1, t2DiffCol]), /colCount 不一致/);

  const t2DiffHeader = {
    tableIndex: 2,
    rowCount: 2,
    colCount: 2,
    headerRowCount: 1,
    data: [["A", "X"], ["3", "4"]],
  };
  const res = mergeTables([t1, t2DiffHeader]);
  assert.equal(res.warnings.length, 1);
  assert.match(res.warnings[0], /header 文字與第 1 張不完全一致/);
});

test("tableToCsv: escapes special chars and optionally prepends BOM", () => {
  const table = {
    tableIndex: 1,
    rowCount: 2,
    colCount: 2,
    headerRowCount: 1,
    data: [
      ["名稱", "備註"],
      ['A, "B"', "line1\nline2"],
    ],
  };
  const plain = tableToCsv(table);
  assert.equal(plain, '名稱,備註\r\n"A, ""B""","line1\nline2"');
  const withBom = tableToCsv(table, { includeBom: true });
  assert.equal(withBom.startsWith("\uFEFF"), true);
});

test("tableToMarkdown: merges multi-row headers, escapes pipes, and pads ragged rows", () => {
  const table = {
    tableIndex: 1,
    rowCount: 3,
    colCount: 3,
    headerRowCount: 2,
    data: [
      ["單位", "營運量", "營運量"],
      ["單位", "Q1", "Q2"],
      ["北|區", "10"], // intentionally short row
    ],
  };
  const md = tableToMarkdown(table);
  assert.equal(
    md,
    [
      "| 單位 | 營運量<br>Q1 | 營運量<br>Q2 |",
      "| --- | --- | --- |",
      "| 北\\|區 | 10 |  |",
      "",
    ].join("\n")
  );
});

test("extractTablesFromHtml: captures context heading, excludes nested table text, and supports previewRows", () => {
  const html = `
    <h2>表 1：北區營運統計</h2>
    <table>
      <tr><th>項目</th><th>說明</th></tr>
      <tr><td>主項目</td><td>外層文字<table><tr><td>內層格</td></tr></table></td></tr>
      <tr><td>次項目</td><td>第二列</td></tr>
      <tr><td>三項目</td><td>第三列</td></tr>
    </table>
  `;
  const full = extractTablesFromHtml(html);
  assert.equal(full.length, 2);
  assert.equal(full[0].title, "表 1：北區營運統計");
  assert.equal(full[0].data[1][1], "外層文字");
  assert.equal(full[1].data[0][0], "內層格");

  const preview = extractTablesFromHtml(html, { previewRows: 1 });
  assert.equal(preview[0].rowCount, 4);
  assert.equal(preview[0].data.length, 2); // 1 header + 1 preview row
});

test("extractTablesBatch: handles empty directory and reports missing paths cleanly", async () => {
  const tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), "wte-batch-"));
  try {
    const res = await extractTablesBatch([tmpDir, path.join(tmpDir, "missing.docx")]);
    assert.equal(res.files.length, 0);
    assert.equal(res.errors.length, 1);
  } finally {
    await fs.rm(tmpDir, { recursive: true, force: true });
  }
});

test("exportTableToFile: writes CSV with BOM and Markdown to disk", async () => {
  const tmpDir = await fs.mkdtemp(path.join(os.tmpdir(), "wte-export-"));
  const table = {
    tableIndex: 1,
    rowCount: 2,
    colCount: 2,
    headerRowCount: 1,
    data: [["名稱", "數值"], ["北區", "42"]],
  };
  try {
    const csvOut = path.join(tmpDir, "sub", "out.csv");
    const csvRes = await exportTableToFile(table, csvOut);
    assert.equal(csvRes.format, "csv");
    const csvText = await fs.readFile(csvOut, "utf8");
    assert.equal(csvText.startsWith("\uFEFF名稱,數值"), true);

    const mdOut = path.join(tmpDir, "out.md");
    const mdRes = await exportTableToFile(table, mdOut);
    assert.equal(mdRes.format, "markdown");
    const mdText = await fs.readFile(mdOut, "utf8");
    assert.match(mdText, /\| 名稱 \| 數值 \|/);
  } finally {
    await fs.rm(tmpDir, { recursive: true, force: true });
  }
});
