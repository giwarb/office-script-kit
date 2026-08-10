// getSheetSchema のテスト。docs/SPEC.md「A. 観察系」参照。
//
// ヘッダ行推定・列型推定(number/text/date/mixed/empty)・空列検出・
// 書式ベースの入力セル検出(青文字・黄色塗り)はヒューリスティックだが、
// brief.md の指示により判定ロジックをここで固定する(将来の変更検知用)。
//
// T008: 書式ベースの入力セル検出(inputCells)は detectInputCells: true の
// オプトイン指定時のみ実行する。既定(未指定 = false)では getCell() による
// 書式走査を一切行わず、inputCells フィールド自体をレスポンスから省略する。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook, MockRange } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>): any {
  const main = loadMain();
  const payload = JSON.stringify({ version: "0.1", ops: [Object.assign({ id: "r1" }, op)] });
  const response = JSON.parse(main(workbook, payload));
  return response.results[0];
}

test("getSheetSchema: sheet 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "getSheetSchema" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("getSheetSchema: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "getSheetSchema", sheet: "NoSuchSheet" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
  assert.equal(typeof result.error.hint, "string");
});

test("getSheetSchema: 空シートは hasData: false(既定では inputCells を含まない)", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "getSheetSchema", sheet: "Sheet1" });

  assert.equal(result.ok, true);
  assert.deepEqual(result.data, {
    sheet: "Sheet1",
    hasData: false,
    headerRow: null,
    rowCount: 0,
    columns: [],
    emptyColumns: [],
  });
});

test("getSheetSchema: 空シートに detectInputCells: true を指定した場合は inputCells を含む", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "getSheetSchema", sheet: "Sheet1", detectInputCells: true });

  assert.equal(result.ok, true);
  assert.deepEqual(result.data, {
    sheet: "Sheet1",
    hasData: false,
    headerRow: null,
    rowCount: 0,
    columns: [],
    emptyColumns: [],
    inputCells: { candidates: [], scannedCells: 0, totalDataCells: 0, truncated: false },
  });
});

test("getSheetSchema: ヘッダ行推定・列型推定(number/text/date/mixed/empty)・空列検出", function () {
  const workbook = new MockWorkbook(["Data"]);
  const sheet = workbook.getWorksheet("Data")!;

  // A: text列 / B: number列 / C: date列(numberFormatが日付) / D: mixed列 / E: 空列(ヘッダのみ)
  sheet.getRange("A1:E3").setValues([
    ["Name", "Score", "JoinDate", "Mixed", "EmptyCol"],
    ["Alice", 90, 45000, "x", ""],
    ["Bob", 85, 45001, 5, ""],
  ]);
  sheet.getRange("C2:C3").setNumberFormats([["yyyy-mm-dd"], ["yyyy-mm-dd"]]);

  const result = runOp(workbook, { op: "getSheetSchema", sheet: "Data" });

  assert.equal(result.ok, true);
  assert.equal(result.data.hasData, true);
  assert.equal(result.data.headerRow, 1);
  assert.equal(result.data.rowCount, 2);
  assert.deepEqual(result.data.columns, [
    { index: 1, letter: "A", header: "Name", type: "text" },
    { index: 2, letter: "B", header: "Score", type: "number" },
    { index: 3, letter: "C", header: "JoinDate", type: "date" },
    { index: 4, letter: "D", header: "Mixed", type: "mixed" },
    { index: 5, letter: "E", header: "EmptyCol", type: "empty" },
  ]);
  assert.deepEqual(result.data.emptyColumns, ["E"]);
  assert.equal("inputCells" in result.data, false, "detectInputCells を指定しない既定では inputCells フィールド自体を省略する");
});

test("getSheetSchema: ヘッダ行なし(先頭行に数値が混じる)は headerRow: null、全行がデータ扱い", function () {
  const workbook = new MockWorkbook(["Data"]);
  const sheet = workbook.getWorksheet("Data")!;
  sheet.getRange("A1:B2").setValues([
    [100, "x"],
    [200, "y"],
  ]);

  const result = runOp(workbook, { op: "getSheetSchema", sheet: "Data" });

  assert.equal(result.ok, true);
  assert.equal(result.data.headerRow, null);
  assert.equal(result.data.rowCount, 2);
  assert.equal(result.data.columns[0].type, "number");
  assert.equal(result.data.columns[0].header, null);
});

test("getSheetSchema: 既定(detectInputCells 未指定)では書式走査(getCell)を一切行わない", function () {
  const workbook = new MockWorkbook(["Data"]);
  const sheet = workbook.getWorksheet("Data")!;
  sheet.getRange("A1:B3").setValues([
    ["Name", "Score"],
    ["Alice", 90],
    ["Bob", 85],
  ]);
  sheet.getRange("A2").getFormat().getFont().setColor("#0070C0");
  sheet.getRange("B3").getFormat().getFill().setColor("#FFFF00");

  const originalGetCell = MockRange.prototype.getCell;
  let getCellCalls = 0;
  MockRange.prototype.getCell = function (this: MockRange, row: number, column: number) {
    getCellCalls++;
    return originalGetCell.call(this, row, column);
  };
  let result: any;
  try {
    result = runOp(workbook, { op: "getSheetSchema", sheet: "Data" });
  } finally {
    MockRange.prototype.getCell = originalGetCell;
  }

  assert.equal(result.ok, true);
  assert.equal(getCellCalls, 0, "detectInputCells を指定しない既定では getCell() を呼ばない");
  assert.equal("inputCells" in result.data, false);
});

test("getSheetSchema: detectInputCells: true で書式ベースの入力セル検出(青文字・黄色塗り)", function () {
  const workbook = new MockWorkbook(["Data"]);
  const sheet = workbook.getWorksheet("Data")!;
  sheet.getRange("A1:B3").setValues([
    ["Name", "Score"],
    ["Alice", 90],
    ["Bob", 85],
  ]);
  // A2 は入力慣習の青文字、B3 は黄色塗り。A3/B2 は書式なし(候補にならない)。
  sheet.getRange("A2").getFormat().getFont().setColor("#0070C0");
  sheet.getRange("B3").getFormat().getFill().setColor("#FFFF00");
  // ヘッダ行(A1)を青文字にしても、データ行(ヘッダ除く)しか判定対象にしない。
  sheet.getRange("A1").getFormat().getFont().setColor("#0070C0");

  const result = runOp(workbook, { op: "getSheetSchema", sheet: "Data", detectInputCells: true });

  assert.equal(result.ok, true);
  // データ行は 2 行 x 2 列 = 4 セル。上限(300)未満なので全セル走査、truncated: false。
  assert.equal(result.data.inputCells.scannedCells, 4);
  assert.equal(result.data.inputCells.totalDataCells, 4);
  assert.equal(result.data.inputCells.truncated, false);
  assert.deepEqual(result.data.inputCells.candidates, [
    { address: "Data!A2", reasons: ["blueFont"] },
    { address: "Data!B3", reasons: ["fill"] },
  ]);
});

test("getSheetSchema: 黒文字や白塗りは入力セル候補にならない", function () {
  const workbook = new MockWorkbook(["Data"]);
  const sheet = workbook.getWorksheet("Data")!;
  sheet.getRange("A1:A2").setValues([["Name"], ["Alice"]]);
  sheet.getRange("A2").getFormat().getFont().setColor("#000000");
  sheet.getRange("A2").getFormat().getFill().setColor("#FFFFFF");

  const result = runOp(workbook, { op: "getSheetSchema", sheet: "Data", detectInputCells: true });

  assert.equal(result.ok, true);
  assert.deepEqual(result.data.inputCells.candidates, []);
});

test("getSheetSchema: 書式ベース入力セル検出はデータセル数が上限(300)を超えると打ち切り、truncated: true", function () {
  const workbook = new MockWorkbook(["Data"]);
  const sheet = workbook.getWorksheet("Data")!;
  // ヘッダ1行 + データ 301行 x 2列 = 602 データセル(上限300を超える)。
  const rows: (string | number)[][] = [["Name", "Score"]];
  for (let i = 0; i < 301; i++) {
    rows.push(["Person" + i, i]);
  }
  sheet.getRange("A1:B" + rows.length).setValues(rows);
  // 走査打ち切り前(先頭側)に含まれるセルに青文字を仕込み、検出自体は機能することを確認する。
  sheet.getRange("A2").getFormat().getFont().setColor("#0070C0");

  const result = runOp(workbook, { op: "getSheetSchema", sheet: "Data", detectInputCells: true });

  assert.equal(result.ok, true);
  assert.equal(result.data.inputCells.totalDataCells, 602);
  assert.equal(result.data.inputCells.scannedCells, 300);
  assert.equal(result.data.inputCells.truncated, true);
  assert.deepEqual(result.data.inputCells.candidates, [{ address: "Data!A2", reasons: ["blueFont"] }]);
});
