// sampleRows のテスト。docs/SPEC.md「A. 観察系」参照。
// sheet か table のいずれか、count(既定5)、position("head"|"tail"|"random")。
// position: "random" は brief.md の指示により「件数・元データへの包含」で
// 検証する(順序や具体的な行までは固定しない)。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>): any {
  const main = loadMain();
  const payload = JSON.stringify({ version: "0.1", ops: [Object.assign({ id: "r1" }, op)] });
  const response = JSON.parse(main(workbook, payload));
  return response.results[0];
}

function buildSheetWithRows(rowCount: number) {
  const workbook = new MockWorkbook(["Data"]);
  const sheet = workbook.getWorksheet("Data")!;
  const values: (string | number)[][] = [["Name", "Score"]];
  for (let i = 1; i <= rowCount; i++) {
    values.push(["Person" + i, i * 10]);
  }
  sheet.getRange("A1:B" + (rowCount + 1)).setValues(values);
  return workbook;
}

test("sampleRows: sheet も table も未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "sampleRows" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("sampleRows: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "sampleRows", sheet: "NoSuchSheet" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("sampleRows: 存在しないテーブルは TABLE_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "sampleRows", table: "NoSuchTable" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "TABLE_NOT_FOUND");
});

test("sampleRows: count 既定は5、position 既定は head", function () {
  const workbook = buildSheetWithRows(10);
  const result = runOp(workbook, { op: "sampleRows", sheet: "Data" });

  assert.equal(result.ok, true);
  assert.equal(result.data.count, 5);
  assert.equal(result.data.position, "head");
  assert.deepEqual(result.data.header, ["Name", "Score"]);
  assert.equal(result.data.headerRowNumber, 1);
  assert.equal(result.data.headerAssumed, true);
  assert.equal(result.data.returnedCount, 5);
  assert.deepEqual(
    result.data.rows.map(function (r: any) { return r.rowNumber; }),
    [2, 3, 4, 5, 6]
  );
  assert.deepEqual(result.data.rows[0].values, ["Person1", 10]);
});

test("sampleRows: sheet 指定時はヘッダ行推定をせず常に先頭行をヘッダ扱いする(既知の制約。headerAssumed: true で明示)", function () {
  // ヘッダの無い生データシート(1行目から数値データが並ぶ)に sheet 指定で
  // sampleRows を呼ぶと、本来のデータ1行目が header に取られて rows から
  // 欠落する。getSheetSchema のようなヘッダ行推定ヒューリスティックは
  // 使わない、という T003 レビュー Round 1 [should] 指摘への対応として、
  // この既知の挙動を固定するテストと headerAssumed フラグの両方で明示する。
  const workbook = new MockWorkbook(["RawData"]);
  const sheet = workbook.getWorksheet("RawData")!;
  sheet.getRange("A1:B3").setValues([
    [100, 1000],
    [200, 2000],
    [300, 3000],
  ]);

  const result = runOp(workbook, { op: "sampleRows", sheet: "RawData" });

  assert.equal(result.ok, true);
  assert.equal(result.data.headerAssumed, true);
  // 本来のデータ1行目 [100, 1000] が header として扱われてしまう。
  assert.deepEqual(result.data.header, [100, 1000]);
  assert.equal(result.data.headerRowNumber, 1);
  // rows には残り2行分しか含まれない(1行目はヘッダ扱いで欠落する)。
  assert.equal(result.data.returnedCount, 2);
  assert.deepEqual(
    result.data.rows.map(function (r: any) { return r.values; }),
    [[200, 2000], [300, 3000]]
  );
});

test("sampleRows: position: tail は末尾から返し、行番号は元データのものを保つ", function () {
  const workbook = buildSheetWithRows(10);
  const result = runOp(workbook, { op: "sampleRows", sheet: "Data", position: "tail", count: 3 });

  assert.equal(result.ok, true);
  assert.deepEqual(
    result.data.rows.map(function (r: any) { return r.rowNumber; }),
    [9, 10, 11]
  );
  assert.deepEqual(result.data.rows[2].values, ["Person10", 100]);
});

test("sampleRows: count がデータ行数を超える場合は実件数だけ返す(エラーにしない)", function () {
  const workbook = buildSheetWithRows(2);
  const result = runOp(workbook, { op: "sampleRows", sheet: "Data", count: 10 });

  assert.equal(result.ok, true);
  assert.equal(result.data.count, 10);
  assert.equal(result.data.returnedCount, 2);
  assert.equal(result.data.rows.length, 2);
});

test("sampleRows: position: random は指定件数を返し、返した行は必ず元データに含まれ、重複しない", function () {
  const workbook = buildSheetWithRows(20);
  const result = runOp(workbook, { op: "sampleRows", sheet: "Data", position: "random", count: 6 });

  assert.equal(result.ok, true);
  assert.equal(result.data.returnedCount, 6);
  assert.equal(result.data.rows.length, 6);

  const sourceRowNumbers = new Set<number>();
  for (let i = 2; i <= 21; i++) {
    sourceRowNumbers.add(i);
  }
  const seen = new Set<number>();
  for (const row of result.data.rows) {
    assert.equal(sourceRowNumbers.has(row.rowNumber), true);
    assert.equal(seen.has(row.rowNumber), false); // 重複なし
    seen.add(row.rowNumber);
    // rowNumber と values の対応が壊れていないことも確認する。
    const expectedIndex = row.rowNumber - 1; // Person<N> の N は rowNumber-1 (ヘッダが1行目のため)
    assert.deepEqual(row.values, ["Person" + expectedIndex, expectedIndex * 10]);
  }
});

test("sampleRows: 空シート(usedRangeなし)は空のサンプルを返す", function () {
  const workbook = new MockWorkbook(["Data"]);
  const result = runOp(workbook, { op: "sampleRows", sheet: "Data" });

  assert.equal(result.ok, true);
  assert.equal(result.data.header, null);
  assert.deepEqual(result.data.rows, []);
  assert.equal(result.data.returnedCount, 0);
});

test("sampleRows: table を指定するとテーブルのヘッダ+データ行から返す", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B4").setValues([
    ["Name", "Score"],
    ["Alice", 90],
    ["Bob", 80],
    ["Carol", 70],
  ]);
  const table = sheet.addTable("A1:B4", true);
  table.setName("Scores");

  const result = runOp(workbook, { op: "sampleRows", table: "Scores", count: 2 });

  assert.equal(result.ok, true);
  assert.deepEqual(result.data.source, { table: "Scores", sheet: "Sheet1" });
  assert.deepEqual(result.data.header, ["Name", "Score"]);
  assert.equal(result.data.headerRowNumber, 1);
  // table 指定時はテーブル自身の設定からヘッダ有無を判定しており、
  // sheet 指定時のような「機械的な先頭行=ヘッダ」の推測ではない。
  assert.equal(result.data.headerAssumed, false);
  assert.deepEqual(
    result.data.rows.map(function (r: any) { return r.values; }),
    [["Alice", 90], ["Bob", 80]]
  );
  assert.deepEqual(
    result.data.rows.map(function (r: any) { return r.rowNumber; }),
    [2, 3]
  );
});

test("sampleRows: ヘッダなしテーブルは header: null で全行がデータ扱い", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A2").setValues([["Alice"], ["Bob"]]);
  const table = sheet.addTable("A1:A2", false);

  const result = runOp(workbook, { op: "sampleRows", table: table.getName() });

  assert.equal(result.ok, true);
  assert.equal(result.data.header, null);
  assert.equal(result.data.returnedCount, 2);
});
