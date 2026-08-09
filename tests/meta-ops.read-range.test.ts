// readRange のテスト。docs/SPEC.md「A. 観察系」参照。
// mode の既定は "both"、maxCells 超過時はエラーではなく先頭N行+truncated:true。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>, options?: Record<string, unknown>): any {
  const main = loadMain();
  const envelope: Record<string, unknown> = { version: "0.1", ops: [Object.assign({ id: "r1" }, op)] };
  if (options) {
    envelope.options = options;
  }
  const response = JSON.parse(main(workbook, JSON.stringify(envelope)));
  return response.results[0];
}

test("readRange: target 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "readRange" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("readRange: mode 既定は both(values と formulas の両方を返す)", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1").setValues([[10]]);
  sheet.getRange("A2").setValues([[20]]);
  sheet.getRange("A3").setFormulas([["=A1+A2"]]);

  const result = runOp(workbook, { op: "readRange", target: "Sheet1!A1:A3" });

  assert.equal(result.ok, true);
  assert.equal(result.data.address, "Sheet1!A1:A3");
  assert.equal(result.data.rowCount, 3);
  assert.equal(result.data.columnCount, 1);
  assert.equal(result.data.truncated, false);
  assert.deepEqual(result.data.values, [[10], [20], [""]]);
  assert.deepEqual(result.data.formulas, [["10"], ["20"], ["=A1+A2"]]);
});

test("readRange: mode: values は values のみ、formulas キーを含まない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1").setValues([["hello"]]);

  const result = runOp(workbook, { op: "readRange", target: "A1", mode: "values" });

  assert.equal(result.ok, true);
  assert.deepEqual(result.data.values, [["hello"]]);
  assert.equal("formulas" in result.data, false);
});

test("readRange: mode: formulas は formulas のみ、values キーを含まない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1").setFormulas([["=1+1"]]);

  const result = runOp(workbook, { op: "readRange", target: "A1", mode: "formulas" });

  assert.equal(result.ok, true);
  assert.deepEqual(result.data.formulas, [["=1+1"]]);
  assert.equal("values" in result.data, false);
});

test("readRange: mode に不正な値を渡すと INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "readRange", target: "A1", mode: "wrong" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("readRange: target にシート名を省略するとアクティブシートを使う", function () {
  const workbook = new MockWorkbook(["First", "Second"]);
  workbook.setActiveWorksheet("Second");
  workbook.getWorksheet("Second")!.getRange("A1").setValues([["on second"]]);

  const result = runOp(workbook, { op: "readRange", target: "A1", mode: "values" });

  assert.equal(result.ok, true);
  assert.equal(result.data.address, "Second!A1");
  assert.deepEqual(result.data.values, [["on second"]]);
});

test("readRange: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "readRange", target: "NoSuchSheet!A1" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("readRange: 不正なアドレスは INVALID_RANGE", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "readRange", target: "Sheet1!ZZZ" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_RANGE");
});

test("readRange: 件数が maxCells を超えると、エラーにせず先頭N行 + truncated:true を返す", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A5").setValues([[1], [2], [3], [4], [5]]);

  const result = runOp(workbook, { op: "readRange", target: "A1:A5", mode: "values", maxCells: 3 });

  assert.equal(result.ok, true);
  assert.equal(result.data.truncated, true);
  assert.equal(result.data.rowCount, 3);
  assert.deepEqual(result.data.values, [[1], [2], [3]]);
});

test("readRange: maxCells が options.maxCellsPerRead の上限を超えると LIMIT_EXCEEDED", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(
    workbook,
    { op: "readRange", target: "A1", maxCells: 200 },
    { maxCellsPerRead: 100 }
  );

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "LIMIT_EXCEEDED");
});

test("readRange: options.maxCellsPerRead が既定の安全上限として使われる(超過時に truncated)", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  const values: number[][] = [];
  for (let i = 0; i < 5; i++) {
    values.push([i]);
  }
  sheet.getRange("A1:A5").setValues(values);

  const result = runOp(workbook, { op: "readRange", target: "A1:A5", mode: "values" }, { maxCellsPerRead: 2 });

  assert.equal(result.ok, true);
  assert.equal(result.data.truncated, true);
  assert.equal(result.data.rowCount, 2);
});
