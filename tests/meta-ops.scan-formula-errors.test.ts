// scanFormulaErrors のテスト。docs/SPEC.md「A. 観察系」参照。
// sheet 省略時は全シート、エラー値セル一覧を上限100件で返す。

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

test("scanFormulaErrors: sheet を指定するとそのシートだけを走査する", function () {
  const workbook = new MockWorkbook(["Sheet1", "Sheet2"]);
  workbook.getWorksheet("Sheet1")!.getRange("A1:B1").setValues([["#DIV/0!", "ok"]]);
  workbook.getWorksheet("Sheet2")!.getRange("A1").setValues([["#REF!"]]);

  const result = runOp(workbook, { op: "scanFormulaErrors", sheet: "Sheet1" });

  assert.equal(result.ok, true);
  assert.deepEqual(result.data.errors, [{ sheet: "Sheet1", address: "Sheet1!A1", errorType: "#DIV/0!" }]);
  assert.equal(result.data.count, 1);
  assert.equal(result.data.truncated, false);
});

test("scanFormulaErrors: sheet 省略時は全シートを走査する", function () {
  const workbook = new MockWorkbook(["Sheet1", "Sheet2"]);
  workbook.getWorksheet("Sheet1")!.getRange("A1").setValues([["#DIV/0!"]]);
  workbook.getWorksheet("Sheet2")!.getRange("B2").setValues([["#NAME?"]]);

  const result = runOp(workbook, { op: "scanFormulaErrors" });

  assert.equal(result.ok, true);
  assert.equal(result.data.count, 2);
  assert.deepEqual(result.data.errors, [
    { sheet: "Sheet1", address: "Sheet1!A1", errorType: "#DIV/0!" },
    { sheet: "Sheet2", address: "Sheet2!B2", errorType: "#NAME?" },
  ]);
});

test("scanFormulaErrors: 存在しないシートを指定すると SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "scanFormulaErrors", sheet: "NoSuchSheet" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("scanFormulaErrors: エラー値でない文字列(たとえば '#' を含む通常テキスト)は検出しない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  workbook.getWorksheet("Sheet1")!.getRange("A1:A2").setValues([["#タグ"], ["正常値"]]);

  const result = runOp(workbook, { op: "scanFormulaErrors", sheet: "Sheet1" });

  assert.equal(result.ok, true);
  assert.deepEqual(result.data.errors, []);
});

test("scanFormulaErrors: 100件を超えるエラーは上限で打ち切り、truncated: true", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  const values: string[][] = [];
  for (let i = 0; i < 120; i++) {
    values.push(["#REF!"]);
  }
  sheet.getRange("A1:A120").setValues(values);

  const result = runOp(workbook, { op: "scanFormulaErrors", sheet: "Sheet1" });

  assert.equal(result.ok, true);
  assert.equal(result.data.count, 100);
  assert.equal(result.data.errors.length, 100);
  assert.equal(result.data.truncated, true);
});
