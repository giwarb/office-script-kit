// insertRows のテスト。docs/SPEC.md「C. 構造系」参照。
// at は1-basedの行番号(その行を含めて下にシフトする)、count は挿入行数。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>, options?: Record<string, unknown>): any {
  const main = loadMain();
  const envelope: Record<string, unknown> = { version: "0.1", ops: [Object.assign({ id: "ir1" }, op)] };
  if (options) {
    envelope.options = options;
  }
  const response = JSON.parse(main(workbook, JSON.stringify(envelope)));
  return response.results[0];
}

test("insertRows: sheet/at/count 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  assert.equal(runOp(workbook, { op: "insertRows", at: 1, count: 1 }).error.code, "INVALID_PARAMS");
  assert.equal(runOp(workbook, { op: "insertRows", sheet: "Sheet1", count: 1 }).error.code, "INVALID_PARAMS");
  assert.equal(runOp(workbook, { op: "insertRows", sheet: "Sheet1", at: 1 }).error.code, "INVALID_PARAMS");
  assert.equal(runOp(workbook, { op: "insertRows", sheet: "Sheet1", at: 0, count: 1 }).error.code, "INVALID_PARAMS");
});

test("insertRows: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "insertRows", sheet: "NoSuch", at: 1, count: 1 });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("insertRows: 指定行の位置に空行を挿入し、既存データを下にずらす", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A3").setValues([["1行目"], ["2行目"], ["3行目"]]);

  const result = runOp(workbook, { op: "insertRows", sheet: "Sheet1", at: 2, count: 1 });

  assert.equal(result.ok, true);
  assert.equal(result.data.at, 2);
  assert.equal(result.data.count, 1);
  assert.equal(result.data.dryRun, false);
  assert.deepEqual(sheet.getRange("A1:A4").getValues(), [["1行目"], [""], ["2行目"], ["3行目"]]);
});

test("insertRows: count 分の複数行を一度に挿入できる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A2").setValues([["上"], ["下"]]);

  const result = runOp(workbook, { op: "insertRows", sheet: "Sheet1", at: 2, count: 2 });

  assert.equal(result.ok, true);
  assert.deepEqual(sheet.getRange("A1:A4").getValues(), [["上"], [""], [""], ["下"]]);
});

test("insertRows: 条件付き書式の対象領域もシフトされる(レビュー Round 1 [must 1] 再現ケース)", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A10").setValues([[1], [2], [3], [4], [5], [6], [7], [8], [9], [10]]);
  sheet.getRange("A5:A10").addConditionalFormat("colorScale");

  const result = runOp(workbook, { op: "insertRows", sheet: "Sheet1", at: 1, count: 3 });

  assert.equal(result.ok, true);
  // 新しい領域(A8:A13)と重ならない範囲だけを確認する(A5:A10 は新領域と
  // 一部重なるため、シフトされていなくても getConditionalFormats() が
  // ヒットしてしまい「シフトされたこと」の確認にならない)。
  assert.equal(sheet.getRange("A1:A7").getConditionalFormats().length, 0);
  assert.equal(sheet.getRange("A8:A13").getConditionalFormats().length, 1);
});

test("insertRows: dryRun:true のときは挿入しない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A2").setValues([["上"], ["下"]]);

  const result = runOp(workbook, { op: "insertRows", sheet: "Sheet1", at: 2, count: 1 }, { dryRun: true });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.deepEqual(sheet.getRange("A1:A2").getValues(), [["上"], ["下"]]);
});
