// deleteRows のテスト。docs/SPEC.md「C. 構造系」参照。
// 破壊的操作のため confirm: true が必須。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>, options?: Record<string, unknown>): any {
  const main = loadMain();
  const envelope: Record<string, unknown> = { version: "0.1", ops: [Object.assign({ id: "dr1" }, op)] };
  if (options) {
    envelope.options = options;
  }
  const response = JSON.parse(main(workbook, JSON.stringify(envelope)));
  return response.results[0];
}

test("deleteRows: sheet/at/count 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  assert.equal(runOp(workbook, { op: "deleteRows", at: 1, count: 1, confirm: true }).error.code, "INVALID_PARAMS");
  assert.equal(runOp(workbook, { op: "deleteRows", sheet: "Sheet1", count: 1, confirm: true }).error.code, "INVALID_PARAMS");
  assert.equal(runOp(workbook, { op: "deleteRows", sheet: "Sheet1", at: 1, confirm: true }).error.code, "INVALID_PARAMS");
});

test("deleteRows: confirm 未指定・false は CONFIRM_REQUIRED", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  assert.equal(runOp(workbook, { op: "deleteRows", sheet: "Sheet1", at: 1, count: 1 }).error.code, "CONFIRM_REQUIRED");
  assert.equal(
    runOp(workbook, { op: "deleteRows", sheet: "Sheet1", at: 1, count: 1, confirm: false }).error.code,
    "CONFIRM_REQUIRED"
  );
});

test("deleteRows: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "deleteRows", sheet: "NoSuch", at: 1, count: 1, confirm: true });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("deleteRows: 指定行を削除し、下側のデータを詰める", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A3").setValues([["1行目"], ["2行目"], ["3行目"]]);

  const result = runOp(workbook, { op: "deleteRows", sheet: "Sheet1", at: 2, count: 1, confirm: true });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, false);
  assert.deepEqual(sheet.getRange("A1:A2").getValues(), [["1行目"], ["3行目"]]);
});

test("deleteRows: count 分の複数行を一度に削除できる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A4").setValues([["1"], ["2"], ["3"], ["4"]]);

  const result = runOp(workbook, { op: "deleteRows", sheet: "Sheet1", at: 2, count: 2, confirm: true });

  assert.equal(result.ok, true);
  assert.deepEqual(sheet.getRange("A1:A2").getValues(), [["1"], ["4"]]);
});

test("deleteRows: dryRun:true のときは削除しない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A3").setValues([["1行目"], ["2行目"], ["3行目"]]);

  const result = runOp(workbook, { op: "deleteRows", sheet: "Sheet1", at: 2, count: 1, confirm: true }, { dryRun: true });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.deepEqual(sheet.getRange("A1:A3").getValues(), [["1行目"], ["2行目"], ["3行目"]]);
});

test("deleteRows: dryRun:true のときは confirm 未指定でもプレビューできる(レビュー Round 1 [should] 対応)", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A3").setValues([["1行目"], ["2行目"], ["3行目"]]);

  const result = runOp(workbook, { op: "deleteRows", sheet: "Sheet1", at: 2, count: 1 }, { dryRun: true });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.deepEqual(sheet.getRange("A1:A3").getValues(), [["1行目"], ["2行目"], ["3行目"]]);
});

test("deleteRows: 削除範囲が結合セル領域の内部だけを削ると、結合領域の寸法が縮む(レビュー Round 1 [must 2] 再現ケース)", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A3").setValues([["a"], ["b"], ["c"]]);
  sheet.getRange("A3:A7").merge(); // 行3〜7(5行)を結合

  const result = runOp(workbook, { op: "deleteRows", sheet: "Sheet1", at: 4, count: 2, confirm: true });

  assert.equal(result.ok, true);
  const merged = sheet.getRange("A1:A10").getMergedAreas();
  assert.equal(merged?.getAddress(), "Sheet1!A3:A5");
});

test("deleteRows: 条件付き書式の対象領域もシフトされる(レビュー Round 1 [must 1] 再現ケース)", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A10").setValues([[1], [2], [3], [4], [5], [6], [7], [8], [9], [10]]);
  sheet.getRange("A8:A10").addConditionalFormat("colorScale");

  const result = runOp(workbook, { op: "deleteRows", sheet: "Sheet1", at: 1, count: 3, confirm: true });

  assert.equal(result.ok, true);
  assert.equal(sheet.getRange("A8:A10").getConditionalFormats().length, 0);
  assert.equal(sheet.getRange("A5:A7").getConditionalFormats().length, 1);
});
