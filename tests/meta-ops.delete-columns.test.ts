// deleteColumns のテスト。docs/SPEC.md「C. 構造系」参照。
// 破壊的操作のため confirm: true が必須。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>, options?: Record<string, unknown>): any {
  const main = loadMain();
  const envelope: Record<string, unknown> = { version: "0.1", ops: [Object.assign({ id: "dc1" }, op)] };
  if (options) {
    envelope.options = options;
  }
  const response = JSON.parse(main(workbook, JSON.stringify(envelope)));
  return response.results[0];
}

test("deleteColumns: confirm 未指定は CONFIRM_REQUIRED", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "deleteColumns", sheet: "Sheet1", at: 1, count: 1 });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "CONFIRM_REQUIRED");
});

test("deleteColumns: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "deleteColumns", sheet: "NoSuch", at: 1, count: 1, confirm: true });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("deleteColumns: 指定列を削除し、右側のデータを詰める", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:C1").setValues([["A", "B", "C"]]);

  const result = runOp(workbook, { op: "deleteColumns", sheet: "Sheet1", at: 2, count: 1, confirm: true });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, false);
  assert.deepEqual(sheet.getRange("A1:B1").getValues(), [["A", "C"]]);
});

test("deleteColumns: dryRun:true のときは削除しない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:C1").setValues([["A", "B", "C"]]);

  const result = runOp(
    workbook,
    { op: "deleteColumns", sheet: "Sheet1", at: 2, count: 1, confirm: true },
    { dryRun: true }
  );

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.deepEqual(sheet.getRange("A1:C1").getValues(), [["A", "B", "C"]]);
});

test("deleteColumns: dryRun:true のときは confirm 未指定でもプレビューできる(レビュー Round 1 [should] 対応)", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:C1").setValues([["A", "B", "C"]]);

  const result = runOp(workbook, { op: "deleteColumns", sheet: "Sheet1", at: 2, count: 1 }, { dryRun: true });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.deepEqual(sheet.getRange("A1:C1").getValues(), [["A", "B", "C"]]);
});

test("deleteColumns: 削除範囲が結合セル領域の内部だけを削ると、結合領域の寸法が縮む(レビュー Round 1 [must 2] 再現ケース)", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:G1").setValues([[1, 2, 3, 4, 5, 6, 7]]);
  sheet.getRange("C1:G1").merge(); // C〜G(5列)を結合

  const result = runOp(workbook, { op: "deleteColumns", sheet: "Sheet1", at: 4, count: 2, confirm: true });

  assert.equal(result.ok, true);
  const merged = sheet.getRange("A1:J1").getMergedAreas();
  assert.equal(merged?.getAddress(), "Sheet1!C1:E1");
});

test("deleteColumns: 条件付き書式の対象領域もシフトされる(レビュー Round 1 [must 1] 再現ケース)", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:G1").setValues([[1, 2, 3, 4, 5, 6, 7]]);
  sheet.getRange("E1:G1").addConditionalFormat("colorScale");

  const result = runOp(workbook, { op: "deleteColumns", sheet: "Sheet1", at: 1, count: 2, confirm: true });

  assert.equal(result.ok, true);
  // 新しい領域(C1:E1)と重ならない範囲だけを確認する(E1:G1 は新領域と一部
  // 重なるため、シフトされていなくてもヒットしてしまい確認にならない)。
  assert.equal(sheet.getRange("F1:G1").getConditionalFormats().length, 0);
  assert.equal(sheet.getRange("C1:E1").getConditionalFormats().length, 1);
});
