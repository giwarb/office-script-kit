// insertColumns のテスト。docs/SPEC.md「C. 構造系」参照。
// at は1-basedの列番号(3 = C列)、count は挿入列数
// (insertRows と型を揃えるための設計判断。report.md 参照)。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>, options?: Record<string, unknown>): any {
  const main = loadMain();
  const envelope: Record<string, unknown> = { version: "0.1", ops: [Object.assign({ id: "ic1" }, op)] };
  if (options) {
    envelope.options = options;
  }
  const response = JSON.parse(main(workbook, JSON.stringify(envelope)));
  return response.results[0];
}

test("insertColumns: sheet/at/count 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  assert.equal(runOp(workbook, { op: "insertColumns", at: 1, count: 1 }).error.code, "INVALID_PARAMS");
  assert.equal(runOp(workbook, { op: "insertColumns", sheet: "Sheet1", count: 1 }).error.code, "INVALID_PARAMS");
  assert.equal(runOp(workbook, { op: "insertColumns", sheet: "Sheet1", at: 1 }).error.code, "INVALID_PARAMS");
});

test("insertColumns: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "insertColumns", sheet: "NoSuch", at: 1, count: 1 });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("insertColumns: 指定列の位置に空列を挿入し、既存データを右にずらす", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:C1").setValues([["A", "B", "C"]]);

  const result = runOp(workbook, { op: "insertColumns", sheet: "Sheet1", at: 2, count: 1 });

  assert.equal(result.ok, true);
  assert.equal(result.data.at, 2);
  assert.equal(result.data.count, 1);
  assert.deepEqual(sheet.getRange("A1:D1").getValues(), [["A", "", "B", "C"]]);
});

test("insertColumns: count 分の複数列を一度に挿入できる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B1").setValues([["左", "右"]]);

  const result = runOp(workbook, { op: "insertColumns", sheet: "Sheet1", at: 2, count: 2 });

  assert.equal(result.ok, true);
  assert.deepEqual(sheet.getRange("A1:D1").getValues(), [["左", "", "", "右"]]);
});

test("insertColumns: 結合セル領域もシフトされる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:E1").setValues([[1, 2, 3, 4, 5]]);
  sheet.getRange("C1:D1").merge();

  const result = runOp(workbook, { op: "insertColumns", sheet: "Sheet1", at: 1, count: 2 });

  assert.equal(result.ok, true);
  const merged = sheet.getRange("A1:G1").getMergedAreas();
  assert.equal(merged?.getAddress(), "Sheet1!E1:F1");
});

test("insertColumns: 条件付き書式の対象領域もシフトされる(レビュー Round 1 [must 1] 再現ケース)", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:E1").setValues([[1, 2, 3, 4, 5]]);
  sheet.getRange("C1:E1").addConditionalFormat("colorScale");

  const result = runOp(workbook, { op: "insertColumns", sheet: "Sheet1", at: 1, count: 2 });

  assert.equal(result.ok, true);
  // 新しい領域(E1:G1)と重ならない範囲だけを確認する(C1:E1 は新領域と一部
  // 重なるため、シフトされていなくてもヒットしてしまい確認にならない)。
  assert.equal(sheet.getRange("A1:B1").getConditionalFormats().length, 0);
  assert.equal(sheet.getRange("E1:G1").getConditionalFormats().length, 1);
});

test("insertColumns: dryRun:true のときは挿入しない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B1").setValues([["左", "右"]]);

  const result = runOp(workbook, { op: "insertColumns", sheet: "Sheet1", at: 2, count: 1 }, { dryRun: true });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.deepEqual(sheet.getRange("A1:B1").getValues(), [["左", "右"]]);
});
