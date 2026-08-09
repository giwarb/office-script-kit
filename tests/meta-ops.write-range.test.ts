// writeRange のテスト。docs/SPEC.md「B. 書き込み系」参照。
// target は左上セルのみ指定でも可(values 寸法から範囲決定)。明示範囲と
// values の寸法不一致は SIZE_MISMATCH。dryRun・MERGED_CELL も検証する。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>, options?: Record<string, unknown>): any {
  const main = loadMain();
  const envelope: Record<string, unknown> = { version: "0.1", ops: [Object.assign({ id: "w1" }, op)] };
  if (options) {
    envelope.options = options;
  }
  const response = JSON.parse(main(workbook, JSON.stringify(envelope)));
  return response.results[0];
}

test("writeRange: target 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "writeRange", values: [[1]] });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("writeRange: values 未指定・空・不整形は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);

  assert.equal(runOp(workbook, { op: "writeRange", target: "A1" }).error.code, "INVALID_PARAMS");
  assert.equal(runOp(workbook, { op: "writeRange", target: "A1", values: [] }).error.code, "INVALID_PARAMS");
  assert.equal(
    runOp(workbook, { op: "writeRange", target: "A1", values: [[1, 2], [3]] }).error.code,
    "INVALID_PARAMS"
  );
});

test("writeRange: target が左上セルのみの場合、values の寸法から範囲を決定して書き込む", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, {
    op: "writeRange",
    target: "Sheet1!A1",
    values: [
      ["名前", "点数"],
      ["太郎", 90],
    ],
  });

  assert.equal(result.ok, true);
  assert.equal(result.data.address, "Sheet1!A1:B2");
  assert.equal(result.data.rowCount, 2);
  assert.equal(result.data.columnCount, 2);
  assert.equal(result.data.dryRun, false);

  const sheet = workbook.getWorksheet("Sheet1")!;
  assert.deepEqual(sheet.getRange("A1:B2").getValues(), [
    ["名前", "点数"],
    ["太郎", 90],
  ]);
});

test("writeRange: target が明示範囲かつ values 寸法と一致すれば書き込む", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "writeRange", target: "A1:B1", values: [[1, 2]] });

  assert.equal(result.ok, true);
  assert.equal(result.data.address, "Sheet1!A1:B1");
  const sheet = workbook.getWorksheet("Sheet1")!;
  assert.deepEqual(sheet.getRange("A1:B1").getValues(), [[1, 2]]);
});

test("writeRange: target が明示範囲かつ values 寸法が不一致なら SIZE_MISMATCH", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "writeRange", target: "A1:B2", values: [[1, 2]] });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SIZE_MISMATCH");
});

test("writeRange: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "writeRange", target: "NoSuchSheet!A1", values: [[1]] });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("writeRange: dryRun:true のときは書き込まず、対象範囲・寸法だけを返す", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(
    workbook,
    { op: "writeRange", target: "A1", values: [["x", "y"]] },
    { dryRun: true }
  );

  assert.equal(result.ok, true);
  assert.equal(result.data.address, "Sheet1!A1:B1");
  assert.equal(result.data.dryRun, true);

  const sheet = workbook.getWorksheet("Sheet1")!;
  assert.deepEqual(sheet.getRange("A1:B1").getValues(), [["", ""]]);
});

test("writeRange: 結合セルの非アンカー部分を含む範囲への書き込みは MERGED_CELL(hint にアンカーアドレス)", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B2").merge();

  // B2 は結合領域(アンカー A1)の非アンカー部分。
  const result = runOp(workbook, { op: "writeRange", target: "B2", values: [[1]] });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "MERGED_CELL");
  assert.match(result.error.hint, /Sheet1!A1/);
});

test("writeRange: 結合セルのアンカーを含む範囲全体への書き込みはエラーにならない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B2").merge();

  const result = runOp(workbook, { op: "writeRange", target: "A1:B2", values: [[1, 2], [3, 4]] });

  assert.equal(result.ok, true);
});

test("writeRange: アンカーを含んでいても結合領域全体を包含しない範囲への書き込みは MERGED_CELL(T004 レビュー Round 1 [should])", function () {
  // 結合領域 A1:B2(アンカー A1)。書き込み範囲 A1:C1 はアンカーを含むが、
  // 結合領域の残り(B2、行2)を含んでいない「はみ出し」ケース。
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B2").merge();

  const result = runOp(workbook, { op: "writeRange", target: "A1:C1", values: [[1, 2, 3]] });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "MERGED_CELL");
  assert.match(result.error.hint, /Sheet1!A1/);
  assert.match(result.error.hint, /Sheet1!A1:B2/);
});
