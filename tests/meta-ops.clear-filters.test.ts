// clearFilters のテスト。docs/SPEC.md「E. 集計・応用」参照。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>, options?: Record<string, unknown>): any {
  const main = loadMain();
  const envelope: Record<string, unknown> = { version: "0.1", ops: [Object.assign({ id: "t1" }, op)] };
  if (options) {
    envelope.options = options;
  }
  const response = JSON.parse(main(workbook, JSON.stringify(envelope)));
  return response.results[0];
}

function makeFilteredTable(workbook: any) {
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B4").setValues([
    ["名前", "点数"],
    ["太郎", 30],
    ["花子", 10],
    ["次郎", 20],
  ]);
  sheet.addTable("A1:B4", true).setName("Scores");
  runOp(workbook, { op: "filterTable", table: "Scores", column: "名前", criteria: ["太郎"] });
  return sheet;
}

function rowHidden(sheet: any, row: number): boolean {
  return sheet.getRange("A" + row + ":B" + row).getRowHidden();
}

test("clearFilters: フィルタで非表示になった行が再表示される", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = makeFilteredTable(workbook);
  assert.equal(rowHidden(sheet, 3), true); // 事前条件: フィルタで非表示

  const result = runOp(workbook, { op: "clearFilters", table: "Scores" });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, false);
  assert.equal(rowHidden(sheet, 2), false);
  assert.equal(rowHidden(sheet, 3), false);
  assert.equal(rowHidden(sheet, 4), false);
});

test("clearFilters: 存在しないテーブルは TABLE_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "clearFilters", table: "NoSuchTable" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "TABLE_NOT_FOUND");
});

test("clearFilters: table 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "clearFilters" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("clearFilters: dryRun:true のときは解除しない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = makeFilteredTable(workbook);

  const result = runOp(workbook, { op: "clearFilters", table: "Scores" }, { dryRun: true });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.equal(rowHidden(sheet, 3), true); // フィルタが残ったまま
});
