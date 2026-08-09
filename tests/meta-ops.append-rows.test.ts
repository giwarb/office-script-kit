// appendRows のテスト。docs/SPEC.md「B. 書き込み系」参照。
// table なら末尾追加、sheet なら usedRange 直下に追加する。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>, options?: Record<string, unknown>): any {
  const main = loadMain();
  const envelope: Record<string, unknown> = { version: "0.1", ops: [Object.assign({ id: "a1" }, op)] };
  if (options) {
    envelope.options = options;
  }
  const response = JSON.parse(main(workbook, JSON.stringify(envelope)));
  return response.results[0];
}

test("appendRows: sheet も table も未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "appendRows", values: [[1]] });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("appendRows: values 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "appendRows", sheet: "Sheet1" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("appendRows: sheet 指定時は usedRange 直下に追記する", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B2").setValues([
    ["名前", "点数"],
    ["太郎", 90],
  ]);

  const result = runOp(workbook, { op: "appendRows", sheet: "Sheet1", values: [["花子", 80]] });

  assert.equal(result.ok, true);
  assert.deepEqual(result.data.target, { sheet: "Sheet1" });
  assert.equal(result.data.address, "Sheet1!A3:B3");
  assert.equal(result.data.addedRowCount, 1);
  assert.equal(result.data.dryRun, false);
  assert.deepEqual(sheet.getRange("A3:B3").getValues(), [["花子", 80]]);
});

test("appendRows: sheet 指定時、空シートなら A1 から追記する", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "appendRows", sheet: "Sheet1", values: [["x", "y"]] });

  assert.equal(result.ok, true);
  assert.equal(result.data.address, "Sheet1!A1:B1");
});

test("appendRows: table 指定時はテーブル末尾に追加する", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B2").setValues([
    ["名前", "点数"],
    ["太郎", 90],
  ]);
  const table = sheet.addTable("A1:B2", true);
  table.setName("Scores");

  const result = runOp(workbook, { op: "appendRows", table: "Scores", values: [["花子", 80], ["次郎", 70]] });

  assert.equal(result.ok, true);
  assert.deepEqual(result.data.target, { table: "Scores" });
  assert.equal(result.data.addedRowCount, 2);
  assert.equal(table.getRowCount(), 3);
  assert.deepEqual(table.getRangeBetweenHeaderAndTotal().getValues(), [
    ["太郎", 90],
    ["花子", 80],
    ["次郎", 70],
  ]);
});

test("appendRows: 存在しないテーブルは TABLE_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "appendRows", table: "NoSuchTable", values: [[1]] });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "TABLE_NOT_FOUND");
});

test("appendRows: dryRun:true のときは追記しない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B2").setValues([
    ["名前", "点数"],
    ["太郎", 90],
  ]);

  const result = runOp(workbook, { op: "appendRows", sheet: "Sheet1", values: [["花子", 80]] }, { dryRun: true });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.deepEqual(sheet.getRange("A3:B3").getValues(), [["", ""]]);
});
