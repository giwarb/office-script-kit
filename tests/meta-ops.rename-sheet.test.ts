// renameSheet のテスト。docs/SPEC.md「C. 構造系」参照。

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

test("renameSheet: sheet/newName 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  assert.equal(runOp(workbook, { op: "renameSheet", newName: "X" }).error.code, "INVALID_PARAMS");
  assert.equal(runOp(workbook, { op: "renameSheet", sheet: "Sheet1" }).error.code, "INVALID_PARAMS");
});

test("renameSheet: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "renameSheet", sheet: "NoSuch", newName: "X" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("renameSheet: 正常にリネームする", function () {
  const workbook = new MockWorkbook(["Sheet1"]);

  const result = runOp(workbook, { op: "renameSheet", sheet: "Sheet1", newName: "Renamed" });

  assert.equal(result.ok, true);
  assert.equal(result.data.sheet, "Sheet1");
  assert.equal(result.data.newName, "Renamed");
  assert.equal(result.data.dryRun, false);
  assert.ok(workbook.getWorksheet("Renamed"));
  assert.equal(workbook.getWorksheet("Sheet1"), undefined);
});

test("renameSheet: 新しい名前が既存シートと重複する場合は SHEET_EXISTS", function () {
  const workbook = new MockWorkbook(["Sheet1", "Sheet2"]);

  const result = runOp(workbook, { op: "renameSheet", sheet: "Sheet1", newName: "Sheet2" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_EXISTS");
});

test("renameSheet: newName が自分自身と同じ場合は SHEET_EXISTS にならない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);

  const result = runOp(workbook, { op: "renameSheet", sheet: "Sheet1", newName: "Sheet1" });

  assert.equal(result.ok, true);
});

test("renameSheet: dryRun:true のときはリネームしない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);

  const result = runOp(workbook, { op: "renameSheet", sheet: "Sheet1", newName: "Renamed" }, { dryRun: true });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.ok(workbook.getWorksheet("Sheet1"));
  assert.equal(workbook.getWorksheet("Renamed"), undefined);
});
