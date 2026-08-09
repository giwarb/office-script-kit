// setColumnWidth のテスト。docs/SPEC.md「D. 整形系」参照。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>, options?: Record<string, unknown>): any {
  const main = loadMain();
  const envelope: Record<string, unknown> = { version: "0.1", ops: [Object.assign({ id: "sw1" }, op)] };
  if (options) {
    envelope.options = options;
  }
  const response = JSON.parse(main(workbook, JSON.stringify(envelope)));
  return response.results[0];
}

test("setColumnWidth: sheet/columns/width 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  assert.equal(runOp(workbook, { op: "setColumnWidth", columns: "A", width: 100 }).error.code, "INVALID_PARAMS");
  assert.equal(runOp(workbook, { op: "setColumnWidth", sheet: "Sheet1", width: 100 }).error.code, "INVALID_PARAMS");
  assert.equal(runOp(workbook, { op: "setColumnWidth", sheet: "Sheet1", columns: "A" }).error.code, "INVALID_PARAMS");
});

test("setColumnWidth: 不正な columns 指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "setColumnWidth", sheet: "Sheet1", columns: "1", width: 100 });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("setColumnWidth: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "setColumnWidth", sheet: "NoSuch", columns: "A", width: 100 });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("setColumnWidth: 単一列を指定して幅を設定する", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  const result = runOp(workbook, { op: "setColumnWidth", sheet: "Sheet1", columns: "A", width: 120 });

  assert.equal(result.ok, true);
  assert.equal(result.data.columns, "A");
  assert.equal(result.data.width, 120);
  assert.equal(result.data.dryRun, false);
  assert.equal(sheet.getRange("A1").getFormat().getColumnWidth(), 120);
});

test("setColumnWidth: 'A:C' のような範囲指定で複数列に一括適用する", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  const result = runOp(workbook, { op: "setColumnWidth", sheet: "Sheet1", columns: "A:C", width: 50 });

  assert.equal(result.ok, true);
  assert.equal(sheet.getRange("A1").getFormat().getColumnWidth(), 50);
  assert.equal(sheet.getRange("B1").getFormat().getColumnWidth(), 50);
  assert.equal(sheet.getRange("C1").getFormat().getColumnWidth(), 50);
  assert.notEqual(sheet.getRange("D1").getFormat().getColumnWidth(), 50);
});

test("setColumnWidth: dryRun:true のときは変更しない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  const before = sheet.getRange("A1").getFormat().getColumnWidth();

  const result = runOp(workbook, { op: "setColumnWidth", sheet: "Sheet1", columns: "A", width: 200 }, { dryRun: true });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.equal(sheet.getRange("A1").getFormat().getColumnWidth(), before);
});
