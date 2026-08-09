// autofitColumns のテスト。docs/SPEC.md「D. 整形系」参照。
// columns 省略時は usedRange の全列が対象になる。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>, options?: Record<string, unknown>): any {
  const main = loadMain();
  const envelope: Record<string, unknown> = { version: "0.1", ops: [Object.assign({ id: "af1" }, op)] };
  if (options) {
    envelope.options = options;
  }
  const response = JSON.parse(main(workbook, JSON.stringify(envelope)));
  return response.results[0];
}

test("autofitColumns: sheet 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "autofitColumns" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("autofitColumns: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "autofitColumns", sheet: "NoSuch" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("autofitColumns: columns 未指定なら usedRange の全列が自動調整される", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B1").setValues([["非常に長い文字列のセルです", "短"]]);
  const before = sheet.getRange("A1").getFormat().getColumnWidth();

  const result = runOp(workbook, { op: "autofitColumns", sheet: "Sheet1" });

  assert.equal(result.ok, true);
  assert.equal(result.data.columns, "A:B");
  assert.equal(result.data.dryRun, false);
  const after = sheet.getRange("A1").getFormat().getColumnWidth();
  assert.ok(after > before, "長い文字列を含む列の幅は既定値より広がるはず");
});

test("autofitColumns: columns を指定するとその範囲だけが対象になる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B1").setValues([["非常に長い文字列のセルです", "非常に長い文字列のセルです"]]);

  const result = runOp(workbook, { op: "autofitColumns", sheet: "Sheet1", columns: "A" });

  assert.equal(result.ok, true);
  assert.equal(result.data.columns, "A");
  const widthA = sheet.getRange("A1").getFormat().getColumnWidth();
  const widthB = sheet.getRange("B1").getFormat().getColumnWidth();
  assert.notEqual(widthA, widthB);
});

test("autofitColumns: データが無いシートで columns も未指定なら no-op で成功する", function () {
  const workbook = new MockWorkbook(["Sheet1"]);

  const result = runOp(workbook, { op: "autofitColumns", sheet: "Sheet1" });

  assert.equal(result.ok, true);
  assert.equal(result.data.columns, null);
});

test("autofitColumns: dryRun:true のときは調整しない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1").setValues([["非常に長い文字列のセルです"]]);
  const before = sheet.getRange("A1").getFormat().getColumnWidth();

  const result = runOp(workbook, { op: "autofitColumns", sheet: "Sheet1" }, { dryRun: true });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.equal(sheet.getRange("A1").getFormat().getColumnWidth(), before);
});
