// conditionalFormat のテスト。docs/SPEC.md「D. 整形系」参照。
// プリセット3種(colorScale/dataBar/cellValue)の最小実装。フル仕様は再現しない。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>, options?: Record<string, unknown>): any {
  const main = loadMain();
  const envelope: Record<string, unknown> = { version: "0.1", ops: [Object.assign({ id: "cf1" }, op)] };
  if (options) {
    envelope.options = options;
  }
  const response = JSON.parse(main(workbook, JSON.stringify(envelope)));
  return response.results[0];
}

test("conditionalFormat: target 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "conditionalFormat", preset: "colorScale" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("conditionalFormat: preset 未指定・不正値は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  assert.equal(runOp(workbook, { op: "conditionalFormat", target: "A1:A5" }).error.code, "INVALID_PARAMS");
  assert.equal(
    runOp(workbook, { op: "conditionalFormat", target: "A1:A5", preset: "iconSet" }).error.code,
    "INVALID_PARAMS"
  );
});

test("conditionalFormat: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "conditionalFormat", target: "NoSuch!A1:A5", preset: "colorScale" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("conditionalFormat: colorScale はルール無しで追加できる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  const result = runOp(workbook, { op: "conditionalFormat", target: "A1:A5", preset: "colorScale" });

  assert.equal(result.ok, true);
  assert.equal(result.data.preset, "colorScale");
  assert.equal(result.data.dryRun, false);
  const cfs = sheet.getRange("A1:A5").getConditionalFormats();
  assert.equal(cfs.length, 1);
  assert.equal(cfs[0].getType(), "colorScale");
});

test("conditionalFormat: dataBar はルール無しで追加できる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  const result = runOp(workbook, { op: "conditionalFormat", target: "A1:A5", preset: "dataBar" });

  assert.equal(result.ok, true);
  const cfs = sheet.getRange("A1:A5").getConditionalFormats();
  assert.equal(cfs[0].getType(), "dataBar");
});

test("conditionalFormat: cellValue は rule 未指定なら INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "conditionalFormat", target: "A1:A5", preset: "cellValue" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("conditionalFormat: cellValue は operator が between/notBetween のとき formula2 が必須", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, {
    op: "conditionalFormat",
    target: "A1:A5",
    preset: "cellValue",
    rule: { operator: "between", formula1: "50" },
  });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("conditionalFormat: cellValue はルール(演算子・比較値・塗り色)を適用する", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  const result = runOp(workbook, {
    op: "conditionalFormat",
    target: "D2:D20",
    preset: "cellValue",
    rule: { operator: "between", formula1: "50", formula2: "75", fill: "yellow" },
  });

  assert.equal(result.ok, true);
  assert.equal(result.data.address, "Sheet1!D2:D20");
  const cfs = sheet.getRange("D2:D20").getConditionalFormats();
  assert.equal(cfs.length, 1);
  const cellValue = cfs[0].getCellValue();
  assert.ok(cellValue);
  assert.deepEqual(cellValue!.getRule(), { operator: "between", formula1: "50", formula2: "75" });
});

test("conditionalFormat: cellValue の operator が greaterThan なら formula2 は不要", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  const result = runOp(workbook, {
    op: "conditionalFormat",
    target: "A1:A5",
    preset: "cellValue",
    rule: { operator: "greaterThan", formula1: "10" },
  });

  assert.equal(result.ok, true);
  const cellValue = sheet.getRange("A1:A5").getConditionalFormats()[0].getCellValue();
  assert.equal(cellValue!.getRule().operator, "greaterThan");
});

test("conditionalFormat: dryRun:true のときは追加しない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  const result = runOp(workbook, { op: "conditionalFormat", target: "A1:A5", preset: "colorScale" }, { dryRun: true });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.equal(sheet.getRange("A1:A5").getConditionalFormats().length, 0);
});
