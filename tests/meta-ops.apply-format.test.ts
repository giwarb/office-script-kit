// applyFormat のテスト。docs/SPEC.md「D. 整形系」参照。
// format: { numberFormat?, bold?, italic?, fontSize?, fontColor?, fill?, hAlign?, vAlign?, wrap?, borders? }

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>, options?: Record<string, unknown>): any {
  const main = loadMain();
  const envelope: Record<string, unknown> = { version: "0.1", ops: [Object.assign({ id: "f1" }, op)] };
  if (options) {
    envelope.options = options;
  }
  const response = JSON.parse(main(workbook, JSON.stringify(envelope)));
  return response.results[0];
}

test("applyFormat: target 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "applyFormat", format: { bold: true } });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("applyFormat: format 未指定・空オブジェクトは INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  assert.equal(runOp(workbook, { op: "applyFormat", target: "A1" }).error.code, "INVALID_PARAMS");
  assert.equal(runOp(workbook, { op: "applyFormat", target: "A1", format: {} }).error.code, "INVALID_PARAMS");
});

test("applyFormat: 不正な hAlign/vAlign/borders は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  assert.equal(
    runOp(workbook, { op: "applyFormat", target: "A1", format: { hAlign: "middle" } }).error.code,
    "INVALID_PARAMS"
  );
  assert.equal(
    runOp(workbook, { op: "applyFormat", target: "A1", format: { vAlign: "middle" } }).error.code,
    "INVALID_PARAMS"
  );
  assert.equal(
    runOp(workbook, { op: "applyFormat", target: "A1", format: { borders: "thick" } }).error.code,
    "INVALID_PARAMS"
  );
});

test("applyFormat: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "applyFormat", target: "NoSuch!A1", format: { bold: true } });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("applyFormat: bold/italic/fontSize/fontColor/fill/hAlign/vAlign/wrap/numberFormat を適用する", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  const result = runOp(workbook, {
    op: "applyFormat",
    target: "A1",
    format: {
      numberFormat: "0.00",
      bold: true,
      italic: true,
      fontSize: 14,
      fontColor: "#FF0000",
      fill: "#FFFF00",
      hAlign: "center",
      vAlign: "top",
      wrap: true,
    },
  });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, false);
  assert.deepEqual(
    result.data.applied.slice().sort(),
    ["bold", "fill", "fontColor", "fontSize", "hAlign", "italic", "numberFormat", "vAlign", "wrap"].sort()
  );
  const range = sheet.getRange("A1");
  const fmt = range.getFormat();
  assert.equal(fmt.getFont().getBold(), true);
  assert.equal(fmt.getFont().getItalic(), true);
  assert.equal(fmt.getFont().getSize(), 14);
  assert.equal(fmt.getFont().getColor(), "#FF0000");
  assert.equal(fmt.getFill().getColor(), "#FFFF00");
  assert.equal(fmt.getHorizontalAlignment(), "center");
  assert.equal(fmt.getVerticalAlignment(), "top");
  assert.equal(fmt.getWrapText(), true);
  assert.deepEqual(range.getNumberFormats(), [["0.00"]]);
});

test("applyFormat: fill: 'none' は塗りをクリアする", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1").getFormat().getFill().setColor("#FFFF00");

  const result = runOp(workbook, { op: "applyFormat", target: "A1", format: { fill: "none" } });

  assert.equal(result.ok, true);
  assert.equal(sheet.getRange("A1").getFormat().getFill().getColor(), "");
});

test("applyFormat: borders: 'outline' は外枠のみ設定し内側は変更しない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  const result = runOp(workbook, { op: "applyFormat", target: "A1:B2", format: { borders: "outline" } });

  assert.equal(result.ok, true);
  const fmt = sheet.getRange("A1:B2").getFormat();
  assert.equal(fmt.getRangeBorder("edgeTop").getStyle(), "continuous");
  assert.equal(fmt.getRangeBorder("edgeLeft").getStyle(), "continuous");
  assert.equal(fmt.getRangeBorder("insideHorizontal").getStyle(), "none");
});

test("applyFormat: borders: 'all' は外枠+内側を設定する", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  const result = runOp(workbook, { op: "applyFormat", target: "A1:B2", format: { borders: "all" } });

  assert.equal(result.ok, true);
  const fmt = sheet.getRange("A1:B2").getFormat();
  assert.equal(fmt.getRangeBorder("edgeTop").getStyle(), "continuous");
  assert.equal(fmt.getRangeBorder("insideHorizontal").getStyle(), "continuous");
  assert.equal(fmt.getRangeBorder("insideVertical").getStyle(), "continuous");
});

test("applyFormat: borders: 'none' は罫線を消す", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B2").getFormat().getRangeBorder("edgeTop").setStyle("continuous");

  const result = runOp(workbook, { op: "applyFormat", target: "A1:B2", format: { borders: "none" } });

  assert.equal(result.ok, true);
  assert.equal(sheet.getRange("A1:B2").getFormat().getRangeBorder("edgeTop").getStyle(), "none");
});

test("applyFormat: dryRun:true のときは適用しない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  const result = runOp(workbook, { op: "applyFormat", target: "A1", format: { bold: true } }, { dryRun: true });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.equal(sheet.getRange("A1").getFormat().getFont().getBold(), false);
});
