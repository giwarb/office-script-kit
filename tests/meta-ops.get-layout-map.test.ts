// getLayoutMap のテスト。docs/SPEC.md「A. 観察系」参照。
// 「視覚構造の構造化表現」であり、結合セル・塗り・罫線の領域境界、
// 非表示行・列、極端な列幅、テキスト配置方向を「領域単位」で要約する
// (セル単位の羅列にしない、というのが本命令の核心)。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>): any {
  const main = loadMain();
  const envelope = { version: "0.1", ops: [Object.assign({ id: "lm1" }, op)] };
  const response = JSON.parse(main(workbook, JSON.stringify(envelope)));
  return response.results[0];
}

test("getLayoutMap: sheet 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "getLayoutMap" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("getLayoutMap: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "getLayoutMap", sheet: "NoSuch" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("getLayoutMap: 不正な range は INVALID_RANGE", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "getLayoutMap", sheet: "Sheet1", range: "not-a-range" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_RANGE");
});

test("getLayoutMap: データの無いシートは空の結果を返す(エラーにしない)", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "getLayoutMap", sheet: "Sheet1" });

  assert.equal(result.ok, true);
  assert.deepEqual(result.data.mergedAreas, []);
  assert.deepEqual(result.data.fillRegions, []);
  assert.equal(result.data.truncated, false);
});

test("getLayoutMap: 結合・塗り・罫線・非表示行列・列幅・テキスト方向を領域単位で要約する", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:D5").setValues([
    [1, 2, 3, 4],
    [5, 6, 7, 8],
    [9, 10, 11, 12],
    [13, 14, 15, 16],
    [17, 18, 19, 20],
  ]);

  // 結合セル: B2:C3
  sheet.getRange("B2:C3").merge();
  // 塗り: A1:B1 を黄色で塗る(横方向のランが1領域にまとまるはず)
  sheet.getRange("A1:B1").getFormat().getFill().setColor("#FFFF00");
  // 罫線: D1:D2 の上辺に罫線(縦方向に連続するランが1領域にまとまるはず)
  sheet.getRange("D1").getFormat().getRangeBorder("edgeTop").setStyle("continuous");
  sheet.getRange("D2").getFormat().getRangeBorder("edgeTop").setStyle("continuous");
  // 非表示行4、非表示列C
  sheet.getRange("A4").getEntireRow().setRowHidden(true);
  sheet.getRange("C1").getEntireColumn().setColumnHidden(true);
  // 極端に狭い列幅(A列だけ既定値の半分未満)
  sheet.getRange("A1").getFormat().setColumnWidth(20);
  // テキストの回転
  sheet.getRange("D5").getFormat().setTextOrientation(90);

  const result = runOp(workbook, { op: "getLayoutMap", sheet: "Sheet1", range: "A1:D5" });

  assert.equal(result.ok, true);
  const data = result.data;

  assert.equal(data.sheet, "Sheet1");
  assert.equal(data.range, "Sheet1!A1:D5");
  assert.equal(data.truncated, false);
  assert.equal(data.scannedRows, 5);
  assert.equal(data.scannedColumns, 4);
  assert.equal(data.scannedCells, 20);

  // 結合セル領域: アンカー+寸法(セル単位の羅列ではない)
  assert.equal(data.mergedAreas.length, 1);
  assert.equal(data.mergedAreas[0].address, "Sheet1!B2:C3");
  assert.equal(data.mergedAreas[0].anchorAddress, "Sheet1!B2");
  assert.equal(data.mergedAreas[0].rowCount, 2);
  assert.equal(data.mergedAreas[0].columnCount, 2);

  // 塗り領域: A1・B1 という2セルの羅列ではなく、1つの矩形領域として要約される
  assert.equal(data.fillRegions.length, 1);
  assert.equal(data.fillRegions[0].address, "Sheet1!A1:B1");
  assert.equal(data.fillRegions[0].color, "#FFFF00");

  // 罫線領域: D1・D2 という2セルの羅列ではなく、1つの矩形領域として要約される
  assert.equal(data.borderedRegions.length, 1);
  assert.equal(data.borderedRegions[0].address, "Sheet1!D1:D2");

  // 非表示行・列: 行番号・列文字の範囲として要約される
  assert.deepEqual(data.hiddenRows, [{ from: 4, to: 4 }]);
  assert.deepEqual(data.hiddenColumns, [{ from: "C", to: "C" }]);

  // 列幅: 最頻値(mode)と、そこから外れる列だけを報告する
  assert.equal(data.columnWidths.mode, 64);
  assert.deepEqual(data.columnWidths.extreme, [{ column: "A", width: 20 }]);

  // テキスト配置方向: 回転しているセルのみ報告する
  assert.deepEqual(data.textOrientations, [{ address: "Sheet1!D5", orientation: 90 }]);
});

test("getLayoutMap: 走査上限を超える範囲は truncated:true になる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B1").setValues([[1, 2]]);

  // 26列 x 25行 = 650 セルは MAX_LAYOUT_SCAN_CELLS(400)を超える。
  const result = runOp(workbook, { op: "getLayoutMap", sheet: "Sheet1", range: "A1:Z25" });

  assert.equal(result.ok, true);
  assert.equal(result.data.truncated, true);
  assert.ok(result.data.scannedCells <= 400);
});
