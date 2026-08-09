// fillFormulaColumn のテスト。docs/SPEC.md「B. 書き込み系」参照。
// sheet + headerName + formula(+ table?)。formula は先頭データ行基準で
// 行方向に自動展開し、結果に先頭3行の計算値をエコーバックする。
// モックは数式を評価しないため、行オフセット後の数式文字列そのものが
// 期待どおりかを検証する(tests/README.md 参照)。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>, options?: Record<string, unknown>): any {
  const main = loadMain();
  const envelope: Record<string, unknown> = { version: "0.1", ops: [Object.assign({ id: "c1" }, op)] };
  if (options) {
    envelope.options = options;
  }
  const response = JSON.parse(main(workbook, JSON.stringify(envelope)));
  return response.results[0];
}

function buildSheet(): MockWorkbook {
  const workbook = new MockWorkbook(["Data"]);
  const sheet = workbook.getWorksheet("Data")!;
  sheet.getRange("A1:C4").setValues([
    ["名前", "単価", "数量"],
    ["A商品", 100, 2],
    ["B商品", 200, 3],
    ["C商品", 300, 4],
  ]);
  return workbook;
}

test("fillFormulaColumn: sheet/headerName/formula 未指定は INVALID_PARAMS", function () {
  const workbook = buildSheet();
  assert.equal(
    runOp(workbook, { op: "fillFormulaColumn", headerName: "小計", formula: "=B2*C2" }).error.code,
    "INVALID_PARAMS"
  );
  assert.equal(
    runOp(workbook, { op: "fillFormulaColumn", sheet: "Data", formula: "=B2*C2" }).error.code,
    "INVALID_PARAMS"
  );
  assert.equal(
    runOp(workbook, { op: "fillFormulaColumn", sheet: "Data", headerName: "小計" }).error.code,
    "INVALID_PARAMS"
  );
});

test("fillFormulaColumn: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = buildSheet();
  const result = runOp(workbook, { op: "fillFormulaColumn", sheet: "NoSuch", headerName: "単価", formula: "=1" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("fillFormulaColumn: 存在しない headerName は INVALID_PARAMS", function () {
  const workbook = buildSheet();
  const result = runOp(workbook, { op: "fillFormulaColumn", sheet: "Data", headerName: "存在しない列", formula: "=1" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("fillFormulaColumn: sheet 指定時、headerName の列にデータ行数ぶんの数式を行方向に展開する", function () {
  const workbook = buildSheet();
  const result = runOp(workbook, { op: "fillFormulaColumn", sheet: "Data", headerName: "数量", formula: "=B2*C2" });

  assert.equal(result.ok, true);
  assert.equal(result.data.sheet, "Data");
  assert.equal(result.data.headerName, "数量");
  assert.equal(result.data.column, "C");
  assert.equal(result.data.address, "Data!C2:C4");
  assert.equal(result.data.rowCount, 3);
  assert.equal(result.data.dryRun, false);

  const sheet = workbook.getWorksheet("Data")!;
  assert.deepEqual(sheet.getRange("C2:C4").getFormulas(), [["=B2*C2"], ["=B3*C3"], ["=B4*C4"]]);
});

test("fillFormulaColumn: 結果の preview は先頭3行ぶん(アドレス+読み戻した値)", function () {
  const workbook = buildSheet();
  const sheet = workbook.getWorksheet("Data")!;
  sheet.getRange("D1").setValues([["備考"]]);
  // 4行のデータを用意して、先頭3行だけがエコーバックされることを確認する。
  sheet.getRange("A5:C5").setValues([["D商品", 400, 5]]);

  const result = runOp(workbook, { op: "fillFormulaColumn", sheet: "Data", headerName: "数量", formula: "=B2*C2" });

  assert.equal(result.ok, true);
  assert.equal(result.data.rowCount, 4);
  assert.equal(result.data.preview.length, 3);
  assert.deepEqual(
    result.data.preview.map(function (p: any) { return p.address; }),
    ["Data!C2", "Data!C3", "Data!C4"]
  );
});

test("fillFormulaColumn: 絶対行参照($行)はオフセットされない", function () {
  const workbook = buildSheet();
  const result = runOp(workbook, { op: "fillFormulaColumn", sheet: "Data", headerName: "数量", formula: "=B2*C$1" });

  assert.equal(result.ok, true);
  const sheet = workbook.getWorksheet("Data")!;
  assert.deepEqual(sheet.getRange("C2:C4").getFormulas(), [["=B2*C$1"], ["=B3*C$1"], ["=B4*C$1"]]);
});

test("fillFormulaColumn: dryRun:true のときは書き込まず、preview は空配列", function () {
  const workbook = buildSheet();
  const result = runOp(
    workbook,
    { op: "fillFormulaColumn", sheet: "Data", headerName: "数量", formula: "=B2*C2" },
    { dryRun: true }
  );

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.deepEqual(result.data.preview, []);
  const sheet = workbook.getWorksheet("Data")!;
  assert.deepEqual(sheet.getRange("C2:C4").getFormulas(), [["2"], ["3"], ["4"]]);
});

test("fillFormulaColumn: table を指定すると、テーブル内の headerName 列にだけ展開する", function () {
  const workbook = buildSheet();
  const sheet = workbook.getWorksheet("Data")!;
  const table = sheet.addTable("A1:C4", true);
  table.setName("Products");

  const result = runOp(workbook, {
    op: "fillFormulaColumn",
    sheet: "Data",
    table: "Products",
    headerName: "数量",
    formula: "=B2*C2",
  });

  assert.equal(result.ok, true);
  assert.equal(result.data.table, "Products");
  assert.equal(result.data.address, "Data!C2:C4");
  assert.deepEqual(sheet.getRange("C2:C4").getFormulas(), [["=B2*C2"], ["=B3*C3"], ["=B4*C4"]]);
});

test("fillFormulaColumn: table にデータ行が無い場合は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Data"]);
  const sheet = workbook.getWorksheet("Data")!;
  sheet.getRange("A1:C1").setValues([["名前", "単価", "数量"]]);
  const table = sheet.addTable("A1:C1", true);
  table.setName("Empty");

  const result = runOp(workbook, {
    op: "fillFormulaColumn",
    sheet: "Data",
    table: "Empty",
    headerName: "数量",
    formula: "=B2*C2",
  });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("fillFormulaColumn: 存在しないテーブルは TABLE_NOT_FOUND", function () {
  const workbook = buildSheet();
  const result = runOp(workbook, {
    op: "fillFormulaColumn",
    sheet: "Data",
    table: "NoSuchTable",
    headerName: "数量",
    formula: "=B2*C2",
  });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "TABLE_NOT_FOUND");
});
