// getWorkbookInfo のテスト。docs/SPEC.md「A. 観察系」参照。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>): any {
  const main = loadMain();
  const payload = JSON.stringify({ version: "0.1", ops: [Object.assign({ id: "r1" }, op)] });
  const response = JSON.parse(main(workbook, payload));
  return response.results[0];
}

test("getWorkbookInfo: シートのみのブックでは usedRange が null、tables/definedNames が空", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "getWorkbookInfo" });

  assert.equal(result.ok, true);
  assert.deepEqual(result.data.sheets, [{ name: "Sheet1", visibility: "Visible", usedRange: null }]);
  assert.deepEqual(result.data.tables, []);
  assert.deepEqual(result.data.definedNames, []);
});

test("getWorkbookInfo: シート一覧(名前・可視性・usedRange寸法)を正しく返す", function () {
  const workbook = new MockWorkbook(["Sheet1", "Hidden"]);
  const sheet1 = workbook.getWorksheet("Sheet1")!;
  sheet1.getRange("A1:C2").setValues([
    ["名前", "点数", "備考"],
    ["太郎", 90, ""],
  ]);
  const hidden = workbook.getWorksheet("Hidden")!;
  hidden.setVisibility("Hidden");

  const result = runOp(workbook, { op: "getWorkbookInfo" });

  assert.equal(result.ok, true);
  assert.deepEqual(result.data.sheets, [
    { name: "Sheet1", visibility: "Visible", usedRange: { address: "Sheet1!A1:C2", rowCount: 2, columnCount: 3 } },
    { name: "Hidden", visibility: "Hidden", usedRange: null },
  ]);
});

test("getWorkbookInfo: テーブル一覧(名前・所属シート・範囲)を返す", function () {
  const workbook = new MockWorkbook(["Sheet1", "Sheet2"]);
  const sheet1 = workbook.getWorksheet("Sheet1")!;
  sheet1.getRange("A1:B2").setValues([
    ["名前", "点数"],
    ["太郎", 90],
  ]);
  const table = sheet1.addTable("A1:B2", true);
  table.setName("Scores");

  const result = runOp(workbook, { op: "getWorkbookInfo" });

  assert.equal(result.ok, true);
  assert.deepEqual(result.data.tables, [{ name: "Scores", sheet: "Sheet1", range: "Sheet1!A1:B2" }]);
});

test("getWorkbookInfo: 定義名一覧(名前+参照式)を返す", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  workbook.addNamedItem("TaxRate", "=0.1");
  workbook.addNamedItem("CompanyName", "=\"Acme\"");

  const result = runOp(workbook, { op: "getWorkbookInfo" });

  assert.equal(result.ok, true);
  assert.deepEqual(result.data.definedNames, [
    { name: "TaxRate", formula: "=0.1" },
    { name: "CompanyName", formula: "=\"Acme\"" },
  ]);
});
