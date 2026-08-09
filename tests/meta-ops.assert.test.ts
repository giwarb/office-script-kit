// assert のテスト。docs/SPEC.md「F. メタ」参照。
// condition.type: sheetExists/tableExists/rangeNotEmpty/headerEquals。
// 失敗は ASSERT_FAILED(stopOnError により後続 skip されることも確認する)。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>): any {
  const main = loadMain();
  const payload = JSON.stringify({ version: "0.1", ops: [Object.assign({ id: "as1" }, op)] });
  const response = JSON.parse(main(workbook, payload));
  return response.results[0];
}

test("assert: condition 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "assert" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("assert: condition.type が未対応の値は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "assert", condition: { type: "notARealType" } });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("assert: sheetExists は存在すれば成功、無ければ ASSERT_FAILED", function () {
  const workbook = new MockWorkbook(["Sheet1"]);

  const ok = runOp(workbook, { op: "assert", condition: { type: "sheetExists", sheet: "Sheet1" } });
  assert.equal(ok.ok, true);
  assert.equal(ok.data.passed, true);
  assert.equal(ok.data.conditionType, "sheetExists");

  const ng = runOp(workbook, { op: "assert", condition: { type: "sheetExists", sheet: "NoSuchSheet" } });
  assert.equal(ng.ok, false);
  assert.equal(ng.error.code, "ASSERT_FAILED");
});

test("assert: tableExists は存在すれば成功、無ければ ASSERT_FAILED", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A2").setValues([["名前"], ["太郎"]]);
  sheet.addTable("A1:A2", true).setName("Scores");

  const ok = runOp(workbook, { op: "assert", condition: { type: "tableExists", table: "Scores" } });
  assert.equal(ok.ok, true);

  const ng = runOp(workbook, { op: "assert", condition: { type: "tableExists", table: "NoSuchTable" } });
  assert.equal(ng.ok, false);
  assert.equal(ng.error.code, "ASSERT_FAILED");
});

test("assert: rangeNotEmpty はデータがあれば成功、空なら ASSERT_FAILED", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1").setValues([["x"]]);

  const ok = runOp(workbook, { op: "assert", condition: { type: "rangeNotEmpty", target: "A1" } });
  assert.equal(ok.ok, true);

  const ng = runOp(workbook, { op: "assert", condition: { type: "rangeNotEmpty", target: "D4" } });
  assert.equal(ng.ok, false);
  assert.equal(ng.error.code, "ASSERT_FAILED");
});

test("assert: headerEquals は先頭行が期待どおりなら成功、違えば ASSERT_FAILED", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B1").setValues([["名前", "点数"]]);

  const ok = runOp(workbook, {
    op: "assert",
    condition: { type: "headerEquals", target: "A1:B1", headers: ["名前", "点数"] },
  });
  assert.equal(ok.ok, true);

  const ng = runOp(workbook, {
    op: "assert",
    condition: { type: "headerEquals", target: "A1:B1", headers: ["Name", "Score"] },
  });
  assert.equal(ng.ok, false);
  assert.equal(ng.error.code, "ASSERT_FAILED");
});

test("assert: 失敗時は stopOnError(既定 true)により後続 op が skip される", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const main = loadMain();
  const payload = JSON.stringify({
    version: "0.1",
    ops: [
      { id: "as1", op: "assert", condition: { type: "sheetExists", sheet: "NoSuchSheet" } },
      { id: "w1", op: "comment", text: "後続" },
    ],
  });
  const response = JSON.parse(main(workbook, payload));

  assert.equal(response.results[0].ok, false);
  assert.equal(response.results[0].error.code, "ASSERT_FAILED");
  assert.equal(response.results[1].skipped, true);
});
