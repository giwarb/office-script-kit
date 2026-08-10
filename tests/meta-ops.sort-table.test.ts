// sortTable のテスト。docs/SPEC.md「E. 集計・応用」参照。
//
// keys[].column は「テーブルのヘッダ名」(fillFormulaColumn の headerName と
// 同じ流儀。設計判断の詳細は report.md 参照)。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>, options?: Record<string, unknown>): any {
  const main = loadMain();
  const envelope: Record<string, unknown> = { version: "0.1", ops: [Object.assign({ id: "t1" }, op)] };
  if (options) {
    envelope.options = options;
  }
  const response = JSON.parse(main(workbook, JSON.stringify(envelope)));
  return response.results[0];
}

function makeTable(workbook: any) {
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B4").setValues([
    ["名前", "点数"],
    ["太郎", 30],
    ["花子", 10],
    ["次郎", 20],
  ]);
  sheet.addTable("A1:B4", true).setName("Scores");
  return sheet;
}

test("sortTable: ヘッダ名を指定して昇順ソートできる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = makeTable(workbook);

  const result = runOp(workbook, {
    op: "sortTable",
    table: "Scores",
    keys: [{ column: "点数", ascending: true }],
  });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, false);
  assert.deepEqual(result.data.keys, [{ column: "点数", ascending: true }]);
  // ヘッダ行(1行目)はソート対象外のまま。
  assert.deepEqual(sheet.getRange("A1:B4").getValues(), [
    ["名前", "点数"],
    ["花子", 10],
    ["次郎", 20],
    ["太郎", 30],
  ]);
});

test("sortTable: ascending:false で降順ソートできる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = makeTable(workbook);

  const result = runOp(workbook, {
    op: "sortTable",
    table: "Scores",
    keys: [{ column: "点数", ascending: false }],
  });

  assert.equal(result.ok, true);
  assert.deepEqual(sheet.getRange("B2:B4").getValues(), [[30], [20], [10]]);
});

test("sortTable: 存在しないテーブルは TABLE_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  makeTable(workbook);

  const result = runOp(workbook, {
    op: "sortTable",
    table: "NoSuchTable",
    keys: [{ column: "点数", ascending: true }],
  });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "TABLE_NOT_FOUND");
});

test("sortTable: 存在しないヘッダ名は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  makeTable(workbook);

  const result = runOp(workbook, {
    op: "sortTable",
    table: "Scores",
    keys: [{ column: "存在しない列", ascending: true }],
  });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("sortTable: ヘッダを持たないテーブルは INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B2").setValues([
    ["太郎", 30],
    ["花子", 10],
  ]);
  sheet.addTable("A1:B2", false).setName("NoHeader");

  const result = runOp(workbook, {
    op: "sortTable",
    table: "NoHeader",
    keys: [{ column: "点数", ascending: true }],
  });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("sortTable: keys[].column が文字列でない場合は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  makeTable(workbook);

  const result = runOp(workbook, {
    op: "sortTable",
    table: "Scores",
    keys: [{ column: 2, ascending: true }],
  });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("sortTable: dryRun:true のときはソートしない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = makeTable(workbook);

  const result = runOp(
    workbook,
    { op: "sortTable", table: "Scores", keys: [{ column: "点数", ascending: true }] },
    { dryRun: true }
  );

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.deepEqual(sheet.getRange("B2:B4").getValues(), [[30], [10], [20]]);
});
