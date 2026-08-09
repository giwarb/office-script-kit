// findCells のテスト。docs/SPEC.md「A. 観察系」参照。
// matchCase(既定 false) / entireCell(既定 false)、ヒット上限100件。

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

test("findCells: sheet / query 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  assert.equal(runOp(workbook, { op: "findCells", query: "x" }).error.code, "INVALID_PARAMS");
  assert.equal(runOp(workbook, { op: "findCells", sheet: "Sheet1" }).error.code, "INVALID_PARAMS");
});

test("findCells: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "findCells", sheet: "NoSuchSheet", query: "x" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("findCells: 既定(部分一致・大文字小文字無視)でヒットしたアドレス一覧を返す", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A3").setValues([["Apple Pie"], ["banana"], ["APPLETON"]]);

  const result = runOp(workbook, { op: "findCells", sheet: "Sheet1", query: "apple" });

  assert.equal(result.ok, true);
  assert.deepEqual(result.data.hits, [
    { address: "Sheet1!A1", value: "Apple Pie" },
    { address: "Sheet1!A3", value: "APPLETON" },
  ]);
  assert.equal(result.data.count, 2);
});

test("findCells: matchCase: true は大文字小文字を区別する", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A2").setValues([["Apple"], ["apple"]]);

  const result = runOp(workbook, { op: "findCells", sheet: "Sheet1", query: "apple", matchCase: true });

  assert.equal(result.ok, true);
  assert.deepEqual(result.data.hits, [{ address: "Sheet1!A2", value: "apple" }]);
});

test("findCells: entireCell: true はセル全体が完全一致するときだけヒットする", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A2").setValues([["apple"], ["apple pie"]]);

  const result = runOp(workbook, { op: "findCells", sheet: "Sheet1", query: "apple", entireCell: true });

  assert.equal(result.ok, true);
  assert.deepEqual(result.data.hits, [{ address: "Sheet1!A1", value: "apple" }]);
});

test("findCells: 数値セルも文字列化して検索対象になる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A2").setValues([[123], ["abc123"]]);

  const result = runOp(workbook, { op: "findCells", sheet: "Sheet1", query: "123" });

  assert.equal(result.ok, true);
  assert.deepEqual(result.data.hits, [
    { address: "Sheet1!A1", value: 123 },
    { address: "Sheet1!A2", value: "abc123" },
  ]);
});

test("findCells: 空シート(usedRangeなし)は空のヒットを返す", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "findCells", sheet: "Sheet1", query: "x" });

  assert.equal(result.ok, true);
  assert.deepEqual(result.data.hits, []);
  assert.equal(result.data.truncated, false);
});

test("findCells: 100件を超えるヒットは上限で打ち切り、truncated: true", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  const values: string[][] = [];
  for (let i = 0; i < 120; i++) {
    values.push(["match"]);
  }
  sheet.getRange("A1:A120").setValues(values);

  const result = runOp(workbook, { op: "findCells", sheet: "Sheet1", query: "match" });

  assert.equal(result.ok, true);
  assert.equal(result.data.count, 100);
  assert.equal(result.data.truncated, true);
});
