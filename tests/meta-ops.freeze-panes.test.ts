// freezePanes のテスト。docs/SPEC.md「D. 整形系」参照。
// rows/columns の少なくとも一方が必須。両方指定時は freezeAt 相当で同時固定する。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>, options?: Record<string, unknown>): any {
  const main = loadMain();
  const envelope: Record<string, unknown> = { version: "0.1", ops: [Object.assign({ id: "fp1" }, op)] };
  if (options) {
    envelope.options = options;
  }
  const response = JSON.parse(main(workbook, JSON.stringify(envelope)));
  return response.results[0];
}

test("freezePanes: sheet 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "freezePanes", rows: 1 });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("freezePanes: rows/columns どちらも未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "freezePanes", sheet: "Sheet1" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("freezePanes: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "freezePanes", sheet: "NoSuch", rows: 1 });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("freezePanes: rows のみ指定すると先頭行のみ固定される", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  const result = runOp(workbook, { op: "freezePanes", sheet: "Sheet1", rows: 1 });

  assert.equal(result.ok, true);
  assert.equal(result.data.rows, 1);
  assert.equal(result.data.columns, null);
  assert.equal(result.data.dryRun, false);
  const location = sheet.getFreezePanes().getLocation();
  assert.equal(location?.getAddress(), "Sheet1!A1");
});

test("freezePanes: columns のみ指定すると先頭列のみ固定される", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  const result = runOp(workbook, { op: "freezePanes", sheet: "Sheet1", columns: 2 });

  assert.equal(result.ok, true);
  assert.equal(result.data.rows, null);
  assert.equal(result.data.columns, 2);
  const location = sheet.getFreezePanes().getLocation();
  assert.equal(location?.getAddress(), "Sheet1!A1:B1");
});

test("freezePanes: rows/columns 両方指定すると同時に固定される", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  const result = runOp(workbook, { op: "freezePanes", sheet: "Sheet1", rows: 1, columns: 2 });

  assert.equal(result.ok, true);
  const location = sheet.getFreezePanes().getLocation();
  assert.equal(location?.getAddress(), "Sheet1!A1:B1");
});

test("freezePanes: rows: 0 は固定解除として扱われる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getFreezePanes().freezeRows(3);

  const result = runOp(workbook, { op: "freezePanes", sheet: "Sheet1", rows: 0 });

  assert.equal(result.ok, true);
  assert.equal(sheet.getFreezePanes().getLocation(), undefined);
});

test("freezePanes: dryRun:true のときは適用しない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  const result = runOp(workbook, { op: "freezePanes", sheet: "Sheet1", rows: 1 }, { dryRun: true });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.equal(sheet.getFreezePanes().getLocation(), undefined);
});
