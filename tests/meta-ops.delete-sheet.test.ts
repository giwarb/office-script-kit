// deleteSheet のテスト。docs/SPEC.md「C. 構造系」参照。
// 破壊的操作のため confirm: true が必須(無ければ CONFIRM_REQUIRED)。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>, options?: Record<string, unknown>): any {
  const main = loadMain();
  const envelope: Record<string, unknown> = { version: "0.1", ops: [Object.assign({ id: "d1" }, op)] };
  if (options) {
    envelope.options = options;
  }
  const response = JSON.parse(main(workbook, JSON.stringify(envelope)));
  return response.results[0];
}

test("deleteSheet: sheet 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1", "Sheet2"]);
  const result = runOp(workbook, { op: "deleteSheet", confirm: true });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("deleteSheet: confirm 未指定・false は CONFIRM_REQUIRED", function () {
  const workbook = new MockWorkbook(["Sheet1", "Sheet2"]);
  assert.equal(runOp(workbook, { op: "deleteSheet", sheet: "Sheet2" }).error.code, "CONFIRM_REQUIRED");
  assert.equal(runOp(workbook, { op: "deleteSheet", sheet: "Sheet2", confirm: false }).error.code, "CONFIRM_REQUIRED");
});

test("deleteSheet: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "deleteSheet", sheet: "NoSuch", confirm: true });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("deleteSheet: confirm: true で削除する", function () {
  const workbook = new MockWorkbook(["Sheet1", "Sheet2"]);

  const result = runOp(workbook, { op: "deleteSheet", sheet: "Sheet2", confirm: true });

  assert.equal(result.ok, true);
  assert.equal(result.data.sheet, "Sheet2");
  assert.equal(result.data.dryRun, false);
  assert.equal(workbook.getWorksheet("Sheet2"), undefined);
});

test("deleteSheet: アクティブシートを削除すると別のシートにアクティブが切り替わる", function () {
  const workbook = new MockWorkbook(["Sheet1", "Sheet2"]);
  workbook.setActiveWorksheet("Sheet1");

  const result = runOp(workbook, { op: "deleteSheet", sheet: "Sheet1", confirm: true });

  assert.equal(result.ok, true);
  assert.equal(workbook.getActiveWorksheet().getName(), "Sheet2");
});

test("deleteSheet: dryRun:true のときは confirm 未指定でもプレビューできる(レビュー Round 1 [should] 対応)", function () {
  const workbook = new MockWorkbook(["Sheet1", "Sheet2"]);

  const result = runOp(workbook, { op: "deleteSheet", sheet: "Sheet2" }, { dryRun: true });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.ok(workbook.getWorksheet("Sheet2"));
});

test("deleteSheet: dryRun:true のときは削除しない", function () {
  const workbook = new MockWorkbook(["Sheet1", "Sheet2"]);

  const result = runOp(workbook, { op: "deleteSheet", sheet: "Sheet2", confirm: true }, { dryRun: true });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.ok(workbook.getWorksheet("Sheet2"));
});
