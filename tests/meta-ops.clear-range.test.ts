// clearRange のテスト。docs/SPEC.md「B. 書き込み系」参照。
// 破壊的操作のため what("contents"|"formats"|"all") を必須にしている
// (SPEC の表で他の任意パラメータと異なり "?" が付いていないため、既定値には
// 倒さない実装判断。report.md に記録)。dryRun 時は対象範囲だけを返す。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>, options?: Record<string, unknown>): any {
  const main = loadMain();
  const envelope: Record<string, unknown> = { version: "0.1", ops: [Object.assign({ id: "cl1" }, op)] };
  if (options) {
    envelope.options = options;
  }
  const response = JSON.parse(main(workbook, JSON.stringify(envelope)));
  return response.results[0];
}

test("clearRange: target 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "clearRange", what: "all" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("clearRange: what 未指定・不正値は INVALID_PARAMS(既定値に倒さない)", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  assert.equal(runOp(workbook, { op: "clearRange", target: "A1" }).error.code, "INVALID_PARAMS");
  assert.equal(runOp(workbook, { op: "clearRange", target: "A1", what: "everything" }).error.code, "INVALID_PARAMS");
});

test("clearRange: what: contents は値のみクリアし、書式は残す", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1").setValues([[42]]);
  sheet.getRange("A1").getFormat().getFont().setColor("#0070C0");

  const result = runOp(workbook, { op: "clearRange", target: "A1", what: "contents" });

  assert.equal(result.ok, true);
  assert.equal(result.data.address, "Sheet1!A1");
  assert.equal(result.data.what, "contents");
  assert.equal(result.data.dryRun, false);
  assert.deepEqual(sheet.getRange("A1").getValues(), [[""]]);
  assert.equal(sheet.getRange("A1").getFormat().getFont().getColor(), "#0070C0");
});

test("clearRange: what: formats は書式のみクリアし、値は残す", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1").setValues([[42]]);
  sheet.getRange("A1").getFormat().getFont().setColor("#0070C0");

  const result = runOp(workbook, { op: "clearRange", target: "A1", what: "formats" });

  assert.equal(result.ok, true);
  assert.deepEqual(sheet.getRange("A1").getValues(), [[42]]);
  assert.equal(sheet.getRange("A1").getFormat().getFont().getColor(), "");
});

test("clearRange: what: all は値・書式の両方をクリアする", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1").setValues([[42]]);
  sheet.getRange("A1").getFormat().getFont().setColor("#0070C0");

  const result = runOp(workbook, { op: "clearRange", target: "A1", what: "all" });

  assert.equal(result.ok, true);
  assert.deepEqual(sheet.getRange("A1").getValues(), [[""]]);
  assert.equal(sheet.getRange("A1").getFormat().getFont().getColor(), "");
});

test("clearRange: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "clearRange", target: "NoSuchSheet!A1", what: "all" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("clearRange: dryRun:true のときはクリアせず、対象範囲だけを返す", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1").setValues([[42]]);

  const result = runOp(workbook, { op: "clearRange", target: "A1", what: "all" }, { dryRun: true });

  assert.equal(result.ok, true);
  assert.equal(result.data.address, "Sheet1!A1");
  assert.equal(result.data.dryRun, true);
  assert.deepEqual(sheet.getRange("A1").getValues(), [[42]]);
});
