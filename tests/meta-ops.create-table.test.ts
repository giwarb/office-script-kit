// createTable のテスト。docs/SPEC.md「C. 構造系」参照。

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

test("createTable: target 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "createTable" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("createTable: hasHeaders 既定値 true でテーブルを作成する", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B2").setValues([
    ["名前", "点数"],
    ["太郎", 90],
  ]);

  const result = runOp(workbook, { op: "createTable", target: "Sheet1!A1:B2" });

  assert.equal(result.ok, true);
  assert.equal(result.data.target, "Sheet1!A1:B2");
  assert.equal(result.data.hasHeaders, true);
  assert.equal(result.data.dryRun, false);
  assert.ok(result.data.name);
  assert.equal(sheet.getTables().length, 1);
});

test("createTable: name を指定するとテーブル名になる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B2").setValues([
    ["名前", "点数"],
    ["太郎", 90],
  ]);

  const result = runOp(workbook, { op: "createTable", target: "Sheet1!A1:B2", name: "Scores" });

  assert.equal(result.ok, true);
  assert.equal(result.data.name, "Scores");
  assert.equal(sheet.getTable("Scores")?.getName(), "Scores");
});

test("createTable: hasHeaders: false を指定できる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B1").setValues([["太郎", 90]]);

  const result = runOp(workbook, { op: "createTable", target: "Sheet1!A1:B1", hasHeaders: false });

  assert.equal(result.ok, true);
  assert.equal(result.data.hasHeaders, false);
});

test("createTable: name が既存テーブルと重複する場合は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B2").setValues([
    ["名前", "点数"],
    ["太郎", 90],
  ]);
  sheet.addTable("A1:B2", true).setName("Scores");

  const result = runOp(workbook, { op: "createTable", target: "Sheet1!A4:B5", name: "Scores" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("createTable: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "createTable", target: "NoSuchSheet!A1:B2" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("createTable: dryRun:true のときは作成しない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B2").setValues([
    ["名前", "点数"],
    ["太郎", 90],
  ]);

  const result = runOp(workbook, { op: "createTable", target: "Sheet1!A1:B2" }, { dryRun: true });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.equal(sheet.getTables().length, 0);
});
