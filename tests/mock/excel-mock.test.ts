// tests/mock/excel-mock.ts (MockWorkbook 等) 自体の単体テスト。
// このファイルは tests/ に .test.ts を置くだけでテストが拾われることの
// 実例も兼ねている。

import { test } from "node:test";
import assert from "node:assert/strict";
import { MockWorkbook } from "./excel-mock";

test("addWorksheet / getWorksheet / getWorksheets", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const added = workbook.addWorksheet("Data");

  assert.equal(added.getName(), "Data");
  assert.equal(workbook.getWorksheets().length, 2);
  assert.equal(workbook.getWorksheet("Data") !== undefined, true);
  assert.equal(workbook.getWorksheet("NoSuchSheet"), undefined);
});

test("addWorksheet は重複名でエラーになる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  assert.throws(function () {
    workbook.addWorksheet("Sheet1");
  });
});

test("getActiveWorksheet はデフォルトで先頭シート", function () {
  const workbook = new MockWorkbook(["First", "Second"]);
  assert.equal(workbook.getActiveWorksheet().getName(), "First");

  workbook.setActiveWorksheet("Second");
  assert.equal(workbook.getActiveWorksheet().getName(), "Second");
});

test("getRange: シート名あり/なし/単一セルを解決できる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  const range1 = sheet.getRange("A1:B2");
  assert.equal(range1.getRowCount(), 2);
  assert.equal(range1.getColumnCount(), 2);
  assert.equal(range1.getAddress(), "Sheet1!A1:B2");

  const range2 = sheet.getRange("Sheet1!C3");
  assert.equal(range2.getRowCount(), 1);
  assert.equal(range2.getColumnCount(), 1);
  assert.equal(range2.getAddress(), "Sheet1!C3");
});

test("getRange: 他シート宛のアドレスを渡すとエラーになる", function () {
  const workbook = new MockWorkbook(["Sheet1", "Sheet2"]);
  const sheet1 = workbook.getWorksheet("Sheet1")!;
  assert.throws(function () {
    sheet1.getRange("Sheet2!A1");
  });
});

test("setValues / getValues の往復と未設定セルの既定値", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  const range = sheet.getRange("A1:B2");

  range.setValues([
    ["名前", "点数"],
    ["太郎", 90],
  ]);

  assert.deepEqual(sheet.getRange("A1:B2").getValues(), [
    ["名前", "点数"],
    ["太郎", 90],
  ]);
  // 未設定セルは空文字列
  assert.deepEqual(sheet.getRange("D4").getValues(), [[""]]);
});

test("setValues は寸法が合わないとエラーになる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  const range = sheet.getRange("A1:B2");

  assert.throws(function () {
    range.setValues([["only one row and one col"]]);
  });
});

test("setFormulas は values と独立して保持され、評価はされない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  sheet.getRange("A1").setValues([[10]]);
  sheet.getRange("A2").setValues([[20]]);
  sheet.getRange("A3").setFormulas([["=A1+A2"]]);

  // 数式文字列がそのまま保持される(評価されて 30 になったりはしない)
  assert.deepEqual(sheet.getRange("A3").getFormulas(), [["=A1+A2"]]);
  assert.deepEqual(sheet.getRange("A3").getValues(), [[""]]);

  // 数式を設定していないセルの getFormulas() は値の文字列表現を返す
  assert.deepEqual(sheet.getRange("A1").getFormulas(), [["10"]]);
});

test("getUsedRange: 空シートは undefined、値/数式があれば範囲を返す", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;

  assert.equal(sheet.getUsedRange(), undefined);

  sheet.getRange("B2").setValues([["x"]]);
  sheet.getRange("D5").setFormulas([["=1"]]);

  const used = sheet.getUsedRange()!;
  assert.equal(used.getAddress(), "Sheet1!B2:D5");
});
