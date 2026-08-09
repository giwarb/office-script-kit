// setFormulas のテスト。docs/SPEC.md「B. 書き込み系」参照。
// A1形式の数式を書き込み、計算後の値(先頭数セル分)をエコーバックする。
// モックは数式を評価しないため、エコーバックの検証は「書き込んだ数式が
// 保持され、values の読み戻しが結果に含まれること」に留める
// (tests/README.md 参照)。シート名の自動クオートもここで検証する。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>, options?: Record<string, unknown>): any {
  const main = loadMain();
  const envelope: Record<string, unknown> = { version: "0.1", ops: [Object.assign({ id: "f1" }, op)] };
  if (options) {
    envelope.options = options;
  }
  const response = JSON.parse(main(workbook, JSON.stringify(envelope)));
  return response.results[0];
}

test("setFormulas: target/formulas 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  assert.equal(runOp(workbook, { op: "setFormulas", formulas: [["=1"]] }).error.code, "INVALID_PARAMS");
  assert.equal(runOp(workbook, { op: "setFormulas", target: "A1" }).error.code, "INVALID_PARAMS");
});

test("setFormulas: formulas のセルが文字列でない場合は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "setFormulas", target: "A1", formulas: [[42]] });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("setFormulas: target が左上セルのみの場合、formulas の寸法から範囲を決定して書き込み、数式が保持される", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1").setValues([[10]]);
  sheet.getRange("A2").setValues([[20]]);

  const result = runOp(workbook, { op: "setFormulas", target: "B1", formulas: [["=A1+A2"], ["=A1*2"]] });

  assert.equal(result.ok, true);
  assert.equal(result.data.address, "Sheet1!B1:B2");
  assert.equal(result.data.dryRun, false);
  assert.deepEqual(sheet.getRange("B1:B2").getFormulas(), [["=A1+A2"], ["=A1*2"]]);
});

test("setFormulas: 数式エコーバック(preview)にアドレスと読み戻した値が含まれる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "setFormulas", target: "A1:A2", formulas: [["=1+1"], ["=2+2"]] });

  assert.equal(result.ok, true);
  assert.equal(Array.isArray(result.data.preview), true);
  assert.equal(result.data.preview.length, 2);
  assert.deepEqual(result.data.preview[0], { address: "Sheet1!A1", value: "" });
  assert.deepEqual(result.data.preview[1], { address: "Sheet1!A2", value: "" });
  // モックは数式を評価しないため values は "" のまま。数式自体は保持される。
  assert.deepEqual(workbook.getWorksheet("Sheet1")!.getRange("A1:A2").getFormulas(), [["=1+1"], ["=2+2"]]);
});

test("setFormulas: target が明示範囲かつ formulas 寸法が不一致なら SIZE_MISMATCH", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "setFormulas", target: "A1:A2", formulas: [["=1"]] });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SIZE_MISMATCH");
});

test("setFormulas: dryRun:true のときは書き込まず、preview は空配列", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "setFormulas", target: "A1", formulas: [["=1+1"]] }, { dryRun: true });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.deepEqual(result.data.preview, []);
  assert.deepEqual(workbook.getWorksheet("Sheet1")!.getRange("A1").getFormulas(), [[""]]);
});

test("setFormulas: 結合セルの非アンカー部分を含む範囲への書き込みは MERGED_CELL", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A2").merge();

  const result = runOp(workbook, { op: "setFormulas", target: "A2", formulas: [["=1"]] });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "MERGED_CELL");
  assert.match(result.error.hint, /Sheet1!A1/);
});

test("setFormulas: 空白入りシート名への未クオート参照は自動でシングルクオートが付与される", function () {
  const workbook = new MockWorkbook(["Sheet1", "Sales Data"]);
  const result = runOp(workbook, { op: "setFormulas", target: "A1", formulas: [["=SUM(Sales Data!A1:A10)"]] });

  assert.equal(result.ok, true);
  const stored = workbook.getWorksheet("Sheet1")!.getRange("A1").getFormulas()[0][0];
  assert.equal(stored, "=SUM('Sales Data'!A1:A10)");
});

test("setFormulas: 既にクオート済みのシート名参照はそのまま(二重クオートしない)", function () {
  const workbook = new MockWorkbook(["Sheet1", "Sales Data"]);
  const result = runOp(workbook, { op: "setFormulas", target: "A1", formulas: [["='Sales Data'!A1"]] });

  assert.equal(result.ok, true);
  const stored = workbook.getWorksheet("Sheet1")!.getRange("A1").getFormulas()[0][0];
  assert.equal(stored, "='Sales Data'!A1");
});

test("setFormulas: 空白の無いシート名参照はクオートしない", function () {
  const workbook = new MockWorkbook(["Sheet1", "Sheet2"]);
  const result = runOp(workbook, { op: "setFormulas", target: "A1", formulas: [["=Sheet2!A1"]] });

  assert.equal(result.ok, true);
  const stored = workbook.getWorksheet("Sheet1")!.getRange("A1").getFormulas()[0][0];
  assert.equal(stored, "=Sheet2!A1");
});

test("setFormulas: 空白を含む日本語シート名への未クオート参照も自動でシングルクオートが付与される(T004 レビュー Round 1 [must])", function () {
  const workbook = new MockWorkbook(["Sheet1", "売上 集計"]);
  const result = runOp(workbook, { op: "setFormulas", target: "A1", formulas: [["=SUM(売上 集計!A1:A10)"]] });

  assert.equal(result.ok, true);
  const stored = workbook.getWorksheet("Sheet1")!.getRange("A1").getFormulas()[0][0];
  assert.equal(stored, "=SUM('売上 集計'!A1:A10)");
});

test("setFormulas: 空白の無い日本語シート名参照はクオートしない", function () {
  const workbook = new MockWorkbook(["Sheet1", "在庫一覧"]);
  const result = runOp(workbook, { op: "setFormulas", target: "A1", formulas: [["=在庫一覧!A1"]] });

  assert.equal(result.ok, true);
  const stored = workbook.getWorksheet("Sheet1")!.getRange("A1").getFormulas()[0][0];
  assert.equal(stored, "=在庫一覧!A1");
});

test("setFormulas: 全角スペースを含む日本語シート名も空白として検出しクオートする", function () {
  const workbook = new MockWorkbook(["Sheet1", "売上　集計"]); // 全角スペース(U+3000)
  const result = runOp(workbook, { op: "setFormulas", target: "A1", formulas: [["=売上　集計!A1"]] });

  assert.equal(result.ok, true);
  const stored = workbook.getWorksheet("Sheet1")!.getRange("A1").getFormulas()[0][0];
  assert.equal(stored, "='売上　集計'!A1");
});

test("setFormulas: 文字列リテラル中の '!' はシート参照としてクオートしない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "setFormulas", target: "A1", formulas: [['="Hello world!"']] });

  assert.equal(result.ok, true);
  const stored = workbook.getWorksheet("Sheet1")!.getRange("A1").getFormulas()[0][0];
  assert.equal(stored, '="Hello world!"');
});
