// sortRange のテスト。docs/SPEC.md「E. 集計・応用」参照。
//
// keys[].column は「対象範囲内の1-based列番号」(insertRows/insertColumns の
// at 等と同じ流儀。設計判断の詳細は report.md 参照)。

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

test("sortRange: 単一キーの昇順ソートで値・数式が行単位で移動する", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B3").setValues([
    ["太郎", 30],
    ["花子", 10],
    ["次郎", 20],
  ]);
  sheet.getRange("C1:C3").setFormulas([["=B1*2"], ["=B2*2"], ["=B3*2"]]);

  const result = runOp(workbook, {
    op: "sortRange",
    target: "Sheet1!A1:B3",
    keys: [{ column: 2, ascending: true }],
  });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, false);
  assert.deepEqual(result.data.keys, [{ column: 2, ascending: true }]);
  assert.deepEqual(sheet.getRange("A1:B3").getValues(), [
    ["花子", 10],
    ["次郎", 20],
    ["太郎", 30],
  ]);
  // C列(ソート対象外)は連動して動かない(target が A1:B3 のみのため)。
  assert.deepEqual(sheet.getRange("C1:C3").getFormulas(), [["=B1*2"], ["=B2*2"], ["=B3*2"]]);
});

test("sortRange: ascending:false で降順ソートできる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B3").setValues([
    ["太郎", 30],
    ["花子", 10],
    ["次郎", 20],
  ]);

  const result = runOp(workbook, {
    op: "sortRange",
    target: "Sheet1!A1:B3",
    keys: [{ column: 2, ascending: false }],
  });

  assert.equal(result.ok, true);
  assert.deepEqual(sheet.getRange("A1:B3").getValues(), [
    ["太郎", 30],
    ["次郎", 20],
    ["花子", 10],
  ]);
});

test("sortRange: 複数キーで最初のキーが同値のときに次のキーで比較する", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B4").setValues([
    ["A", 2],
    ["A", 1],
    ["B", 1],
    ["A", 3],
  ]);

  const result = runOp(workbook, {
    op: "sortRange",
    target: "Sheet1!A1:B4",
    keys: [
      { column: 1, ascending: true },
      { column: 2, ascending: true },
    ],
  });

  assert.equal(result.ok, true);
  assert.deepEqual(sheet.getRange("A1:B4").getValues(), [
    ["A", 1],
    ["A", 2],
    ["A", 3],
    ["B", 1],
  ]);
});

test("sortRange: 値のソートは数式文字列も一緒に移動する(setFormulas したセルのみ)", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A2").setValues([[2], [1]]);
  sheet.getRange("B1:B2").setFormulas([["=A1+1"], ["=A2+1"]]);

  const result = runOp(workbook, {
    op: "sortRange",
    target: "Sheet1!A1:B2",
    keys: [{ column: 1, ascending: true }],
  });

  assert.equal(result.ok, true);
  assert.deepEqual(sheet.getRange("A1:A2").getValues(), [[1], [2]]);
  // 元々 A1 行にあった数式 "=A1+1" が、値 2 と一緒に新しい2行目に移動する。
  assert.deepEqual(sheet.getRange("B1:B2").getFormulas(), [["=A2+1"], ["=A1+1"]]);
});

test("sortRange: 空文字列(ブランク)は昇順・降順を問わず常に末尾になる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A3").setValues([[2], [""], [1]]);

  const resultAsc = runOp(workbook, {
    op: "sortRange",
    target: "Sheet1!A1:A3",
    keys: [{ column: 1, ascending: true }],
  });
  assert.equal(resultAsc.ok, true);
  assert.deepEqual(sheet.getRange("A1:A3").getValues(), [[1], [2], [""]]);

  const workbook2 = new MockWorkbook(["Sheet1"]);
  const sheet2 = workbook2.getWorksheet("Sheet1")!;
  sheet2.getRange("A1:A3").setValues([[2], [""], [1]]);
  const resultDesc = runOp(workbook2, {
    op: "sortRange",
    target: "Sheet1!A1:A3",
    keys: [{ column: 1, ascending: false }],
  });
  assert.equal(resultDesc.ok, true);
  assert.deepEqual(sheet2.getRange("A1:A3").getValues(), [[2], [1], [""]]);
});

test("sortRange: dryRun:true のときはソートしない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A2").setValues([[2], [1]]);

  const result = runOp(
    workbook,
    { op: "sortRange", target: "Sheet1!A1:A2", keys: [{ column: 1, ascending: true }] },
    { dryRun: true }
  );

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.deepEqual(sheet.getRange("A1:A2").getValues(), [[2], [1]]);
});

test("sortRange: target 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "sortRange", keys: [{ column: 1, ascending: true }] });
  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("sortRange: keys 未指定(空配列含む)は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result1 = runOp(workbook, { op: "sortRange", target: "Sheet1!A1:B2" });
  assert.equal(result1.ok, false);
  assert.equal(result1.error.code, "INVALID_PARAMS");

  const result2 = runOp(workbook, { op: "sortRange", target: "Sheet1!A1:B2", keys: [] });
  assert.equal(result2.ok, false);
  assert.equal(result2.error.code, "INVALID_PARAMS");
});

test("sortRange: keys[].column が対象範囲の列数を超えると INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B2").setValues([
    ["a", 1],
    ["b", 2],
  ]);

  const result = runOp(workbook, {
    op: "sortRange",
    target: "Sheet1!A1:B2",
    keys: [{ column: 3, ascending: true }],
  });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("sortRange: keys[].column が0以下または非整数は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, {
    op: "sortRange",
    target: "Sheet1!A1:B2",
    keys: [{ column: 0, ascending: true }],
  });
  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("sortRange: keys[].ascending 未指定・型不正は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, {
    op: "sortRange",
    target: "Sheet1!A1:B2",
    keys: [{ column: 1 }],
  });
  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("sortRange: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, {
    op: "sortRange",
    target: "NoSuchSheet!A1:B2",
    keys: [{ column: 1, ascending: true }],
  });
  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("sortRange: 不正なレンジアドレスは INVALID_RANGE", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, {
    op: "sortRange",
    target: "Sheet1!!!",
    keys: [{ column: 1, ascending: true }],
  });
  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_RANGE");
});
