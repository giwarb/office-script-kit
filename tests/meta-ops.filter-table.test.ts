// filterTable のテスト。docs/SPEC.md「E. 集計・応用」参照。
//
// criteria は「values配列」または「{operator, value}」を受け付ける。
// {operator, value} は実在の FilterOperator(and/or)にはマップできないため、
// 本プロジェクト独自の演算子語彙(FILTER_OPERATORS)を criterion 文字列に
// 変換して Filter.applyCustomFilter() に渡す設計(report.md 参照)。
//
// モックは実際に行を絞り込む(該当しない行を非表示にする)ため、
// Range.getRowHidden() で検証できる。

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

function rowHidden(sheet: any, row: number): boolean {
  return sheet.getRange("A" + row + ":B" + row).getRowHidden();
}

test("filterTable: values配列で一致しない行が非表示になる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = makeTable(workbook);

  const result = runOp(workbook, { op: "filterTable", table: "Scores", column: "名前", criteria: ["太郎", "次郎"] });

  assert.equal(result.ok, true);
  assert.equal(result.data.mode, "values");
  assert.equal(result.data.dryRun, false);
  assert.equal(rowHidden(sheet, 2), false); // 太郎
  assert.equal(rowHidden(sheet, 3), true); // 花子(該当しない)
  assert.equal(rowHidden(sheet, 4), false); // 次郎
});

test("filterTable: {operator: greaterThan} で数値比較フィルタができる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = makeTable(workbook);

  const result = runOp(workbook, {
    op: "filterTable",
    table: "Scores",
    column: "点数",
    criteria: { operator: "greaterThan", value: 15 },
  });

  assert.equal(result.ok, true);
  assert.equal(result.data.mode, "custom");
  assert.deepEqual(result.data.criteria, { criterion: ">15" });
  assert.equal(rowHidden(sheet, 2), false); // 30
  assert.equal(rowHidden(sheet, 3), true); // 10
  assert.equal(rowHidden(sheet, 4), false); // 20
});

test("filterTable: {operator: lessThanOrEqual} で数値比較フィルタができる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = makeTable(workbook);

  const result = runOp(workbook, {
    op: "filterTable",
    table: "Scores",
    column: "点数",
    criteria: { operator: "lessThanOrEqual", value: 20 },
  });

  assert.equal(result.ok, true);
  assert.equal(rowHidden(sheet, 2), true); // 30
  assert.equal(rowHidden(sheet, 3), false); // 10
  assert.equal(rowHidden(sheet, 4), false); // 20
});

test("filterTable: {operator: contains} でワイルドカード部分一致フィルタができる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = makeTable(workbook);

  const result = runOp(workbook, {
    op: "filterTable",
    table: "Scores",
    column: "名前",
    criteria: { operator: "contains", value: "郎" },
  });

  assert.equal(result.ok, true);
  assert.equal(rowHidden(sheet, 2), false); // 太郎
  assert.equal(rowHidden(sheet, 3), true); // 花子
  assert.equal(rowHidden(sheet, 4), false); // 次郎
});

test("filterTable: {operator: equals} で完全一致フィルタができる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = makeTable(workbook);

  const result = runOp(workbook, {
    op: "filterTable",
    table: "Scores",
    column: "名前",
    criteria: { operator: "equals", value: "花子" },
  });

  assert.equal(result.ok, true);
  assert.equal(rowHidden(sheet, 2), true);
  assert.equal(rowHidden(sheet, 3), false);
  assert.equal(rowHidden(sheet, 4), true);
});

// T006 レビュー Round 1 [must] の再現ケース: value に "*"/"?" を含む場合、
// エスケープしないと Excel のワイルドカードとして誤解釈され、
// equals のはずが実質「ワイルドカード一致」になってしまう不具合の固定テスト。
function makeWildcardTable(workbook: any) {
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A3").setValues([
    ["名前"],
    ["A*B"], // リテラルの "*" を含む値(ユーザーが本来意図する完全一致対象)
    ["AxyzB"], // 無関係な値("*" をワイルドカードとして解釈すると誤って一致してしまう
  ]);
  sheet.addTable("A1:A3", true).setName("Wild");
  return sheet;
}

function wildRowHidden(sheet: any, row: number): boolean {
  return sheet.getRange("A" + row).getRowHidden();
}

test("filterTable: {operator: equals} は value 中の '*' をリテラルとして扱う(ワイルドカードとして誤解釈しない)", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = makeWildcardTable(workbook);

  const result = runOp(workbook, {
    op: "filterTable",
    table: "Wild",
    column: "名前",
    criteria: { operator: "equals", value: "A*B" },
  });

  assert.equal(result.ok, true);
  assert.equal(wildRowHidden(sheet, 2), false); // "A*B" 自体は一致(表示)
  assert.equal(wildRowHidden(sheet, 3), true); // "AxyzB" は一致しない(非表示)
});

test("filterTable: {operator: notEquals} も value 中の '*'/'?' をリテラルとして扱う", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A3").setValues([["名前"], ["A?B"], ["AxB"]]);
  sheet.addTable("A1:A3", true).setName("Wild2");

  const result = runOp(workbook, {
    op: "filterTable",
    table: "Wild2",
    column: "名前",
    criteria: { operator: "notEquals", value: "A?B" },
  });

  assert.equal(result.ok, true);
  assert.equal(sheet.getRange("A2").getRowHidden(), true); // "A?B" は不一致条件に該当しないので非表示
  assert.equal(sheet.getRange("A3").getRowHidden(), false); // "AxB" は不一致なので表示
});

test("filterTable: {operator: contains} は value 中の '*'/'?' をリテラルとして部分一致させる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A3").setValues([["名前"], ["xxxA*Bxxx"], ["xxxAxyzBxxx"]]);
  sheet.addTable("A1:A3", true).setName("Wild3");

  const result = runOp(workbook, {
    op: "filterTable",
    table: "Wild3",
    column: "名前",
    criteria: { operator: "contains", value: "A*B" },
  });

  assert.equal(result.ok, true);
  assert.equal(sheet.getRange("A2").getRowHidden(), false); // リテラル "A*B" を含む
  assert.equal(sheet.getRange("A3").getRowHidden(), true); // "A*B" という部分文字列は含まない
});

test("filterTable: {operator: beginsWith}/{operator: endsWith} も value 中の '*' をリテラルとして扱う", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A3").setValues([["名前"], ["A*Bxxx"], ["AxyzBxxx"]]);
  sheet.addTable("A1:A3", true).setName("Wild4");

  const beginsResult = runOp(workbook, {
    op: "filterTable",
    table: "Wild4",
    column: "名前",
    criteria: { operator: "beginsWith", value: "A*B" },
  });
  assert.equal(beginsResult.ok, true);
  assert.equal(sheet.getRange("A2").getRowHidden(), false); // "A*B" で始まる(リテラル)
  assert.equal(sheet.getRange("A3").getRowHidden(), true); // "A*B" では始まらない

  const workbook2 = new MockWorkbook(["Sheet1"]);
  const sheet2 = workbook2.getWorksheet("Sheet1")!;
  sheet2.getRange("A1:A3").setValues([["名前"], ["xxxA*B"], ["xxxAxyzB"]]);
  sheet2.addTable("A1:A3", true).setName("Wild5");
  const endsResult = runOp(workbook2, {
    op: "filterTable",
    table: "Wild5",
    column: "名前",
    criteria: { operator: "endsWith", value: "A*B" },
  });
  assert.equal(endsResult.ok, true);
  assert.equal(sheet2.getRange("A2").getRowHidden(), false); // "A*B" で終わる(リテラル)
  assert.equal(sheet2.getRange("A3").getRowHidden(), true); // "A*B" では終わらない
});

test("filterTable: value に '~'(エスケープ文字自身)を含んでも正しくリテラル一致する", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:A3").setValues([["名前"], ["A~B"], ["AxB"]]);
  sheet.addTable("A1:A3", true).setName("Wild6");

  const result = runOp(workbook, {
    op: "filterTable",
    table: "Wild6",
    column: "名前",
    criteria: { operator: "equals", value: "A~B" },
  });

  assert.equal(result.ok, true);
  assert.equal(sheet.getRange("A2").getRowHidden(), false);
  assert.equal(sheet.getRange("A3").getRowHidden(), true);
});

test("filterTable: {operator: greaterThan} は数値比較のまま影響を受けない(副作用確認)", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = makeTable(workbook);

  const result = runOp(workbook, {
    op: "filterTable",
    table: "Scores",
    column: "点数",
    criteria: { operator: "greaterThan", value: 15 },
  });

  assert.equal(result.ok, true);
  assert.deepEqual(result.data.criteria, { criterion: ">15" });
  assert.equal(rowHidden(sheet, 2), false); // 30
  assert.equal(rowHidden(sheet, 3), true); // 10
  assert.equal(rowHidden(sheet, 4), false); // 20
});

test("filterTable: 存在しないテーブルは TABLE_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  makeTable(workbook);

  const result = runOp(workbook, { op: "filterTable", table: "NoSuchTable", column: "名前", criteria: ["太郎"] });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "TABLE_NOT_FOUND");
});

test("filterTable: 存在しない列名は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  makeTable(workbook);

  const result = runOp(workbook, { op: "filterTable", table: "Scores", column: "存在しない列", criteria: ["太郎"] });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("filterTable: 対応外の operator は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  makeTable(workbook);

  const result = runOp(workbook, {
    op: "filterTable",
    table: "Scores",
    column: "点数",
    criteria: { operator: "between", value: 10 },
  });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("filterTable: criteria 未指定・不正な形は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  makeTable(workbook);

  const result1 = runOp(workbook, { op: "filterTable", table: "Scores", column: "点数" });
  assert.equal(result1.ok, false);
  assert.equal(result1.error.code, "INVALID_PARAMS");

  const result2 = runOp(workbook, { op: "filterTable", table: "Scores", column: "点数", criteria: [] });
  assert.equal(result2.ok, false);
  assert.equal(result2.error.code, "INVALID_PARAMS");

  const result3 = runOp(workbook, { op: "filterTable", table: "Scores", column: "点数", criteria: "30" });
  assert.equal(result3.ok, false);
  assert.equal(result3.error.code, "INVALID_PARAMS");
});

test("filterTable: dryRun:true のときは行を非表示にしない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = makeTable(workbook);

  const result = runOp(
    workbook,
    { op: "filterTable", table: "Scores", column: "名前", criteria: ["太郎"] },
    { dryRun: true }
  );

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.equal(rowHidden(sheet, 2), false);
  assert.equal(rowHidden(sheet, 3), false);
  assert.equal(rowHidden(sheet, 4), false);
});
