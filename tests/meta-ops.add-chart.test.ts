// addChart のテスト。docs/SPEC.md「E. 集計・応用」参照。
//
// chartType の "line"/"bar"/"pie"/"scatter" は独自語彙であり、CHART_TYPE_MAP
// (src/meta-ops.ts)で実在の ExcelScript.ChartType に変換する。"bar" は
// 横棒の "barClustered" ではなく、一般的な「bar chart」の語感(縦棒)に
// 合わせて "columnClustered" に対応させている(report.md 参照)。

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

function makeData(workbook: any) {
  const sheet = workbook.getWorksheet("Sheet1")!;
  sheet.getRange("A1:B3").setValues([
    ["月", "売上"],
    ["1月", 100],
    ["2月", 150],
  ]);
  return sheet;
}

test("addChart: line チャートを作成する(実在の chartType 'line' に対応)", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = makeData(workbook);

  const result = runOp(workbook, { op: "addChart", sheet: "Sheet1", sourceRange: "A1:B3", chartType: "line" });

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, false);
  assert.equal(result.data.chartType, "line");
  assert.equal(result.data.sourceRange, "Sheet1!A1:B3");
  assert.ok(result.data.name);
  const charts = sheet.getCharts();
  assert.equal(charts.length, 1);
  assert.equal((charts[0] as any).getChartType(), "line");
  assert.equal((charts[0] as any)._getSourceRangeAddress(), "Sheet1!A1:B3");
});

test("addChart: bar は 'columnClustered' に、scatter は 'xyscatter' に、pie は 'pie' にマップされる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = makeData(workbook);

  runOp(workbook, { op: "addChart", sheet: "Sheet1", sourceRange: "A1:B3", chartType: "bar" });
  runOp(workbook, { op: "addChart", sheet: "Sheet1", sourceRange: "A1:B3", chartType: "scatter" });
  runOp(workbook, { op: "addChart", sheet: "Sheet1", sourceRange: "A1:B3", chartType: "pie" });

  const charts = sheet.getCharts() as any[];
  assert.equal(charts.length, 3);
  assert.equal(charts[0].getChartType(), "columnClustered");
  assert.equal(charts[1].getChartType(), "xyscatter");
  assert.equal(charts[2].getChartType(), "pie");
});

test("addChart: title を指定するとグラフタイトルが設定・表示される", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = makeData(workbook);

  const result = runOp(workbook, {
    op: "addChart",
    sheet: "Sheet1",
    sourceRange: "A1:B3",
    chartType: "line",
    title: "月次売上",
  });

  assert.equal(result.ok, true);
  assert.equal(result.data.title, "月次売上");
  const chart = sheet.getCharts()[0] as any;
  assert.equal(chart.getTitle().getText(), "月次売上");
  assert.equal(chart.getTitle().getVisible(), true);
});

test("addChart: position を指定すると配置先セルが設定される", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = makeData(workbook);

  const result = runOp(workbook, {
    op: "addChart",
    sheet: "Sheet1",
    sourceRange: "A1:B3",
    chartType: "line",
    position: "D1",
  });

  assert.equal(result.ok, true);
  assert.equal(result.data.position, "D1");
  const chart = sheet.getCharts()[0] as any;
  assert.equal(chart._getPositionAddress(), "Sheet1!D1");
});

test("addChart: title/position 省略時はタイトル非表示・配置は既定のまま", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = makeData(workbook);

  const result = runOp(workbook, { op: "addChart", sheet: "Sheet1", sourceRange: "A1:B3", chartType: "line" });

  assert.equal(result.ok, true);
  assert.equal(result.data.title, null);
  assert.equal(result.data.position, null);
  const chart = sheet.getCharts()[0] as any;
  assert.equal(chart.getTitle().getVisible(), false);
  assert.equal(chart._getPositionAddress(), null);
});

test("addChart: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, {
    op: "addChart",
    sheet: "NoSuchSheet",
    sourceRange: "A1:B3",
    chartType: "line",
  });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("addChart: 不正な sourceRange は INVALID_RANGE", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  makeData(workbook);

  const result = runOp(workbook, {
    op: "addChart",
    sheet: "Sheet1",
    sourceRange: "!!!",
    chartType: "line",
  });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_RANGE");
});

test("addChart: 不正な position は INVALID_RANGE", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  makeData(workbook);

  const result = runOp(workbook, {
    op: "addChart",
    sheet: "Sheet1",
    sourceRange: "A1:B3",
    chartType: "line",
    position: "!!!",
  });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_RANGE");
});

test("addChart: 未対応の chartType は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  makeData(workbook);

  const result = runOp(workbook, {
    op: "addChart",
    sheet: "Sheet1",
    sourceRange: "A1:B3",
    chartType: "donut",
  });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("addChart: dryRun:true のときは作成しない", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const sheet = makeData(workbook);

  const result = runOp(
    workbook,
    { op: "addChart", sheet: "Sheet1", sourceRange: "A1:B3", chartType: "line", title: "月次売上" },
    { dryRun: true }
  );

  assert.equal(result.ok, true);
  assert.equal(result.data.dryRun, true);
  assert.equal(result.data.name, null);
  assert.equal(result.data.title, "月次売上");
  assert.equal(sheet.getCharts().length, 0);
});
