// addCellComment のテスト。docs/SPEC.md「F. メタ」参照。
// target(単一セル) + text でセルコメントを追加する。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>): any {
  const main = loadMain();
  const payload = JSON.stringify({ version: "0.1", ops: [Object.assign({ id: "ac1" }, op)] });
  const response = JSON.parse(main(workbook, payload));
  return response.results[0];
}

test("addCellComment: target/text 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  assert.equal(runOp(workbook, { op: "addCellComment", text: "仮定値" }).error.code, "INVALID_PARAMS");
  assert.equal(runOp(workbook, { op: "addCellComment", target: "A1" }).error.code, "INVALID_PARAMS");
});

test("addCellComment: 単一セルにコメントを追加する", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, {
    op: "addCellComment",
    target: "Sheet1!B2",
    text: "税率10%を仮定(2026年8月時点の一般税率)",
  });

  assert.equal(result.ok, true);
  assert.equal(result.data.address, "Sheet1!B2");
  assert.equal(result.data.text, "税率10%を仮定(2026年8月時点の一般税率)");

  const sheet = workbook.getWorksheet("Sheet1")! as any;
  assert.equal(sheet._getCommentText(1, 1), "税率10%を仮定(2026年8月時点の一般税率)");
});

test("addCellComment: target が複数セルの場合は INVALID_RANGE", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "addCellComment", target: "A1:B2", text: "だめ" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_RANGE");
});

test("addCellComment: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "addCellComment", target: "NoSuchSheet!A1", text: "x" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});
