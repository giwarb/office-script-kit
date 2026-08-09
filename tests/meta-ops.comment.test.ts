// comment のテスト。docs/SPEC.md「F. メタ」参照。
// no-op(実行ログ用)。text をそのまま結果に返し、ブックには一切影響しない。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>): any {
  const main = loadMain();
  const payload = JSON.stringify({ version: "0.1", ops: [Object.assign({ id: "cm1" }, op)] });
  const response = JSON.parse(main(workbook, payload));
  return response.results[0];
}

test("comment: text 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "comment" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("comment: text をそのまま結果に返す(no-op)", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "comment", text: "ここから第2バッチ: 集計列を追加" });

  assert.equal(result.ok, true);
  assert.deepEqual(result.data, { text: "ここから第2バッチ: 集計列を追加" });
  // ブックには一切影響しない。
  assert.equal(workbook.getWorksheet("Sheet1")!.getUsedRange(), undefined);
});
