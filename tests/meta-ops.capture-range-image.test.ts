// captureRangeImage のテスト。docs/SPEC.md「A. 観察系」参照。
// Range.getImage() による PNG(base64)取得。ローカルのモックは固定文字列を
// 返すだけ(brief.md 指示どおり。実機検証は T006)。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

function runOp(workbook: any, op: Record<string, unknown>): any {
  const main = loadMain();
  const envelope = { version: "0.1", ops: [Object.assign({ id: "img1" }, op)] };
  const response = JSON.parse(main(workbook, JSON.stringify(envelope)));
  return response.results[0];
}

test("captureRangeImage: target 未指定は INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "captureRangeImage" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});

test("captureRangeImage: 存在しないシートは SHEET_NOT_FOUND", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "captureRangeImage", target: "NoSuch!A1:B2" });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "SHEET_NOT_FOUND");
});

test("captureRangeImage: base64文字列を返す(モックは固定文字列)", function () {
  const workbook = new MockWorkbook(["Sheet1"]);

  const result = runOp(workbook, { op: "captureRangeImage", target: "A1:B2" });

  assert.equal(result.ok, true);
  assert.equal(result.data.address, "Sheet1!A1:B2");
  assert.equal(typeof result.data.image, "string");
  assert.ok(result.data.image.length > 0);
  assert.equal(result.data.maxSize, null);
});

test("captureRangeImage: maxSize を指定するとエコーバックされる", function () {
  const workbook = new MockWorkbook(["Sheet1"]);

  const result = runOp(workbook, { op: "captureRangeImage", target: "A1", maxSize: 800 });

  assert.equal(result.ok, true);
  assert.equal(result.data.maxSize, 800);
});

test("captureRangeImage: maxSize が不正な値なら INVALID_PARAMS", function () {
  const workbook = new MockWorkbook(["Sheet1"]);
  const result = runOp(workbook, { op: "captureRangeImage", target: "A1", maxSize: -1 });

  assert.equal(result.ok, false);
  assert.equal(result.error.code, "INVALID_PARAMS");
});
