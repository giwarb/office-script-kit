// src/meta-ops.ts の骨格(封筒生成・dispatch・エラー処理)に対する煙テスト。
// 個々の op ハンドラの実装は T003 以降で追加され、そのテストも
// tests/ 配下に .test.ts を追加するだけで拾われる。

import { test } from "node:test";
import assert from "node:assert/strict";
import { loadMain } from "./harness";
import { MockWorkbook } from "./mock/excel-mock";

test("ops が空でもレスポンス封筒が返る", function () {
  const main = loadMain();
  const workbook = new MockWorkbook();

  const payload = JSON.stringify({ version: "0.1", ops: [] });
  const responseText = main(workbook, payload);
  const response = JSON.parse(responseText);

  assert.equal(response.version, "0.1");
  assert.deepEqual(response.results, []);
  assert.deepEqual(response.summary, { total: 0, succeeded: 0, failed: 0, skipped: 0 });
});

test("未知の op は UNKNOWN_OP エラーとして返る", function () {
  const main = loadMain();
  const workbook = new MockWorkbook();

  const payload = JSON.stringify({
    version: "0.1",
    ops: [{ id: "r1", op: "notARealOp" }],
  });
  const responseText = main(workbook, payload);
  const response = JSON.parse(responseText);

  assert.equal(response.results.length, 1);
  assert.equal(response.results[0].id, "r1");
  assert.equal(response.results[0].ok, false);
  assert.equal(response.results[0].error.code, "UNKNOWN_OP");
  assert.equal(response.summary.total, 1);
  assert.equal(response.summary.failed, 1);
});

test("不正な JSON payload でもクラッシュせずエラー封筒が返る", function () {
  const main = loadMain();
  const workbook = new MockWorkbook();

  const responseText = main(workbook, "{ this is not valid json");
  const response = JSON.parse(responseText);

  assert.equal(response.version, "0.1");
  assert.equal(response.results.length, 1);
  assert.equal(response.results[0].ok, false);
  assert.equal(response.results[0].error.code, "INVALID_PARAMS");
  assert.equal(response.summary.failed, 1);
});

test("stopOnError のデフォルト(true)で失敗後の op は skipped になる", function () {
  const main = loadMain();
  const workbook = new MockWorkbook();

  const payload = JSON.stringify({
    version: "0.1",
    ops: [
      { id: "a", op: "unknownOp1" },
      { id: "b", op: "unknownOp2" },
    ],
  });
  const responseText = main(workbook, payload);
  const response = JSON.parse(responseText);

  assert.equal(response.results[0].ok, false);
  assert.equal(response.results[1].ok, false);
  assert.equal(response.results[1].skipped, true);
  assert.equal(response.summary.skipped, 1);
  assert.equal(response.summary.failed, 1);
});

test("stopOnError: false なら失敗後も後続 op が実行される", function () {
  const main = loadMain();
  const workbook = new MockWorkbook();

  const payload = JSON.stringify({
    version: "0.1",
    options: { stopOnError: false },
    ops: [
      { id: "a", op: "unknownOp1" },
      { id: "b", op: "unknownOp2" },
    ],
  });
  const responseText = main(workbook, payload);
  const response = JSON.parse(responseText);

  assert.equal(response.results[0].ok, false);
  assert.equal(response.results[1].ok, false);
  assert.equal(response.results[1].skipped, undefined);
  assert.equal(response.summary.skipped, 0);
  assert.equal(response.summary.failed, 2);
});
