// osts/meta-ops.osts(コミット対象のビルド済み Office Scripts)が src/meta-ops.ts と
// 同期していることを検証する。tools\build-osts.ps1 で osts/meta-ops.osts を再生成し
// 忘れたまま src/meta-ops.ts だけをコミットすると、このテストが npm test を失敗させる。

import { test } from "node:test";
import assert from "node:assert/strict";
import * as fs from "node:fs";
import * as path from "node:path";

const SRC_PATH = path.resolve(__dirname, "..", "..", "src", "meta-ops.ts");
const OSTS_PATH = path.resolve(__dirname, "..", "..", "osts", "meta-ops.osts");

interface OstsFile {
  version: string;
  body: string;
  description: string;
  parameterInfo: string;
  apiInfo: string;
}

function readOsts(): OstsFile {
  const raw = fs.readFileSync(OSTS_PATH, "utf8");
  return JSON.parse(raw) as OstsFile;
}

test("osts/meta-ops.osts が存在する", function () {
  assert.equal(fs.existsSync(OSTS_PATH), true, `${OSTS_PATH} が見つかりません。tools\\build-osts.ps1 を実行してください。`);
});

test("osts/meta-ops.osts の body が src/meta-ops.ts の内容と一致する", function () {
  const srcContent = fs.readFileSync(SRC_PATH, "utf8");
  const osts = readOsts();

  assert.equal(
    osts.body,
    srcContent,
    "osts/meta-ops.osts の body が src/meta-ops.ts と一致しません。src/meta-ops.ts を変更したら " +
      "tools\\build-osts.ps1 を再実行して osts/meta-ops.osts を最新化してください。"
  );
});

test("osts/meta-ops.osts の version が実機確定形式(0.2.0)である", function () {
  const osts = readOsts();
  assert.equal(osts.version, "0.2.0");
});

test("osts/meta-ops.osts の parameterInfo が実機確定構造(originalParameterOrder 等)を持つ", function () {
  const osts = readOsts();
  const parameterInfo = JSON.parse(osts.parameterInfo);

  assert.deepEqual(parameterInfo.originalParameterOrder, [{ name: "payload", index: 0 }]);
  assert.deepEqual(parameterInfo.parameterSchema, {
    type: "object",
    required: ["payload"],
    properties: { payload: { type: "string" } },
  });
  assert.deepEqual(parameterInfo.returnSchema, {
    type: "object",
    properties: { result: { type: "string" } },
  });
});

test("osts/meta-ops.osts の apiInfo が実機確定構造(synchronous / variantVersion 2)を持つ", function () {
  const osts = readOsts();
  const apiInfo = JSON.parse(osts.apiInfo);

  assert.deepEqual(apiInfo, { variant: "synchronous", variantVersion: 2 });
});
