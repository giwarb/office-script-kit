// src/meta-ops.ts を読み込んでテストから呼び出せる関数にするハーネス。
//
// src/meta-ops.ts は Office Scripts の制約(単一ファイル・import/export
// なし)を満たすグローバルスクリプトであり、Node から `require` すること
// はできない。そこでここでは:
//
//   1. ソースをテキストとして読み込む
//   2. typescript パッケージの transpileModule API で型注釈を取り除いた
//      JS に変換する(型チェックはしない。型チェックは `npm test` の
//      ビルドステップ側(tsc)が担当する)
//   3. `new Function(...)` でその JS を実行し、中で定義された `main` を
//      取り出す
//
// という方式でロードする。src 側に export を書かせないための回避策。

import * as fs from "node:fs";
import * as path from "node:path";
import * as ts from "typescript";

export type MainFunction = (workbook: ExcelScript.Workbook, payload: string) => string;

const SRC_PATH = path.resolve(__dirname, "..", "..", "src", "meta-ops.ts");

/**
 * src/meta-ops.ts を毎回読み込み・transpile して main() を返す。
 * (テストごとに呼び出す想定。キャッシュはしない — 実装変更を都度反映するため)
 */
export function loadMain(): MainFunction {
  const source = fs.readFileSync(SRC_PATH, "utf8");

  const transpiled = ts.transpileModule(source, {
    compilerOptions: {
      module: ts.ModuleKind.CommonJS,
      target: ts.ScriptTarget.ES2020,
    },
    reportDiagnostics: true,
  });

  const errorDiagnostics = (transpiled.diagnostics || []).filter(function (d) {
    return d.category === ts.DiagnosticCategory.Error;
  });
  if (errorDiagnostics.length > 0) {
    const messages = errorDiagnostics
      .map(function (d) {
        return ts.flattenDiagnosticMessageText(d.messageText, "\n");
      })
      .join("\n");
    throw new Error("src/meta-ops.ts の transpile でエラーが発生しました:\n" + messages);
  }

  // src/meta-ops.ts に import/export が無い限り outputText はそのまま
  // 実行可能な JS になる。`exports` はモジュール系の出力が万一混じった
  // 場合の保険として渡しておく。
  const factory = new Function(
    "exports",
    transpiled.outputText + "\n;return typeof main === 'function' ? main : undefined;"
  );
  const mainFn = factory({});

  if (typeof mainFn !== "function") {
    throw new Error(
      "src/meta-ops.ts から main 関数を取り出せませんでした。" +
        "`function main(workbook: ExcelScript.Workbook, payload: string): string { ... }` が定義されているか確認してください。"
    );
  }
  return mainFn as MainFunction;
}
