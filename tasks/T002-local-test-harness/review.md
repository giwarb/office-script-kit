# T002: レビュー記録

<!-- reviewer がラウンドごとに追記する。最新ラウンドが最終判定 -->

## Round 1 (2026-08-10)

- 判定: OK

### 指摘(重要度順)

1. [should] `tests/README.md` の「実行方法」節(16-19行目)が実際の挙動と食い違っている。「2. `node --test dist/tests` で `dist/tests/**/*.test.js` を実行する」と書かれているが、`package.json` の `scripts.test` は実際には `node --test "dist/tests/**/*.test.js"` を実行しており、`node --test dist/tests`(ディレクトリ直接指定)は report.md の「未解決・申し送り」節で報告されている通り Node v22.13 で `MODULE_NOT_FOUND` になり動かない。README の文言をそのまま試すと混乱するので、実際のコマンド(グロブ指定)に合わせて修正することを推奨する。
2. [nit] `tests/mock/excel-mock.ts` の `MockWorkbook`(307-360行目)は `activeSheetName` をシート名の文字列で保持しているが、`MockWorksheet.setName()` でアクティブシートの名前を変更すると `activeSheetName` が追従せず、以後 `getActiveWorksheet()` が「アクティブシート '...' が見つかりません」で例外を投げる状態になる(330行目)。現時点では `renameSheet` 系の op も対応するテストも無く実害はないが、T003 以降で `renameSheet` を実装する際に踏みやすい罠なので、コメントか README の「未実装・既知の制約」に一言残しておくと親切。ブロッカーではない。

### 確認したこと

- brief.md / report.md / CLAUDE.md / docs/SPEC.md(封筒仕様・インタプリタ骨格・既知の制約)を読み、成果物一覧(`package.json` / `tsconfig.json` / `types/excelscript.d.ts` / `types/node-shims.d.ts` / `tests/mock/excel-mock.ts` / `tests/mock/excel-mock.test.ts` / `tests/harness.ts` / `src/meta-ops.ts` / `tests/meta-ops.smoke.test.ts` / `tests/README.md`)を全文読んでコードレビューした。
- `npm install`(実行時は既に `node_modules` があったため `up to date, audited 2 packages`)→ `npm test` を実行。`tsc -p tsconfig.json` の型チェックが成功し、`node --test "dist/tests/**/*.test.js"` で 14 件全テストが `ok`、`# fail 0`。プロセスの終了コードも `0`(`echo $?` で確認)。
- `dist/` の出力構成(`dist/src/meta-ops.js`, `dist/tests/harness.js`, `dist/tests/meta-ops.smoke.test.js`, `dist/tests/mock/excel-mock.js`, `dist/tests/mock/excel-mock.test.js`)を確認し、`tsconfig.json` の `include`(`src/**/*.ts` `tests/**/*.ts` `types/**/*.d.ts`)通りに `tests/` 配下の `.test.ts` が自動的にビルド・実行対象へ含まれる構造になっていることを確認した。
- `tests/harness.ts` の `SRC_PATH` 解決(`path.resolve(__dirname, "..", "..", "src", "meta-ops.ts")`)は、ビルド後 `dist/tests/harness.js` から実行される際に `dist/tests/../../src/meta-ops.ts` = リポジトリ直下の `src/meta-ops.ts` を指すことをコードから確認(コンパイル済み JS ではなく元の TypeScript ソースを毎回読み直す設計で、意図通り)。
- `src/meta-ops.ts` に `import`/`export` が存在しないこと、`ExcelScript` API と JS 組み込み機能のみを使っていることを目視確認。docs/SPEC.md の「インタプリタ骨格」との対応(JSON パース → dispatch ループ → results/summary 生成、`stopOnError` 既定 true)も整合していることを確認した。
- `package.json` の `devDependencies` が `typescript` のみであること、`tsconfig.json` が `types: []` で `@types/node` に依存していないこと、代わりに `types/node-shims.d.ts` で必要な Node API(`node:fs` の `readFileSync`、`node:path` の `join`/`resolve`、`node:test`、`node:assert/strict`、`__dirname`)を最小限 ambient 宣言していることを確認した。
- `git status` と各ファイルの mtime を確認し、`docs/TESTING.md` や `tools/` 配下(T001 が並行作業中の領域)を T002 が触っていないことを確認した(`tools/*.ps1` は 04:57-04:59、`docs/TESTING.md`・`docs/M365-SETUP.md` は 05:02 更新で、T002 の成果物である `src/`・`tests/`・`types/` の 04:53-04:58 とは別のタイミング)。
- `tests/mock/excel-mock.ts` の A1 アドレス解決(単一セル/範囲/シート名あり・なし/逆順範囲/空白入りシート名)、`setValues`/`setFormulas` の寸法チェック、`getUsedRange` の未設定時 `undefined` 挙動、数式が値と独立ストレージで評価されないことをコードとテスト(`tests/mock/excel-mock.test.ts` 9件)の両方で確認した。
- 完了条件との照合: (1) `npm install` → `npm test` が型チェック込みで全件成功 — 満たす。(2) `src/meta-ops.ts` が単一ファイル・import/export なし・ExcelScript API のみでローカル実行可能 — 満たす。(3) `tests/` に `.test.ts` を置くだけでテストが追加できる構造 — 満たす(tsconfig の `include` とグロブ実行の組み合わせで自動的に拾われる)。

### 再レビュー時の観点

再レビューは不要(OK)。ただし将来 [should] 1. を直す場合は README の記載コマンドと `package.json` の `scripts.test` が一致していることだけ確認すれば十分。
