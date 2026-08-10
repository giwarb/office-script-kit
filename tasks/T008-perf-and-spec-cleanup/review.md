# T008: レビュー記録

<!-- reviewer がラウンドごとに追記する。最新ラウンドが最終判定 -->

## Round 1 (2026-08-11)

- 判定: OK

### 指摘(重要度順)

なし。

### 確認したこと

1. **`detectInputCells` 分岐が既定で `getCell` 走査を一切実行しないこと**
   - `src/meta-ops.ts` の `getSheetSchema`: `detectInputCells = optionalBoolean(op, "detectInputCells", false)` で既定 `false`。空シート分岐・通常分岐の両方で `if (detectInputCells) { ... }` の内側でのみ `used.getCell(...)` を呼ぶ構造になっており、既定パスに `getCell` 呼び出しは一切現れない。`inputCells` フィールドも `SheetSchema.inputCells?` として任意化され、既定では未設定(結果オブジェクトに追加されない)。
   - `optionalBoolean` ヘルパー(既存の `optionalEnum` と同型)は `undefined` → デフォルト、真偽値以外 → `INVALID_PARAMS` を返す妥当な実装。
   - `tests/meta-ops.get-sheet-schema.test.ts:117-144` で `MockRange.prototype.getCell` を差し替えて呼び出し回数をカウントし、既定では `getCellCalls === 0` であることをコード面でも直接検証している(推測ではなく実測)。あわせて `"inputCells" in result.data` が `false` であることも確認。`detectInputCells: true` 時の動作(青文字/黄色塗り検出、300件上限+truncated、空シート時の `inputCells` 含有)も既存テストの期待値更新+新規2件で固定されている。
   - `npm test` を実行し、`tests/meta-ops.get-sheet-schema.test.ts` の全10件(既存8件更新+新規2件)を含む全299件(既存プロジェクト294件+並行タスクT010分5件)が PASS、失敗0件であることを確認した(T010 分の増分はレビュー対象外・T008 の変更とは無関係)。

2. **docs/SPEC.md の変更が brief の指示範囲に収まり実装と一致するか**
   - `git diff docs/SPEC.md` で差分を全行確認。変更は (a) A群表の `getSheetSchema` 行(`detectInputCells`? 追加、既定 false・省略の説明)、(b) 「既知の制約」への3項目追記(エイリアシング制約/`getMergedAreas()` 512件上限/書式走査コスト構造とオプトイン化の理由)、(c) 「バージョニングと拡張の指針」v0.2候補への1行追記(`filterTable` between、`clearRange` hyperlinks、`getLayoutMap` 罫線4辺判定)のみ。他の命令カタログ行(A群の他行、B群以降)への変更はなし。brief.md の指示(1)(2)と完全に一致。
   - 記述内容も実装(`detectInputCells?: boolean`、既定 false で `inputCells` 省略、300件上限据え置き)と整合している。

3. **`tools/itest.ps1` シナリオ2/2bの分割とアサーションの妥当性**
   - シナリオ2(`detectInputCells: true`)は従来どおりの `truncated`/`scannedCells`/`totalDataCells`/`rowCount` アサーションを維持。シナリオ2bは既定呼び出しで `inputCells` フィールドが `data` に存在しないこと(`PSObject.Properties.Name` から判定、実装の「フィールド省略」仕様と一致)と `rowCount` が従来どおり返ることを確認しており、実装のコントラクトと整合。
   - 「既定は true 版の70%未満の所要時間」というアサーションは、report記載の実測値(36,302ms→6,033ms、約16.6%)に対して十分なマージンを持つ閾値であり、ネットワーク揺らぎがあっても偽陽性/偽陰性を起こしにくい妥当な設計。
   - UTF-8 BOM 付きで保存されていることをバイト列で確認済み(`EF BB BF`)。PowerShell 5.1 非互換の構文(三項演算子・null合体演算子等)は目視で確認されなかった。

4. **docs/TESTING.md の記録が実測と整合するか**
   - 「実機検証の申し送り事項への結論」表に T008 対応の追記があり、既定パスの高速化についてitest.ps1 シナリオ2の実測確認に委ねる形で記載されている。report.md 記載の実測値(36,302ms / 6,033ms、約1/6)と表内の記述に矛盾はない。
   - シナリオ数(5→6回)、アサーション数(91→95)の更新も report の記載(3回目実行で95アサーション全PASS)と整合。
   - 「運用上の注意」項目7(SPOセッションロック残骸による遅延仮説)は「単発観測に基づく仮説」「確証はないが」と明記されており、断定的な記述になっていないことを確認した。

5. **範囲外ファイルの不変更確認**: SKILL.md / osts/ / tools/deploy-osts.ps1 / tools/build-osts.ps1 / docs/M365-SETUP.md / tests/osts-sync.test.ts は brief.md 「制約・注意」どおり T008 の diff に含まれていない(T010 の並行作業による変更であり、T008 のレビュー対象外として扱った)。

6. 本ラウンドでは実テナントでの `tools\itest.ps1` 再実行は行っていない(コーディネーター指示によりスキップ。report.md 記載の3回目実行で95アサーション全PASS・終了コード0を実装報告として採用した)。

### 再レビュー時の観点

該当なし(本ラウンドで OK)。
