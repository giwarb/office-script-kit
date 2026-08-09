# T005: 構造系 + 整形系 + レイアウト観察の TDD 実装

- 関連タスク: T003(観察系)、T004(書き込み系 + メタ。いずれもコミット済み)

## 目的

docs/SPEC.md の C 群(構造系)・D 群(整形系)と、観察系の残り 2 命令(`getLayoutMap` / `captureRangeImage`)を実装し、v0.1 の命令カタログを E 群(集計・応用)を残すのみにする。

## やること

1. **構造系命令**(docs/SPEC.md「C. 構造系」)
   - `addSheet`(`name`, `position?`。既存同名は `SHEET_EXISTS`)/ `renameSheet`(`sheet`, `newName`)
   - `deleteSheet`(`confirm: true` 必須。なければ `CONFIRM_REQUIRED`)
   - `createTable`(`target` ヘッダ含む範囲, `name?`, `hasHeaders` 既定 true)
   - `insertRows` / `insertColumns`(`sheet`, `at`, `count`)
   - `deleteRows` / `deleteColumns`(`sheet`, `at`, `count`, `confirm: true` 必須)
2. **整形系命令**(docs/SPEC.md「D. 整形系」)
   - `applyFormat`(`target`, `format` オブジェクト: numberFormat / bold / italic / fontSize / fontColor / fill / hAlign / vAlign / wrap / borders("all"|"outline"|"none"))
   - `autofitColumns`(`sheet`, `columns?`)/ `setColumnWidth`(`sheet`, `columns`, `width`)
   - `freezePanes`(`sheet`, `rows?`, `columns?`)
   - `conditionalFormat`(`target`, `preset`("colorScale"|"dataBar"|"cellValue"), `rule?`。プリセット限定)
3. **レイアウト観察**(docs/SPEC.md「A. 観察系」の残り)
   - `getLayoutMap`(`sheet`, `range?`): 結合セル領域一覧(アンカー+寸法)、塗り/罫線の領域境界、非表示行・列、極端な列幅(方眼紙検出)、テキスト配置方向。**トークン効率の良い構造化表現**にすること(セル単位の羅列ではなく領域単位の要約)
   - `captureRangeImage`(`target`, `maxSize?`): `Range.getImage()` による PNG(base64)。ローカルではモックが固定文字列を返す形でよい(実機検証は T006)
4. **横断原則の適用**: 破壊的操作(deleteSheet / deleteRows / deleteColumns)は dryRun 対応 + confirm 必須。構造系・整形系の書き込みも dryRun で「何をするはずだったか」を返す
5. **モック・型定義の拡張**: **追加する全メンバは公式リファレンス(OfficeDev/office-scripts-docs-reference の YAML を curl で直接取得)で実在確認してから宣言する(T003 の教訓)**。特に注意が必要な API: シート挿入位置(`addWorksheet` + `setPosition`?)、行列の挿入/削除(`Range.insert`/`delete` + shift 方向)、罫線(`RangeBorder`)、フリーズペイン(`WorksheetFreezePanes`)、条件付き書式(`ConditionalFormat` 系)、`Range.getImage()`、行列の非表示(`getRowHidden`/`getColumnHidden` 等)、autofit(`RangeFormat.autofitColumns`)。バルク取得手段が無い情報(列幅等)は getSheetSchema の書式走査と同様の「上限付き走査 + truncated」パターンで
6. **テスト**: 各命令の正常系 + 異常系(SHEET_EXISTS / CONFIRM_REQUIRED / INVALID_RANGE / INVALID_PARAMS / dryRun)。getLayoutMap は「結合・非表示・列幅・塗り境界が領域単位で要約される」ことを固定するテスト

## 対象・入力

- 読む: CLAUDE.md、docs/SPEC.md(A/C/D 群・原則 10 の観察エスカレーションパス)、tests/README.md、tasks/T004-write-and-meta-ops/report.md(共通ヘルパーの設計)
- 書く: `src/meta-ops.ts`、`tests/`、`types/excelscript.d.ts`

## 完了条件

- `npm test` が全件成功(既存 137 件 + 新規)
- C 群 7 命令・D 群 5 命令・A 群残り 2 命令が SPEC の表どおりに動作
- 破壊的操作の confirm / dryRun が一貫している
- 実在 API 確認の結果と、仕様との意図的な差異・解釈を report.md に記録

## 制約・注意

- CLAUDE.md の制約に従う。外部ライブラリ追加禁止。コミットはしない
- バルク API 厳守(セル単位ループは bulk 手段が実在しない場合のみ、上限 + truncated 付きで)
- `conditionalFormat` はフル仕様を再現しない(SPEC 明記)。プリセット 3 種の最小実装でよい
- report.md の Write が拒否されたら報告全文をテキスト返却
