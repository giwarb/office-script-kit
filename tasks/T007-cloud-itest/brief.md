# T007: クラウド統合テスト itest.ps1 — 実機での全命令検証

- 関連タスク: T001(クラウド疎通ツール一式)、T003〜T006(v0.1 全命令のローカル実装。コミット済み)

## 目的

ローカルのモックで開発してきた `src/meta-ops.ts` を、**本物の .osts として SPO + Power Automate + Excel Online で実行**し、v0.1 全命令が実機で動くことを検証する。各タスクから申し送られた「実機でしか確認できない項目」もここで消化する。

## やること

1. **`tools/itest.ps1`(クラウド統合テストの入口)**
   - `src/meta-ops.ts` の内容をそのまま body に埋め込んだ .osts を生成(T001 の ping-cloud.ps1 に .osts 生成の実績あり。parameterInfo は `payload: string` + returnSchema string の確定形式)し、テスト用 .xlsx と共に SPO にアップロード
   - シナリオ(命令列の JSON)をフロー経由で実行し、レスポンス封筒を検証する。**1 回のフロー呼び出しに多数の ops をバッチできるのが本設計の強みなので、シナリオはできるだけまとめてフロー呼び出し回数を最小化する**(レート制限: Run script 10 秒 3 回・1 日 1600 回)
   - 検証は「期待値と実測値の突き合わせ」を PowerShell 側で行い、PASS/FAIL を集計表示。終了コードで成否を返す
   - 終了時に SPO 上のテストファイルを削除する(Excel セッションロックで消せない場合はリトライ 1 回 + 警告表示で続行)
2. **シナリオ構成**(1 ファイル 1 シナリオでなくてよい。バッチを活かして数回の呼び出しに集約)
   - 観察系: getWorkbookInfo / getSheetSchema(書式付きデータで inputCells 検出)/ readRange(both)/ scanFormulaErrors / sampleRows / findCells / getLayoutMap
   - 書き込み系: writeRange → setFormulas(**エコーバックが実際の計算値になることを検証** — ローカルでは不可能だった本丸)/ fillFormulaColumn(3 行エコー)/ appendRows / clearRange / assert / addCellComment
   - 構造・整形: addSheet / renameSheet / createTable / insertRows / applyFormat / freezePanes / conditionalFormat / deleteRows(confirm)/ deleteSheet(confirm)
   - 集計: sortRange / sortTable / filterTable / clearFilters / addChart(4 種のうち最低 bar と line)
   - captureRangeImage: base64 が有効な PNG であること(マジックナンバー確認)
3. **実機検証の申し送り消化**(結果を docs/TESTING.md に記録)
   - `getSheetSchema` の書式走査(`MAX_FORMAT_SCAN_CELLS = 300`)の実行時間計測 → 遅すぎる場合は上限値調整の提案を report に
   - 結合セルを含む範囲への setValues の実機挙動(MERGED_CELL 事前ブロックの妥当性確認)
   - freezePanes の rows/columns 同時指定の実機挙動
   - `chartType: "bar"` → columnClustered の妥当性
   - scanFormulaErrors が実機のエラー値(#DIV/0! 等)を正しく検出するか(数式でエラーを作って確認)
4. **小修正(申し送り分)**
   - `tools/ping-cloud.ps1` の `.DESCRIPTION` の古い再試行ロジック記述を現状に合わせる(T001 nit)
   - `tests/README.md` の E 群トレードオフ節にチルダエスケープ対応を追記(T006 should)
   - ping-cloud.ps1 にも終了時のテストファイル削除(ベストエフォート)を追加(T001 should)
5. **ドキュメント**: docs/TESTING.md に itest の実行方法・シナリオ構成・実機検証結果を追記。CLAUDE.md の記載(`tools\itest.ps1`)と実体が一致することを確認

## 対象・入力

- 読む: CLAUDE.md、docs/TESTING.md・docs/M365-SETUP.md(T001 の確定事実: scriptId は drive item ID、parameterJson は JSON 文字列で最低 '{}'、.osts の確定構造)、tools/ping-cloud.ps1(.osts 生成・アップロード・フロー呼び出しの実装)、tasks/T003〜T006 の report.md「未解決・申し送り」
- 書く: `tools/itest.ps1`、`tools/ping-cloud.ps1`(小修正)、`docs/TESTING.md`、`tests/README.md`

## 完了条件

- `tools\itest.ps1` が実テナントに対して完走し、全シナリオ PASS(FAIL があれば原因を特定し、src 側のバグなら修正して `npm test` も維持)
- 実機検証の申し送り項目すべてに結論が出て docs/TESTING.md に記録されている
- SPO 上に恒久的なゴミファイルを残さない(ロックで消せなかったものは report に列挙)
- 実機で発見した差異・バグと対処を report.md に記録

## 制約・注意

- CLAUDE.md の制約に従う。.ps1 は UTF-8 BOM 付き・PS 5.1 互換。コミットはしない
- 認証はトークンキャッシュ済み(リポジトリルート graph-token-cache.json)。サインイン不要のはず。もしトークン切れで対話サインインが必要になったら、そこで停止してその旨を報告する
- レート制限を厳守(呼び出し間に数秒空ける)。1 回の実行でのフロー呼び出しは 10 回程度までを目安に
- src/meta-ops.ts に実機起因の修正を入れた場合は、ローカルテスト(npm test)も全件パスを維持すること
- report.md の Write が拒否されたら報告全文をテキスト返却
