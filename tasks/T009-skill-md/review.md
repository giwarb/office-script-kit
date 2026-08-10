# T009: レビュー記録

## Round 1 (2026-08-10)

- 判定: NG

### 指摘(重要度順)

1. [must] `SKILL.md` に、コネクタ直接呼び出し時の `ScriptParameters`(`payload`)の渡り方が実機未検証である旨の注記が無い。brief.md の「やること」3 は明示的に「コネクタ直接呼び出しでの ScriptParameters の渡り方は実機未検証である旨を明記(検証は Copilot Studio 側の環境が要るためスコープ外。**SKILL.md にも注記**)」と要求している。実際には `docs/M365-SETUP.md` の 6 節(対比表の「検証状況」行)にはこの注記があるが、`SKILL.md` 側(「1. これは何か」「2. ツールの呼び方」「6. セットアップ」のいずれにも)には「未検証」「はず」「推測」等の語が一切無い(`SKILL.md` 全文を grep して確認)。`SKILL.md` は brief.md 完了条件「このリポジトリの他ファイルを見なくても AI が命令セットを正しく使える」自己完結ドキュメントと位置づけられているため、Copilot Studio 側で `payload` が期待通り文字列として渡らなかった場合(例: オブジェクトとして渡ってしまう等)に、SKILL.md だけを読んだ作成者/AI がそのリスクに気づけない。2 節の `ScriptParameters` の説明、または 6 節のセットアップ手順に「この渡り方は Copilot Studio 経由では実機未検証。期待通りに動かない場合は docs/M365-SETUP.md 6 節を参照」といった一文を追加する必要がある。

### 確認したこと

- `tasks/T009-skill-md/brief.md` と `report.md` を通読し、CLAUDE.md および task-resolver スキルの制約を確認した
- `SKILL.md`(全 257 行)を通読。命令カタログ(3 節、A〜F 群 34 op)を `src/meta-ops.ts`(3383 行、dispatch() の全 34 ケース)と 1 項目ずつ突き合わせた
  - 各 op のパラメータ名・必須/任意・既定値・返却データの要点は実装と完全に一致(getSheetSchema の `detectInputCells` オプトイン仕様、既定 false でフィールド自体省略、300 セル上限走査を含む)
  - エラーコード一覧(12 種: UNKNOWN_OP/INVALID_PARAMS/INVALID_RANGE/LIMIT_EXCEEDED/SHEET_NOT_FOUND/TABLE_NOT_FOUND/SHEET_EXISTS/SIZE_MISMATCH/MERGED_CELL/CONFIRM_REQUIRED/ASSERT_FAILED/INTERNAL_ERROR)は `grep -o` で実装から抽出した実際のコード集合と完全一致
  - filterTable の operator 語彙(9 種)・ワイルドカードエスケープ対象(equals/notEquals/contains/beginsWith/endsWith)、addChart の "bar"→columnClustered マッピング、sortRange(数値 column)と sortTable(ヘッダ名 column)の規約差、assert の「条件不成立で結果 passed:false ではなく ASSERT_FAILED 例外」という細かい挙動まで正確に記載されている
- `tools\deploy-osts.ps1`・`tools\lib\OstsBuilder.ps1` を通読。PowerShell 構文チェック(`[System.Management.Automation.Language.Parser]::ParseFile`)を実行し、両ファイルとも構文エラー 0 件を確認
- 両 `.ps1` の先頭バイトを確認し、UTF-8 BOM(`EF BB BF`)付きであることを確認
- `tools\lib\OstsBuilder.ps1` の `New-OskMetaOpsOstsContent` を `tools\itest.ps1` 内の同名関数(実装済み・実績あり)と比較し、ロジック(JavaScriptSerializer によるエスケープ、ConvertTo-Json を使わない理由、parameterInfo/apiInfo の形式)が同一であることを確認
- `tools\lib\OstsBuilder.ps1` を実際に dot-source して `New-OskMetaOpsOstsContent -MetaOpsPath src\meta-ops.ts` をローカル実行し、生成された `.osts` JSON をパースして `version: "0.2.0"`、`body` が `src/meta-ops.ts` の内容と完全一致すること、`parameterInfo`/`apiInfo` が期待どおりの形式であることを確認(SPO への実アップロードはメインセッションが実施済みのため未実施、brief の指示どおり)
- `tools\deploy-osts.ps1` が呼び出す `tools\Get-SpoContext.ps1`(既存ファイル、`SiteUrl`/`DriveId`/`DriveName`/`AccessToken` を返す)・`tools\Publish-SpoFile.ps1`(既存ファイル、`Path`/`ItemId`/`WebUrl` を返す)とのインターフェース整合を確認
- `docs/M365-SETUP.md` の追記(6 節、開発時/本番想定の対比表)を読み、`docs/TESTING.md`(RunScriptProdV2 パラメータの受け渡し形式・415 エラーの経緯・レート制限)の記載と整合していることを確認。「検証状況」行で本番想定側が未検証である旨が明記されている点は良い
- `git status`/`git diff --stat` で T009 の変更範囲が brief の担当領域(`SKILL.md`・`tools\deploy-osts.ps1`・`tools\lib\OstsBuilder.ps1`・`docs/M365-SETUP.md`)に収まっており、`src/` `tests/` `tools/itest.ps1` `docs/SPEC.md` `docs/TESTING.md`(T008 の並行編集領域)を書き換えていないことを確認

### 再レビュー時の観点

- [must] の指摘どおり、`SKILL.md` にコネクタ直接呼び出し時の `ScriptParameters` の渡り方が未検証である旨の注記が追加されたか確認する
- 追記後、`SKILL.md` の他の記載(命令カタログ・セットアップ手順)との整合が崩れていないか再確認する
- npm test 等の再実行は不要(本ラウンドの指摘は SKILL.md の記載漏れのみで、src/tests には触れていないため)

## Round 2 (2026-08-10)

- 判定: OK

### 指摘(重要度順)

なし([must]/[should] 無し)

1. [nit] `tasks/T009-skill-md/report.md` が Round 1 → Round 2 の修正内容(SKILL.md 2 節・6 節への未検証注記の追加)を反映しないまま更新されていない。実装自体に問題は無いが、report.md がタスクの最終状態を示すドキュメントであることを踏まえると、後から読む人のために一言追記しておくと親切(対応は任意)

### 確認したこと

- Round 1 の [must] が解消されたか、`SKILL.md` を全文再読して確認した
  - 2 節(ツールの呼び方)の末尾、`ScriptParameters` の説明直後(37〜39 行目)に **未検証事項(重要)** ブロック(41〜53 行目)が追加されている。内容は brief.md の要求どおり: (a) コネクタ直接呼び出しで `payload` が JSON 文字列のまま `main(workbook, payload: string)` に届くという前提は Copilot Studio 側の環境で実機検証していないことを明記、(b) 実機確認済みなのは開発時の Power Automate フロー経由(`json()` 変換が必要だった経路)のみであると対比、(c) 初回セットアップ時にまず `getWorkbookInfo` 1 件だけの ops で疎通確認し、`payload` が期待通り文字列として渡っているか(オブジェクト化・`undefined` 化していないか)を確認する具体的な手順を提示、(d) 詳細は `docs/M365-SETUP.md` 6 節を参照するよう導線がある
  - 6 節(セットアップ)手順 3(256〜259 行目)にも「この構成(コネクタ直接呼び出しでの `payload` の渡り方)は実機未検証(2節の注記を参照)。初回セットアップ時は、まず単純な命令(`getWorkbookInfo` 1件)で疎通を確認してから本運用に進むこと」という短い注記と 2 節への導線が追加されている
  - これにより brief.md の要求「コネクタ直接呼び出しでの ScriptParameters の渡り方は実機未検証である旨を明記(…SKILL.md にも注記)」を満たしたと判断した
- 追加された記述と `docs/M365-SETUP.md` 6 節(開発時/本番想定の対比表、「検証状況」行)との間に矛盾が無いことを確認した(フロー経由は実機確認済み・コネクタ直接は未検証、という整理が両ファイルで一致している)
- SKILL.md の他の節(1・3・4・5 節、命令カタログ・エラーコード一覧・運用プロトコル・制約注意)に変更が無く、Round 1 で確認済みの内容(`src/meta-ops.ts` との 1 対 1 整合)がそのまま維持されていることを確認した(2 箇所の追加以外は Round 1 時点の全文と一致)
- 今回の修正は Markdown ドキュメントのみで `.ps1`/`.ts` の変更は無いため、構文チェック・`.osts` 生成の再実行は不要と判断した(Round 1 で確認済みの内容から変化なし)

### 再レビュー時の観点

なし(完了)
