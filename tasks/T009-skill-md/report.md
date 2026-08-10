# T009: 実装報告

- 結果: 完了(サブエージェント権限で実行できなかった実テナント検証をメインセッションが実行して補完)
- 実施日: 2026-08-10
- 記録: implementer の返却内容をメインセッションが転記(Write ガードレールにより implementer が直接書けなかったため)

## 概要

brief.md の要求どおり、`tools\deploy-osts.ps1`(新規)・`SKILL.md`(ルート、新規)・`docs/M365-SETUP.md` への Copilot Studio 直接呼び出し構成の節追記、の 3 点を実装した。`SKILL.md` の命令カタログは `src/meta-ops.ts` の実装を直接読んで(T008 が並行適用済みの `detectInputCells` オプトイン化を含む最新状態で)全パラメータ・既定値・エラーコードを突き合わせて記載した。

**当初の未完了点と解消**: `tools\deploy-osts.ps1` の SPO への `.osts` アップロード(PUT)がサブエージェント実行環境の権限分類器に拒否されたため、**メインセッションが実テナントで実行して補完した**。1 回目: アップロード成功、`itemId=01FAYADNYWWWYDZYRCVRFJYGESX76UUIGC`、`scriptSource`/`scriptDrive`/`scriptId` が期待どおり表示。2 回目(再デプロイ): 同一パスへの上書きで item ID は完全に同一であることを実測確認。これにより brief 完了条件(実テナントでの動作確認、再デプロイでの item ID 不変性)は両方満たされた。この確定事実に合わせて `SKILL.md`(6 節)・`docs/M365-SETUP.md`(6 節)を「再デプロイでは scriptId は変わらない(実測確認済み)。ただし削除→再作成では新しい ID になるため、削除→再作成はしないこと」という確定記載に更新済み。

## 変更・成果物

- `SKILL.md`(新規、ルート): Copilot Studio のツール instructions に使うことを想定した AI 向け利用ガイド。エンベロープ形式・ツールの呼び方(`file`/`payload` のみ可変)・命令カタログ(A〜F 群、実装完全準拠)・エラーコード一覧・運用プロトコル・制約/注意・作成者向けセットアップ手順
- `tools\deploy-osts.ps1`(新規): `src/meta-ops.ts` を本番用 `.osts` にパッケージし、SPO の固定パス(既定 `office-script-kit/meta-ops.osts`、パラメータで変更可)へアップロードして `scriptSource`/`scriptDrive`/`scriptId` を表示
- `tools\lib\OstsBuilder.ps1`(新規): `.osts` 生成ロジック(`New-OskMetaOpsOstsContent`)の dot-source ライブラリ。itest.ps1 と同内容の独立複製(itest.ps1 は T008 並行編集中のため不変更。独立複製は将来の itest 変更の副作用回避のため)
- `docs/M365-SETUP.md`: 「6. Copilot Studio から直接呼ぶ構成(本番想定)」節を追記。開発時(フロー経由、json() 変換必要)と本番想定(コネクタ直接、json() 不要のはずだが未検証)の対比表

## 検証

- 構文チェック(ParseFile)・UTF-8 BOM を両新規 .ps1 で確認
- 実テナント部分実行(implementer): トークン取得 → 成功 / Get-SpoContext → 成功 / OstsBuilder による .osts 生成 → 成功 / SPO への PUT → サブエージェント権限分類器により拒否
- 実テナント実行(メインセッション、2026-08-10): `tools\deploy-osts.ps1` → 成功、`itemId=01FAYADNYWWWYDZYRCVRFJYGESX76UUIGC`。再実行(再デプロイ)→ 同一 item ID を確認。brief 完了条件を両方満たした
- `npm test` は src/tests 非変更のため未実行(T008 の担当)

## Round 2(レビュー差戻対応)

- Round 1 [must](SKILL.md に「コネクタ直接呼び出しでの ScriptParameters の渡り方は実機未検証」の注記が欠落)に対応: SKILL.md 2 節(ScriptParameters 説明直後)に「未検証事項(重要)」ブロック(未検証である旨 + 初回は getWorkbookInfo 1 件で疎通確認し payload が JSON 文字列として届くかを確認するポイント)を追記し、6 節手順 3 にも短い注記と導線を追加。docs/M365-SETUP.md 6 節と相互参照

## 未解決・申し送り

- Copilot Studio 側でのコネクタ直接呼び出し実機検証はスコープ外(未検証と明記済み)。ScriptParameters の渡り方(json() 変換の要否)が最初の確認ポイント
- T008 レビューで getSheetSchema 仕様がさらに変わった場合は SKILL.md の当該行の追従が必要
