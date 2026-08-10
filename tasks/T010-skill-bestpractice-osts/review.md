# T010: レビュー記録

<!-- reviewer がラウンドごとに追記する。最新ラウンドが最終判定 -->

## Round 1 (2026-08-11)

- 判定: NG

### 指摘(重要度順)

1. **[must] SKILL.md 本文(レベル2)がトークン予算を大きく超過している。**
   `SKILL.md`(frontmatter を除く本文): 18,527 文字(ファイル全体では 366 行 / 18,879 文字)。
   Anthropic 公式 Agent Skills ドキュメント
   (<https://platform.claude.com/docs/ja/agents-and-tools/agent-skills/overview> のレベル構造表)は
   「レベル2: 指示(SKILL.md 本文、トリガー時に読み込まれる)は **5k トークン未満**」を明記しており、
   best-practices ページ(<https://platform.claude.com/docs/ja/agents-and-tools/agent-skills/best-practices>)
   も「簡潔さが鍵」「Claude がすでに知っていることは書かない」を基本原則としている。
   本 SKILL.md は日本語主体の文章であり(日本語は英語より文字あたりのトークン効率が悪い)、
   概算で 1 万トークンを大きく超えると見られ、公式の目安の 2 倍以上に達している。
   行数(366 行)は best-practices チェックリストの「500 行未満」自体は満たすが、実際の予算は
   トークン数であり、行数基準を満たしていることは免罪符にならない。
   最大の要因は section 5「命令カタログ」(`SKILL.md:266-350`)で、本文全体 18,527 文字のうち
   **9,491 文字(約51%)** をこの1セクションが占める。表の各セルに実装の細部(エラーメッセージの
   ニュアンス、`dryRun` 時の挙動の繰り返し説明、内部実装コメントに近い注記等)を書き込みすぎており、
   Claude が実行時のエラーレスポンス(`error.hint`)や1回の観察で得られる情報を先回りして冗長に
   書いている箇所が多い(例: `SKILL.md:276` の `getSheetSchema` 行、`SKILL.md:279` の `sampleRows` 行、
   `SKILL.md:311` の `applyFormat` 行はいずれも1セルで数百字級の説明を持つ)。
   ユーザー要件(brief.md 「自己完結: docs/ や README への参照を書かない」)によりファイル分割は
   できないため、**バンドル分割ではなく本文の圧縮**で対応すること: 命令カタログの説明を
   「パラメータ名と型」「返り値の要点(1行)」程度に削り、エラーコードでしか分からない詳細
   (`error.hint` で分かる情報、dryRun の挙動のような section 2/3 で既出の説明の重複)を削る。
   ワークフロー別ガイド(section 4, `SKILL.md:135-265`, 3,870 文字)は具体例として価値が高いため
   優先度は落としてよいが、削減の余地(JSON 例の一部簡略化)がないか合わせて検討すること。
   目安として本文を 5k トークン(日本語なら概算 7,000〜9,000 文字程度)に近づけることを目標にする。

### 確認したこと(NG ではないが記録)

- **frontmatter の妥当性**: `name: excel-meta-ops`(14 文字、小写英数字とハイフンのみ、予約語
  `anthropic`/`claude` を含まない)、`description`(295 文字、非空、XML タグなし、「何をするか」
  (Excel ブックの読み取り・分析・編集等)と「いつ使うか」(具体的なユーザー発話例)の両方を含む)
  はいずれも公式仕様(overview / best-practices ページに明記の制約)を満たす。
- **[nit] description の文体**: best-practices は「常に三人称で書く」ことを推奨し、悪い例として
  一人称的な「お手伝いできます」等を挙げている。本 description の末尾「〜あったら必ずこのスキルの
  手順に従うこと」は三人称の説明文というより命令形に近い。公式の悪い例(一人称の申し出)には
  該当せず実害は薄いが、公式の推奨スタイルに完全準拠はしていない。任意対応でよい。
- **自己完結性**: `SKILL.md` 内に `docs/`・`README`・`.ps1`・`osts/` 等、リポジトリ内の他ファイルへの
  参照は無い(grep で確認)。brief.md の要件を満たす。
- **命令カタログと実装の整合性**: `src/meta-ops.ts`(T008 の並行変更を含む最新版)の `case` 文を
  全 34 命令(A群8/B群5/C群8/D群5/E群5/F群3)について突き合わせ、SKILL.md のカタログと一致することを
  確認した。特に T008 の変更点である `getSheetSchema` の `detectInputCells` オプトイン化
  (既定 false、走査上限 300 セル、`MAX_FORMAT_SCAN_CELLS` 定数と `SKILL.md:276` の記述が一致)、
  `addChart` の `bar` → `columnClustered` マッピング(`src/meta-ops.ts:2642` と `SKILL.md:239,325`)、
  `fillFormulaColumn` の `$` 絶対行参照が自動シフトされない挙動(`shiftFormulaRowsInSegment`,
  `src/meta-ops.ts:1499-1516` と `SKILL.md:290`)、`createTable` の名前重複が `INVALID_PARAMS`
  になる設計判断(`src/meta-ops.ts:1731`)、`deleteSheet` 等で `confirm` が dryRun 中は不要な
  実行順序(`src/meta-ops.ts:1705-1711`)を実装レベルで確認し、SKILL.md の記述と食い違いは
  見つからなかった。エラーコード一覧(`SKILL.md:335-350`)も `src/meta-ops.ts` の `metaError` 呼び出し
  全箇所と突き合わせて一致を確認した。
- **osts/meta-ops.osts の同梱・同期**:
  - `npm test` を実行し **299/299 件成功**(report.md の記載と一致。既存294 + 新規5)。
  - `tools\build-osts.ps1` を実行してビルドし、コミット対象の `osts/meta-ops.osts` と
    SHA256 が完全一致することを確認(再現性 OK)。
  - `osts/meta-ops.osts` の JSON 構造(`version: "0.2.0"`, `body` が `src/meta-ops.ts` と
    バイト一致, `parameterInfo`/`apiInfo` が `tests/osts-sync.test.ts` の期待値と一致, BOM なし
    UTF-8)を node で直接検証し問題なし。
  - `tests/osts-sync.test.ts` の検証ロジック自体も妥当: `__dirname` はビルド後
    `dist/tests/` になるため `path.resolve(__dirname, "..", "..", ...)` でリポジトリルートを
    正しく指す(`dist/tests/../.. = リポジトリルート`)ことをディレクトリ構成・`tsconfig.json`
    (`outDir: dist`, `rootDir: "."`)から確認。
  - `tools/build-osts.ps1` / `tools/deploy-osts.ps1` は UTF-8 BOM 付きで保存されており、
    PowerShell 5.1 パーサでの構文エラーも無し。`deploy-osts.ps1` の `-KeepLocalFile` 廃止は
    リポジトリ内に他の参照が無いことを grep で確認済み(`docs/TESTING.md` 等にある
    `-KeepLocalFiles`(複数形、`itest.ps1`/`ping-cloud.ps1` 側のスイッチ)とは別物で無関係)。
  - `tools/lib/OstsBuilder.ps1` の `New-OskMetaOpsOstsContent` は `tools/itest.ps1` 内の同名関数と
    ロジックが同一であることを目視比較で確認(意図的な非共有の理由も report.md の説明どおり)。
- **docs/M365-SETUP.md**: 自動配置(方法A)・手動アップロード(方法B)・手動時の `scriptId` 取得
  PowerShell スニペット・Copilot Studio 設定の固定値/可変値表・SKILL.md を instructions に貼る
  運用、いずれも記載されている。手動 scriptId 取得スニペットは Graph API の
  `/drives/{id}/root:/{path}` 形式のパス指定として正しく、`Get-SpoContext.ps1` が返す
  `$ctx.AccessToken`/`$ctx.SiteUrl`/`$ctx.DriveId` の参照も実装と整合する。PowerShell パーサで
  構文エラーが無いことも確認した。
- **README.md**: 構成表に `SKILL.md`/`osts/` の行が追加され、内容も正確。
- **T008 との境界**: `tasks/STATUS.md` の diff は T010 が自分の行のみ追加しており、T008 が
  並行編集中の `src/meta-ops.ts`・`docs/SPEC.md`・`docs/TESTING.md`・`tools/itest.ps1`・
  既存 `tests/*.test.ts` を T010 が変更していないことを確認した(禁止事項の遵守)。

### 再レビュー時の観点

- SKILL.md 本文の圧縮後、(a) 命令カタログ・原則・ワークフロー例の内容が失われず簡潔化されているか
  (情報の欠落がないか実装と再度突き合わせる)、(b) 圧縮後の概算文字数・トークン数が 5k トークン
  目安に近づいているか、(c) `npm test` が引き続き 299 件成功すること(SKILL.md はテスト対象外だが
  他ファイルに影響が波及していないか)を確認する。
- 圧縮に伴って `osts/meta-ops.osts`(src/meta-ops.ts のビルド物)には影響しないはずだが、念のため
  `osts-sync` テストが引き続き通ることも再確認する。

## Round 2 (2026-08-11)

- 判定: OK

### 指摘(重要度順)

なし。[must] 1件・[nit] 1件とも解消を確認した。

### 確認したこと

- **[must] 解消(本文の圧縮)**: `SKILL.md` を実測。frontmatter を除く本文は **8,954 文字**
  (ファイル全体 244 行 / 9,310 文字)で、report.md の主張どおり 18,527 → 8,954 文字
  (約52%削減)を確認した。Round 1 で示した目安レンジ(日本語で概算 5k トークンに相当する
  7,000〜9,000 文字程度)の上限付近に収まっており、公式の「レベル2: 指示は5kトークン未満」
  (<https://platform.claude.com/docs/ja/agents-and-tools/agent-skills/overview>)の目安に
  近づいたと判断できる(実トークナイザによる厳密計測はできないため概算での確認である旨は
  Round 1 と同様)。圧縮は主に命令カタログ節(旧・節5)を「op / パラメータ / 返却・備考」の
  1行1命令の高密度表に組み替え、`readRange`/`findCells`/`scanFormulaErrors` の上限・
  `truncated` の説明を新・節6(制約)に一箇所へ集約する形で行われており、report.md の説明と
  実物が一致している。
- **命令カタログの正確性(圧縮後も実装と一致するか)**: `src/meta-ops.ts` と再度突き合わせた。
  - 全34命令(A群8/B群5/C群8→6行に統合表示/D群5/E群5/F群3)が SKILL.md に残っており、
    Round 1 で確認した命令の欠落は無い(`insertRows`/`insertColumns` と `deleteRows`/
    `deleteColumns` は同型のため1行にまとめられているが、これは Round 1 版でも本文で
    「同じ構造」と説明していた内容の表現形式の変更であり、情報の欠落ではない)。
  - エラーコード一覧も表から地の文(箇条書き的な連続文)に変わったが、12種類
    (`UNKNOWN_OP`/`INVALID_PARAMS`/`INVALID_RANGE`/`LIMIT_EXCEEDED`/`SHEET_NOT_FOUND`/
    `TABLE_NOT_FOUND`/`SHEET_EXISTS`/`SIZE_MISMATCH`/`MERGED_CELL`/`CONFIRM_REQUIRED`/
    `ASSERT_FAILED`/`INTERNAL_ERROR`)全てが残っており、`src/meta-ops.ts` の `metaError` 呼び出し
    箇所と再度突き合わせて一致を確認した。
  - `applyFormat` の `hAlign`/`vAlign`/`borders` の enum 値の網羅列挙、`conditionalFormat` の
    `rule.operator` の enum 値の網羅列挙は圧縮で本文から削除されている。ただし
    `src/meta-ops.ts:1957-1982`(`H_ALIGN_VALUES`/`V_ALIGN_VALUES`/`BORDERS_PRESET_VALUES`)・
    `src/meta-ops.ts:2254-2257`(`CELL_VALUE_OPERATORS`)を確認したところ、不正な値を渡すと
    `INVALID_PARAMS` のエラーメッセージに許可値の一覧がそのまま `hint` 相当で返る実装になっており、
    SKILL.md 自身が原則6(節3)で謳う「`error.hint` を読んで自己修復する」運用と整合するため、
    事実誤りや実害のある欠落ではないと判断した。
  - `detectInputCells` オプトイン化(既定 false)、`addChart` の `bar`→`columnClustered`
    マッピング、`fillFormulaColumn` の `$` 絶対行参照が自動シフトされない挙動、`createTable`
    の名前衝突が `INVALID_PARAMS` になる設計判断、`deleteSheet` 等で `dryRun` 中は `confirm`
    が不要な実行順序は、いずれも圧縮後の文言でも Round 1 で確認した実装(該当行は Round 1
    参照)と矛盾なく表現されていることを再確認した。
- **[nit] 解消(description の文体)**: frontmatter の `description` 末尾が
  「〜あった場合に使用される。〜手順を提供する。」という三人称の説明文に修正されており、
  Round 1 で指摘した命令形(「〜従うこと」)は解消されている。文字数299文字・非空・XMLタグ無し・
  予約語(`anthropic`/`claude`)を含まない、の各制約も引き続き満たす。`name: excel-meta-ops` も
  不変で制約を満たす。
- **自己完結性**: 圧縮後の本文にも `docs/`・`README`・`.ps1`・`osts/` 等、リポジトリ内他ファイルへの
  参照が無いことを grep で再確認した。
- **`npm test`**: 実行し **299/299 件成功**(osts-sync 5件含む)。report.md の記載と一致。
- **`osts/meta-ops.osts` 不変の確認**: SHA256 ハッシュが Round 1 実行時と完全一致
  (`f00ce24105b5649252893dc26947576072852e6e6cd80af77af505a5de92a96c`)することを確認し、
  Round 2 では SKILL.md のみが変更され `osts/` 側に影響が及んでいないという report.md の説明を
  裏付けた。

### 再レビュー時の観点

(次ラウンドなし。OK 判定のため不要)
