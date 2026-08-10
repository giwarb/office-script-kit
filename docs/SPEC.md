# Excel メタ命令セット設計仕様 (Office Scripts インタプリタ用) v0.1

## 設計方針

1. **中粒度の命令**: セル単位ではなく「意味のある操作単位」。AIのトークン消費とエラー率を抑える。
2. **観察→操作ループ前提**: 読み取り系を一級市民にする。AIは必ず観察してから書く。
3. **バッチ指向**: 1リクエスト = 命令列(ops配列)。Office Scripts側は1回のsync境界で処理。
4. **全命令が結果を返す**: id で命令と結果を対応付け、AIの自己修復ループを可能にする。
5. **安全弁**: dryRun、maxCells上限、破壊的操作の明示フラグ。

## リクエスト封筒 (Envelope)

```json
{
  "version": "0.1",
  "options": {
    "stopOnError": true,
    "dryRun": false,
    "maxCellsPerRead": 5000
  },
  "ops": [
    { "id": "r1", "op": "getWorkbookInfo" },
    { "id": "w1", "op": "writeRange", "target": "Sheet1!A1", "values": [["名前","点数"]] }
  ]
}
```

- `id`: 命令ごとの一意ID。結果との対応付けに使う。
- `target`: 原則 `シート名!A1形式`。シート名省略時はアクティブシート。テーブル操作は `table` パラメータで名前指定。
- `stopOnError: true` なら失敗時点で後続をスキップ(結果に `skipped` として記録)。

## レスポンス封筒

```json
{
  "version": "0.1",
  "results": [
    { "id": "r1", "ok": true, "data": { "...": "..." } },
    { "id": "w1", "ok": false, "error": { "code": "SHEET_NOT_FOUND", "message": "Sheet1 が存在しません", "hint": "getWorkbookInfo で確認してください" } }
  ],
  "summary": { "total": 2, "succeeded": 1, "failed": 1, "skipped": 0 }
}
```

`error.hint` はAI向けの復旧ヒント。ここを丁寧に書くほど自己修復の成功率が上がる。

## 命令カタログ

### A. 観察系 (read) — AIのループの起点

| op | パラメータ | 返却データ |
|---|---|---|
| `getWorkbookInfo` | なし | シート一覧(名前・可視性・usedRange寸法)、テーブル一覧(名前・所属シート・範囲)、定義名 |
| `getSheetSchema` | `sheet`, `detectInputCells`?(default **false**) | ヘッダ行推定、各列の型推定(number/text/date/mixed)、行数、空列位置は常に返す。**書式ベースの入力セル検出**(青文字・黄色塗り等の慣習を検出し「編集して良さそうなセル」候補を返す)は `detectInputCells: true` のときのみ実行し `inputCells` を返す(既定 false では走査せず、フィールド自体を省略する。理由は「既知の制約」参照) |
| `readRange` | `target`, `mode`("values"\|"formulas"\|"both"), `maxCells`? | 2次元配列。上限超過時はエラーではなく先頭N行+`truncated: true`。**modeのデフォルトは"both"**(値と数式は別物であり、AIは両方見ないと構造を誤解する) |
| `scanFormulaErrors` | `sheet`? (省略時全シート) | `#NAME?` `#REF!` `#VALUE!` `#DIV/0!` 等のエラー値セル一覧(アドレス+エラー種別、上限100件)。**書き込みバッチの締めに必ず実行する検証命令** |
| `sampleRows` | `sheet` or `table`, `count`(default 5), `position`("head"\|"tail"\|"random") | ヘッダ+サンプル行 |
| `findCells` | `sheet`, `query`, `matchCase`?, `entireCell`? | ヒットしたアドレス一覧(上限100件) |
| `getLayoutMap` | `sheet`, `range`? | **視覚構造の構造化表現**: 結合セル領域一覧(アンカー+寸法)、塗り/罫線の領域境界、非表示行・列、極端な列幅(方眼紙検出)、テキストの配置方向。トークン効率の良い「見た目の要約」であり、帳票系シートの第一観察手段 |
| `captureRangeImage` | `target`, `maxSize`? | `Range.getImage()` によるPNG(base64)取得。**マルチモーダルAIに直接「見せる」**ための命令。レイアウトが不規則でgetLayoutMapでも把握しきれない帳票・申請書類向け。ペイロードが大きいため単独バッチ+範囲限定で使う |

### B. 書き込み系 (write)

| op | パラメータ | 備考 |
|---|---|---|
| `writeRange` | `target`, `values`(2次元配列) | targetは左上セルのみ指定でも可(values寸法から範囲決定) |
| `setFormulas` | `target`, `formulas`(2次元配列) | R1C1は使わずA1形式に統一。**結果に計算後の値(先頭数セル分)をエコーバック**し、AIが「評価できた」だけでなく「意図した値か」を即確認できるようにする |
| `fillFormulaColumn` | `sheet`, `headerName`, `formula`, `table`? | 頻出操作を1命令に。formulaは先頭データ行基準で行方向に自動展開。**結果に先頭3行の計算値をエコーバック**(オフバイワンや参照ミスは正常終了するため、値の目視確認が唯一の検出手段) |
| `appendRows` | `table` or `sheet`, `values` | テーブルなら末尾追加、シートならusedRange直下 |
| `clearRange` | `target`, `what`("contents"\|"formats"\|"all") | 破壊的。dryRun時は対象範囲だけ返す |

### C. 構造系 (structure)

| op | パラメータ | 備考 |
|---|---|---|
| `addSheet` | `name`, `position`? | 既存同名はエラー(`SHEET_EXISTS`) |
| `renameSheet` | `sheet`, `newName` | |
| `deleteSheet` | `sheet`, `confirm: true` 必須 | confirmなしはエラー。AIの暴発防止 |
| `createTable` | `target`(ヘッダ含む範囲), `name`?, `hasHeaders`(default true) | |
| `insertRows` / `insertColumns` | `sheet`, `at`, `count` | |
| `deleteRows` / `deleteColumns` | `sheet`, `at`, `count`, `confirm: true` 必須 | |

### D. 整形系 (format)

| op | パラメータ | 備考 |
|---|---|---|
| `applyFormat` | `target`, `format` オブジェクト | 複合命令1本に集約。`format: { numberFormat?, bold?, italic?, fontSize?, fontColor?, fill?, hAlign?, vAlign?, wrap?, borders?("all"\|"outline"\|"none") }` |
| `autofitColumns` | `sheet`, `columns`?("A:F"等、省略時全列) | |
| `setColumnWidth` | `sheet`, `columns`, `width` | |
| `freezePanes` | `sheet`, `rows`?, `columns`? | |
| `conditionalFormat` | `target`, `preset`("colorScale"\|"dataBar"\|"cellValue"), `rule`? | プリセット限定。フル仕様は再現しない |

### E. 集計・応用 (analyze)

| op | パラメータ | 備考 |
|---|---|---|
| `sortRange` / `sortTable` | `target`/`table`, `keys`: [{column, ascending}] | |
| `filterTable` | `table`, `column`, `criteria`(values配列 or {operator, value}) | |
| `clearFilters` | `table` | |
| `addChart` | `sheet`, `sourceRange`, `chartType`("line"\|"bar"\|"pie"\|"scatter"), `title`?, `position`? | v0.1では基本4種のみ |

### F. メタ (meta)

| op | パラメータ | 備考 |
|---|---|---|
| `assert` | `condition`: {type: "sheetExists"\|"tableExists"\|"rangeNotEmpty"\|"headerEquals", ...} | 前提条件検証。失敗時は後続スキップ。AIに「前提を宣言してから操作する」習慣をつけさせる |
| `comment` | `text` | 実行ログ用no-op。AIが意図を残せる |
| `addCellComment` | `target`, `text` | セルコメントとして仮定・ハードコード値の出所を記録。「すべての仮定は読者に見える場所に文書化する」原則の実装 |

## エラーコード一覧

`SHEET_NOT_FOUND` / `SHEET_EXISTS` / `TABLE_NOT_FOUND` / `INVALID_RANGE` / `SIZE_MISMATCH`(values寸法とtarget不一致) / `LIMIT_EXCEEDED` / `CONFIRM_REQUIRED` / `ASSERT_FAILED` / `UNKNOWN_OP` / `INVALID_PARAMS` / `MERGED_CELL`(結合セルの非アンカーへの書き込み。hintでアンカーアドレスを返す)

## AIにとって使いやすいブック操作の原則

Anthropicのxlsxスキル(Claude自身がExcelを操作する際の社内ベストプラクティス)から、本命令セットに反映した原則:

1. **座標のない観察は編集に使えない**。人間向けプレビュー(見た目のテーブル)ではなく、すべての観察系命令はアドレス付きで返す。編集を計画できない観察は観察ではない。
2. **値と数式は別のビュー**。キャッシュ値だけ見ると構造を誤解し、数式だけ見ると結果を検証できない。`readRange` の "both" モードを標準にする。
3. **計算結果はハードコードせず数式で書く**。合計をAI側で計算して `writeRange` するのは禁じ手。入力が変わったら再計算されるブックだけが成果物として意味を持つ。AIプロンプト側で明文化する。
4. **「評価できた」と「正しい」は別物**。エラーゼロでもオフバイワンの範囲ミスは静かに間違った数を返す。だから (a) 数式系命令は計算値をエコーバックする、(b) 少数の数式を書いて値を確認してから全体展開する、という二段構えにする。
5. **書き込みバッチの締めは必ず `scanFormulaErrors`**。検証をAIの善意に任せず、運用プロトコルとして固定する。
6. **既存ブックの編集は、そのブックの慣習に従う**。青文字=入力、黒=数式などの書式慣習を `getSheetSchema` が検出して返し、AIが「どこに書いて良いか」を推測でなく観察で決められるようにする。
7. **仮定はセルに残す**。AIが判断で入れたハードコード値は `addCellComment` で出所を明記する。後から人間が監査できないブックは信頼されない。
8. **結合セルは静かに失敗させない**。読み取り専用セルへの書き込みは `MERGED_CELL` + アンカーのhintで返し、自己修復可能にする。
9. **シート名の引用符は機械が付ける**。空白入りシート名のクロスシート参照は `#VALUE!` の温床。インタプリタが数式内のシート名を検出して自動クオートし、AIに構文の枝葉を考えさせない。
10. **視覚把握は段階的にコストを払う**。観察のエスカレーションパスを固定する: ①`getSheetSchema`(表形式ならここで十分) → ②`getLayoutMap`(結合セル・方眼紙・帳票の兆候を検出したら) → ③`captureRangeImage`(構造化表現でも把握しきれない不規則レイアウトのみ)。判断基準は `getSheetSchema` が返す「結合セル数」「極端な列幅」等のシグナルで、AIが機械的にエスカレーションを判断できるようにする。きれいな表データに画像を使うのはトークンの浪費であり、帳票にスキーマだけで挑むのは事故のもと。

なお、xlsxスキルにある関数互換性の制約(XLOOKUP禁止、`_xlfn.`プレフィックス等)は、openpyxl+LibreOffice環境固有の問題であり**本設計には該当しない**。Office Scriptsは本物のExcel計算エンジン上で動くため、XLOOKUPや動的配列関数もそのまま使える。これは本アーキテクチャの明確な優位点。ただし数式エコーバックによる検証原則は環境に関わらず有効。

## インタプリタ骨格 (Office Scripts / TypeScript)

```typescript
function main(workbook: ExcelScript.Workbook, payload: string): string {
  const req = JSON.parse(payload) as MetaRequest;
  const results: OpResult[] = [];
  let aborted = false;

  for (const op of req.ops) {
    if (aborted) { results.push({ id: op.id, ok: false, skipped: true }); continue; }
    try {
      const data = dispatch(workbook, op, req.options);
      results.push({ id: op.id, ok: true, data });
    } catch (e) {
      results.push({ id: op.id, ok: false, error: toErrorObj(e) });
      if (req.options?.stopOnError !== false) aborted = true;
    }
  }
  return JSON.stringify({ version: "0.1", results, summary: summarize(results) });
}

function dispatch(wb: ExcelScript.Workbook, op: Op, opts?: Options): unknown {
  switch (op.op) {
    case "getWorkbookInfo": return getWorkbookInfo(wb);
    case "readRange": return readRange(wb, op, opts);
    case "writeRange": return writeRange(wb, op);
    // ... 各命令のハンドラ
    default: throw metaError("UNKNOWN_OP", `未知の命令: ${op.op}`);
  }
}
```

## AI側システムプロンプトの要点 (運用側)

- 命令カタログ(このドキュメントの表)をそのままツール定義として渡す
- 「不明な構造のブックには、必ず `getWorkbookInfo` → `getSheetSchema` → `sampleRows` の順で観察してから書き込み命令を出す」を明文化
- 「破壊的操作(`delete*`, `clearRange`)は単独バッチにし、直前に `assert` を置く」
- レスポンスの `error.hint` を読んで再試行する自己修復ループを許可(最大N回)

## バージョニングと拡張の指針

- 命令追加は後方互換(既存パラメータの意味を変えない)。`version` はエンベロープに常に含める
- 追加候補は「AIが失敗したときのログ」から拾う。事前に網羅しようとしない(YAGNI)
- v0.2候補: `createPivotTable` / `copySheet` / `namedRange` 操作 / `readRange` のページング
- v0.2候補(開発中に見送った項目): `filterTable` のbetween(value配列受け)、`clearRange` のhyperlinks系、`getLayoutMap` の罫線4辺判定

## 既知の制約

- Power Automate経由: 入出力ペイロード上限とタイムアウト(長時間実行は分割バッチに)
- Office Scriptsはセルアクセス毎の同期コストが高いため、ハンドラ実装では `getValues()` / `setValues()` の一括操作を厳守
- 数式は言語設定依存の関数名差異に注意(A1形式・英語関数名で統一)
- **Office Scripts実機のリンタ制約(T007で確定)**: API オブジェクト(`Range`/`Worksheet`/`Table` 等)を自前のインターフェース/オブジェクトのプロパティ経由で受け渡しする際、**変数へ代入する**、または**別の関数の引数として渡す**とコンパイルエラー(`Aliasing or assignment of Office Scripts APIs is not allowed`)になる。取得直後のメソッドチェーンで書くこと(自前オブジェクトの外で変数に代入した Range を関数に渡すのは問題ない)。ローカルの `tsc` ベースのテストではこの制約を検出できない。詳細は docs/TESTING.md 参照
- `getMergedAreas()` は結合領域が512を超えるレンジに対しては失敗する(実機側の上限。呼び出し元でのハンドリングはしていない)
- セル単位の書式(フォント色・塗り色等)を一括取得するbulk APIがExcelScriptには無いため、書式ベースの走査(`getSheetSchema` の `detectInputCells`)は `Range.getCell()` によるセル単位ループが唯一の手段でコストが高い。そのためオプトイン(既定false)+上限件数(`MAX_FORMAT_SCAN_CELLS = 300`)付きで提供する
