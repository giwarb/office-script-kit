# office-script-kit

AI レディな Excel 操作のためのメタ命令セットと、その Office Scripts インタプリタ。

AI エージェントが JSON の命令列(ops 配列)を HTTP で送ると、Power Automate 経由で SharePoint Online 上の Excel ブックに対して単一の Office Scripts(.ots)がインタプリタとして実行し、全命令の結果を構造化 JSON で返します。AI は「観察 → 操作 → 検証」のループを自己修復しながら回せます。

```
AI エージェント
  │  HTTP POST { file, scriptId, parameterJson }
  ▼
Power Automate (HTTP トリガー)
  │  Excel Online (Business): SharePoint ライブラリからスクリプトを実行
  ▼
Office Scripts インタプリタ (meta-ops.ots)     ← このリポジトリの成果物
  │  ops 配列を解釈し ExcelScript API で実行
  ▼
SharePoint Online 上の Excel ブック
```

## 特徴

- **中粒度の命令セット**: セル単位ではなく「意味のある操作単位」。観察系(スキーマ推定・レイアウトマップ・数式エラースキャン)を一級市民として備える
- **全命令が結果を返す**: id で命令と結果を対応付け、`error.hint` により AI の自己修復を支援
- **安全弁**: dryRun、maxCells 上限、破壊的操作の confirm 必須化

仕様の全体は [docs/SPEC.md](docs/SPEC.md) を参照。

## リポジトリ構成

| パス | 内容 |
| --- | --- |
| `SKILL.md` | AI エージェント(Copilot Studio 等)向けの命令セット利用ガイド。自己完結・ワークフロー中心 |
| `src/` | Office Scripts インタプリタ本体(単一 TypeScript) |
| `osts/` | `src/meta-ops.ts` をビルドした本番用 `.osts`(SPO に配置するファイル。コミット対象) |
| `tests/` | ローカル単体テスト(node:test + 自作 ExcelScript モック) |
| `tools/` | クラウドテスト用 PowerShell(`.osts` のビルド・SPO へのアップロード、フロー呼び出し) |
| `docs/` | 仕様・テスト・M365 構成ドキュメント |

## セットアップ

1. `office-script-kit.settings.sample.json` を `office-script-kit.settings.json` にコピーし、自テナントの値を設定(このファイルはコミットしない)
2. M365 側の構成(SPO サイト・Power Automate フロー・Entra アプリ)は [docs/M365-SETUP.md](docs/M365-SETUP.md) を参照
3. ローカルテスト: `npm install` → `npm test`
4. クラウド統合テスト: `tools\itest.ps1`

## ライセンス

MIT
