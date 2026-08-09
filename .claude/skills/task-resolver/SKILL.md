---
name: task-resolver
description: ユーザから与えられた開発タスク(実装・修正など)を tasks/ フォルダで管理し、implementer / reviewer サブエージェントに委任して進める。機能追加・修正・複数ステップの開発作業の依頼を受けたときに使う。
---

# task-resolver: タスク委任オーケストレーション

メインセッションはオーケストレーション(タスク起票・brief 作成・委任・状態管理・ユーザ報告)に専念する。実装・レビューの実作業はサブエージェントに委任し、**メインセッション自身は src/ や tests/ を直接編集しない**。

## タスク管理の構造

```
tasks/
├── STATUS.md            # 全タスクの状況と状態
└── T001-<slug>/         # 1 ユーザタスク = 1 フォルダ(ID は T + 3桁連番 + 短い英語スラッグ)
    ├── brief.md         # 指示書(メインセッションが書く)
    ├── report.md        # 実装結果(implementer が書く)
    └── review.md        # レビュー記録(reviewer がラウンドごとに追記)
```

書式はこのスキルの templates/ にある [brief.md](templates/brief.md) / [report.md](templates/report.md) / [review.md](templates/review.md) / [STATUS.md](templates/STATUS.md) に従う。

## タスクの状態遷移

```
実装中 → レビュー中 → 完了
           ↓ NG
          差戻 → レビュー中 (修正後に再レビュー。OK が出るまで繰り返し)
```

## セッション継続の原則(重要)

タスク完了までコンテキストを失わないよう、**1 タスクにつき implementer と reviewer をそれぞれ 1 回だけ起動し、以後は SendMessage で同じエージェントに続きを依頼する**。

- 起動した各エージェントの ID を STATUS.md のエージェント列に記録する
- 差戻時: 新しいエージェントを起動せず、既存 implementer に SendMessage(「review.md の Round N の指摘に対応して report.md を更新して」)
- 再レビュー時: 既存 reviewer に SendMessage(「修正されたので再レビューして review.md に Round N+1 を追記して」)
- SendMessage が失敗した(エージェントが失われた)場合のみ新規起動する。brief / report / review がファイルにあるため、新しいエージェントでも文脈を復元できる

## 手順

1. **状況把握**: tasks/STATUS.md を読む(なければ templates/STATUS.md から作る)
2. **起票**: 次の ID を採番(tasks/ の既存最大値+1)してフォルダを作り、templates/brief.md の書式で brief.md を書く。brief は自己完結させる(サブエージェントはこの会話を知らない前提で、目的・対象ファイル・完了条件・制約参照を明記)。事前調査が必要なら起票前に標準 Explore サブエージェント(model: sonnet)で調べ、結果を brief に反映する
3. **実装**: STATUS.md を「実装中」にし、implementer を起動する。プロンプトは短く:
   > tasks/T001-xxx/ の brief.md を読んでタスクを実行し、同フォルダに report.md を書いてください。
   brief の内容をプロンプトに貼り直さない。独立した複数タスクは並行起動してよい
4. **レビュー**: report.md ができたら STATUS.md を「レビュー中」にし、reviewer を起動する:
   > tasks/T001-xxx/ の brief.md と report.md を読んで実装をレビューし、同フォルダの review.md に記録してください。
5. **判定**:
   - NG → STATUS.md を「差戻」にし、既存 implementer に SendMessage で修正依頼 → 修正後「レビュー中」に戻し、既存 reviewer に SendMessage で再レビュー依頼
   - OK → STATUS.md で「完了」に移動し、**タスク単位コミット**(下記)を行ってから、ユーザに要約を報告する

## タスク単位コミット(必須)

タスクがレビュー OK でクローズしたら、**メインセッションがその場でコミットする**(次のタスクを始める前に)。

- 対象: そのタスクの変更一式(src / tests / tools / docs)+ タスクフォルダ(brief / report / review)+ STATUS.md
- メッセージ: 1 行目は `T0xx: <タスクタイトル>`。本文にレビューラウンド数とテスト件数を 1〜2 行で
- タスクに先立つ設計改訂(docs)や brief 作成は、そのタスクのコミットに含めてよい
- push はユーザの指示があるときに行う
- サブエージェントは従来どおりコミットしない(コミットは常にメインセッションの責務)

## 委任の原則

- **brief.md がすべて**: サブエージェントに渡したい文脈は、プロンプトではなく brief.md に書く(差戻のような差分指示は review.md を指す)
- reviewer にはコードレビューだけでなく動作確認(tools\test.ps1・tools\itest.ps1 の実行、必要ならアプリ起動+ tools\dump-ui.ps1 / tools\screenshot.ps1)まで求める
- コード探索・広範囲の調査は標準の Explore サブエージェントに任せる。その際 model: sonnet(Sonnet 5)を明示的に指定する
- implementer / reviewer のモデルは各エージェント定義(.claude/agents/)で Sonnet 5 を指定済み。呼び出し時に指定し直さない
- report.md の「未解決・申し送り」は、後続タスクの brief に引き継ぐ
