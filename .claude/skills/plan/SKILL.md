---
name: plan
description: 業務計画書（または点検計画書・調査計画書）の下書きを作るときに使う。「業務計画書を作って」「計画書の下書き」などの依頼で使う。
---

# 業務計画書の作成

1. 対象の業務フォルダを確認する（`projects/` 内。複数あれば利用者に聞く）。
2. `python -m kenkon ledger <業務フォルダ>` を実行する。エラーがあれば `ledger-extractor` で直してから進む。
3. 参考報告書（`projects/_参考報告書/<業務区分>/`）に報告書（PDF・Word・Excel）があって `目次.md` がない・古いときは、`python -m kenkon references` を実行してから任せる（参考にした章は `drafts/参考にした報告書.md` に残る）。
   利用者が参考の業務計画書をテンプレートにしたいと言ったときは、`python -m kenkon outline <業務フォルダ> --doc 業務計画書` でひな形（`drafts/業務計画書.md`。見出しと [要確認] だけ）を作ってから任せる。既にある下書きは書き換えない。
4. 業務区分に応じて任せる。
   - 設計：`plan-writer`
   - 橋梁点検：`plan-writer`（点検計画書として。`standards/bridge/` も読ませる）
   - 環境調査：`env-surveyor`（調査計画書）
5. `output/` のWordと、`[要確認]` の一覧を利用者に伝える。Wordには「下書き」と表示されていることを伝える。
