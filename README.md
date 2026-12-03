# 建コンナビ — 建設コンサルタント業務の Claude Code 支援システム

技術報告書・申請書・技術提案書の作成を、**条件整理 → データ整理 → 本文執筆**の型で加速する、当社の Claude Code 業務環境です。
守秘義務・技術士法・AI倫理に配慮した運用（機密語の外部検索ブロック、納品フォルダの書き込み禁止、推測の可視化）を組み込んでいます。

## できること
| 業務 | コマンド | 担当 Subagent | 成果物 |
|---|---|---|---|
| 業務フォルダ作成 | `/new-project 2026-012 業務名 道路 〇〇県` | — | `projects/2026-012_業務名/` |
| 条件整理 | `/conditions 2026-012` | data-organizer | `04_検討/01_条件整理表.md` |
| 現地調査の整理 | `/field-survey 2026-012 20261203` | field-survey-organizer | 調査結果整理表・写真台帳 |
| 報告書ドラフト | `/report-draft 2026-012 第3章` | report-drafter | `05_報告書/第3章_*.md` |
| 申請書 | `/application 2026-012 06_申請書/様式.md` | application-writer | 項目表・記載案（字数判定付き） |
| 技術提案書 | `/proposal 公告番号_案件名` | proposal-writer | 評価基準対応表・原稿・自己採点 |
| 打合せ確認シート | `/meeting-sheet 2026-012 20261210 第2回` | meeting-assistant | `01_打合せ/*_確認シート.md` |
| 議事録 | `/minutes 2026-012 01_打合せ/メモ.md` | meeting-assistant | `01_打合せ/*_議事録.md` |
| 照査支援 | `/review 2026-012` | quality-reviewer | `90_照査/*_照査記録.md` |

## はじめ方
1. `docs/01_導入ガイド.md` に従って Claude Code・Python・pandoc を導入
2. このリポジトリで `claude` を起動
3. 研修用の架空業務で試す：`/review SAMPLE-0000`
4. 新人・スタッフは `docs/07_教育カリキュラム.md`（20日）で習得

スタッフ向けポータル（プロンプト50選の検索・コピー）：`site/index.html` をブラウザで開く。

## 構成
```
CLAUDE.md                 第2層：事務所全体ルール（守秘・文体・作業の型）
domains/                  第3層：分野別ルール（道路・橋梁・河川砂防・上下水道・地質土質・都市計画）
projects/_template/       第4層：業務個別ルールの雛形＋業務番号フォルダ構成
projects/SAMPLE-0000_*/   研修用の架空業務
proposals/_template/      技術提案書の案件フォルダ雛形
.claude/agents/           専門 Subagent 7種
.claude/commands/         スラッシュコマンド 9種
.claude/settings.json     権限（納品フォルダ書込禁止・外部送信禁止）とフック
tools/                    字数チェック・表記チェック・業務フォルダ作成・Word出力・フック
templates/                条件整理表・報告書構成・申請書・評価基準対応表・確認シート・議事録・調査メモ・個人版CLAUDE.md
knowledge/                表記ルール・標準文例・技術者/実績一覧
prompts/                  プロンプト50選（prompts.json が原本）
docs/                     導入・フォルダ設計・業務フロー・4階層設計・MCP・AI利用規程・教育・収益戦略
ops/                      効果測定ログと集計
site/                     スタッフ向けポータル
tests/                    ツールの単体テスト
```

## ドキュメント
| No | 文書 | 内容 |
|---|---|---|
| 01 | [導入ガイド](docs/01_導入ガイド.md) | 契約プランの選び方、インストール、業務データの置き場所 |
| 02 | [フォルダ設計](docs/02_フォルダ設計.md) | 業務番号ベースのフォルダと命名規則 |
| 03 | [業務フロー](docs/03_業務フロー.md) | 報告書を3分の1にする型、申請書・提案書・現地調査・打合せ |
| 04 | [CLAUDE.md 4階層設計](docs/04_CLAUDE.md_4階層設計.md) | 事務所の流儀をAIに持たせる |
| 05 | [MCP連携ガイド](docs/05_MCP連携ガイド.md) | 外部連携の原則と審査チェックリスト |
| 06 | [AI利用規程](docs/06_AI利用規程.md) | 守秘義務・技術士法・AI倫理 |
| 07 | [教育カリキュラム](docs/07_教育カリキュラム.md) | 展開4フェーズと20日カリキュラム |
| 08 | [生産性と収益戦略](docs/08_生産性と収益戦略.md) | 効果測定、件数増・単価アップ、今後の方向性 |

## 導入時に記入すること
`【要記入】` で検索して埋める：`CLAUDE.md`（社名・登録部門・AI利用責任者）、`config/機密語_共通.txt`、`knowledge/技術者・実績一覧.md`、`docs/06_AI利用規程.md`、`docs/08_生産性と収益戦略.md`（方針）。

## メンテナンス
- プロンプトを追加・修正したら：`python3 tools/build_prompts.py`
- ツールを修正したら：`python3 -m unittest discover -s tests`
- **業務データは絶対にコミットしない**（`.gitignore` で `projects/` `proposals/` の中身を除外済み）
