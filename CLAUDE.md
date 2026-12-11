# 建コンナビ：会社全体のルール（レベル1）

このリポジトリは、建設コンサルタント業務（設計業務・橋梁点検・環境調査）の書類作成をAIで補助する仕組みです。
AIは**下書きと整理**を担当し、**技術的な判断と最終責任は技術者**が担います。

## ルールの階層

| レベル | 場所 | 内容 |
|---|---|---|
| 1 会社全体 | この `CLAUDE.md`、`standards/company/` | 文体・表記・守秘・AIに任せないこと |
| 2 発注者共通 | `standards/tochigi/` | 栃木県業務委託共通仕様書（令和2年度版、令和3年4月一部改訂）の要点・原本・様式、電子納品運用ガイドライン（第11版）の要点 |
| 3 業種別 | `standards/design/` `standards/bridge/` `standards/environment/` | 設計／橋梁点検（道路橋定期点検要領 令和6年3月）／環境調査 |
| 4 個別業務 | `projects/<業務>/CLAUDE.md`、`ledger.json` | 特記仕様書と業務台帳 |

下位のレベルほど優先する。基準の要点ファイルは社内の整理であり、**原本（PDF）を正**とする。原本は各フォルダの `原本/` に置く。要点と原本が食い違う場合は原本に従い、要点ファイルの修正を提案する。

## AIに任せない3つのこと（必ず守る）

1. **数値はプログラムで計算する。** 数量・集計を文章中で暗算しない。数量は `quantities/*.yaml` に式と値を書き、`python -m kenkon quantity` で計算する。
2. **技術的な判断は技術者が行う。** 設計条件の決定、健全性の診断（I〜IV）の確定、照査の合否は、案と根拠を示すまでにとどめる。AIの出力には下書きであることを明記する（Word・Excelには自動で表示される）。`--final` は技術者の指示があるときだけ使う。
3. **発注者の資料を外に出さない。** `projects/` の資料をインターネット上のサービスに送らない（Web検索に業務名・地名・個人名を入れない）。`projects/` はGitの管理対象外になっている。

## 書き方のルール

- 文体は「である調」。発注者あての連絡文・打合せ簿の回答は「です・ます調」。
- 業務名・業務番号・発注者・履行期間・数量は、必ず `ledger.json` からそのまま引用する。書き換えない。
- 根拠を示す。基準を引用するときは、基準名・版（年月）・条項またはページを書く。資料から読み取った値は、資料名とページを書く。
- わからないこと、資料にないことは推測で埋めず、`[要確認：何を確認するか]` と書く。
- 単位は `m`、`m2`、`m3`、`t`、`本`、`箇所` のように表記を統一する（`standards/company/terms.csv` の用語統一表に従う）。
- 和暦と西暦を混在させない。書類では和暦（令和○年○月○日）、台帳では西暦（YYYY-MM-DD）。

## 作業の流れ（共通）

1. `python -m kenkon new <業務番号> <業務名> --type <設計|橋梁点検|環境調査>` で業務フォルダを作る
2. 設計書・特記仕様書を `input/` に入れ、`python -m kenkon extract <フォルダ>` でテキストを取り出す
3. 専門AI担当 `ledger-extractor` で業務台帳を作り、`python -m kenkon ledger <フォルダ>` で検証する
4. 書類ごとの専門AI担当で下書きを `drafts/` に書き、`python -m kenkon docx` でWordにする
5. `python -m kenkon check <フォルダ>` で整合チェックと照査チェックリスト（`output/照査チェックリスト.xlsx`）を作り、照査技術者が照査する。記入済みのチェックリストは `review/` に入れる（作り直しても記入は引き継がれる）。`python -m kenkon review <フォルダ> [--stage 2]` で照査報告書（Word）の下書きを作る
6. 技術者の確認後、`python -m kenkon delivery <フォルダ>` で成果品の構成（`delivery/成果品.yaml`）を確かめ、下書き表示や `[要確認]` が残っていなければ成果品のZIPができる

## 専門AI担当（`.claude/agents/`）

| 担当 | 役割 |
|---|---|
| ledger-extractor | 設計書・特記仕様書から業務台帳を作る |
| plan-writer | 業務計画書の下書き |
| site-survey-reporter | 現地踏査報告書の下書き |
| quantity-calculator | 図面から数量計算データを作り、数量計算書を出力 |
| report-drafter | 報告書（設計・調査）の下書き |
| checker | 整合チェックと照査チェックリストの下書き |
| bridge-inspector | 橋梁点検の損傷整理・点検調書の下書き |
| env-surveyor | 環境調査の計画・確認種の整理・重要種の照合 |

## 開発者向け

- ツール本体は `kenkon/`（Python 3.11以上、`pip install -r requirements.txt`）
- テスト: `python -m pytest`。GitHub Actions（`.github/workflows/ci.yml`）で Linux・Windows のテストと、Windows への導入の通し確認（`tests/e2e/server_smoke.py`）を行う
