# 建コンナビ：建設コンサルタント業務AI補助システム（フェーズ1）

設計業務・橋梁点検・環境調査の書類づくりを、AI（Claude Code）で補助する仕組みです。
**AIが下書きを作り、技術者が判断して仕上げる**ことを基本にしています。

- 基準：栃木県業務委託共通仕様書（令和2(2020)年度版、令和3年4月一部改訂）（`standards/tochigi/`、原本PDF・打合せ簿様式を同梱）
- 橋梁点検：道路橋定期点検要領（技術的助言の解説・運用標準）令和6年3月 国土交通省道路局（`standards/bridge/`、原本PDFと国交省の点検記録様式 Excel を同梱）

## できること

| 業務 | AIの担当 | ツールの出力 |
|---|---|---|
| 共通 | 設計書・特記仕様書から**業務台帳**を作る | 台帳の検証結果 |
| 設計 | 業務計画書、現地踏査報告書、報告書の下書き | Word（下書き表示つき） |
| 設計 | 図面から寸法を読み取り、数量計算データを作る | **数量計算書**（Excel：総括表・明細、計算式・代入式・根拠図面つき）、**数量集計表**（業務全体を工種別・区間別に合計） |
| 照査 | 整合チェック、照査チェックリストの下書き | 照査チェック結果（台帳との不一致、記載漏れ、用語・単位の表記ゆれ） |
| 橋梁点検 | 状態の記録の整理、技術的な評価（A/B/C）・特定事象・区分・措置方針の案 | **点検調書（下書き）**（Excel：要領の様式1〜3に準じた構成＋確認事項）、**国交省の点検記録様式1〜3**（道路橋データベース登録用 Excel に差し込み。区分・評価は技術者の確定値だけ）、**点検結果総括表**（複数橋の一覧と区分ごとの橋数、前回点検との比較。橋梁一覧 CSV から橋ごとの点検データを作る） |
| 環境調査 | 調査計画、確認種の整理 | **確認種リスト**（Excel：確認種、季節別集計、重要種一覧） |

## AIに任せない3つのこと

1. **数値はプログラムで計算する**：数量はAIが暗算せず、`kenkon` が10進数で計算します。計算過程はExcelに残ります。
2. **技術的な判断は技術者が行う**：健全性の診断（I〜IV）の確定、設計条件の決定、照査の合否は技術者が行います。AIの出力には「下書き」と表示されます。
3. **発注者の資料を外に出さない**：業務フォルダ（`projects/`）はGitに入りません。

## はじめ方

### 準備（1回だけ）

1. Claude Code をインストールする
2. このリポジトリを取得し、フォルダで `pip install -r requirements.txt` を実行する
3. `standards/company/company.json` に会社名を入れる
4. 基準の原本PDFは `standards/*/原本/` に同梱済み。改定があれば差し替え、要点ファイル（`*.md`）も更新する。県管理橋で県独自の点検要領を使う場合は `standards/bridge/原本/` に追加する
5. 重要種リスト `standards/environment/redlist.csv` は栃木県版レッドリスト（第4次／2023年版）から作成済み（1562件、出典は `redlist_出典.md`）。県が改訂したら、県のサイトの Excel を `standards/environment/原本/` に置き、`python -m kenkon redlist <フォルダ>` で作り直す

### 業務の進め方

Claude Code を起動し、ふだんの言葉で依頼します。

```
新規業務を登録して。業務番号 R8-123、○○線道路詳細設計業務委託、設計業務です。
→ projects/ に業務フォルダができる。特記仕様書などを input/ に入れる

特記仕様書から業務台帳を作って
業務計画書を作って
踏査メモと写真から現地踏査報告書を作って
図面No.12〜14から掘削の数量計算をして
照査前のチェックをして
サンプル橋の点検調書を作って
```

よく使う手順は、スラッシュコマンドでも呼び出せます：`/new-project`、`/plan`、`/bridge-report`、`/check`

### コマンドで直接使う場合

```bash
python -m kenkon new R8-123 ○○線道路詳細設計業務委託 --type 設計   # 業務フォルダを作る
python -m kenkon extract projects/<業務フォルダ>                      # PDF・Word（.docx）・Excel（.xlsx）からテキストを取り出す
python -m kenkon ledgerread projects/<業務フォルダ>                   # 設計書・特記仕様書・契約書から業務台帳の値の候補を読み取る（台帳は書き換えない）
python -m kenkon ledger  projects/<業務フォルダ>                      # 業務台帳を検証
python -m kenkon docx    projects/<業務フォルダ> drafts/業務計画書.md --title 業務計画書
python -m kenkon schedule projects/<業務フォルダ> [--final]           # 業務工程表（schedule/工程表.yaml、旬単位のExcelと計画書用の月単位の表）
python -m kenkon quantity projects/<業務フォルダ>                     # 数量計算書（ファイルごと）と数量集計表（業務全体）
python -m kenkon parts                                              # 数量計算の部品（よく使う式）の一覧
python -m kenkon bridge  projects/<業務フォルダ> [--final]            # 点検調書（下書き）・国交省の点検記録様式1〜3（1橋ごと）と点検結果総括表
python -m kenkon bridgestatus projects/<業務フォルダ>                 # 橋ごとの点検の進み具合（点検予定日・実施日・記録・写真・区分の確定・様式の作成、前回から5年）
python -m kenkon env     projects/<業務フォルダ>                      # 確認種リストと重要種の照合（栃木県版レッドリスト2023）
python -m kenkon redlist <レッドリストのExcelのフォルダ>               # 重要種リスト（redlist.csv）を作り直す
python -m kenkon form    projects/<業務フォルダ> [差し込み定義] [--draft drafts/打合せ記録簿.md]  # 発注者の様式（Excel）に差し込む
python -m kenkon flow    projects/<業務フォルダ>                      # 業務のフローチャート（START から納品まで。照査・打合せつき）を作る
python -m kenkon compare projects/<業務フォルダ>                      # 比較検討の記録（1案1行）から比較表を作る（工事費の比率を計算）
python -m kenkon estimate projects/<業務フォルダ>                     # 概算工事費を作る（数量計算データの数量 × 協議した単価）
python -m kenkon construction projects/<業務フォルダ>                 # 施工計画書を作る（計画工程表の日数を計算する）
python -m kenkon improve projects/<業務フォルダ>                      # コスト縮減・新技術・生産性向上の検討の表を作る（縮減率を計算する）
python -m kenkon recycling projects/<業務フォルダ>                    # リサイクル計画書を作る（計と利用率を計算する）
python -m kenkon siteinfo projects/<業務フォルダ>                     # 現況・法規制の整理を作る（出典・手続きの抜けを知らせる）
python -m kenkon specs projects/<業務フォルダ>                        # 設計諸元の一覧を作る（採用値と規定値を比べる）
python -m kenkon calcs projects/<業務フォルダ>                        # 計算結果の一覧を作る（計算値と許容値を比べる。計算書の PDF のページに値があるかも確かめる）
python -m kenkon obstacles projects/<業務フォルダ>                    # 支障物件・埋設物の一覧を作る（協議の抜けを知らせる）
python -m kenkon handover projects/<業務フォルダ>                     # 申し送り事項（今後の課題・留意事項）の一覧を作る
python -m kenkon survey projects/<業務フォルダ>                       # 現地踏査の記録（表と写真）から現地踏査報告書を作る
python -m kenkon emergency projects/<業務フォルダ>                    # 緊急時の連絡体制（連絡先の表と、事故発生からの連絡の順番の図）を作る
python -m kenkon locmap  projects/<業務フォルダ> input/設計書.pdf --page 3  # 設計書の PDF から位置図を切り出し（見出し・ページ番号は除く）、業務計画書・報告書の下書きに入れる
python -m kenkon captions projects/<業務フォルダ> [--style 図3.1] [--apply]  # 図・表の番号の形を選び、題のない表に題をつける
python -m kenkon photos  projects/<業務フォルダ> [--final]            # 写真台帳（photos/写真台帳.csv の順、A4縦に3枚）
python -m kenkon check   projects/<業務フォルダ>                      # 整合チェックと照査チェックリスト（Excel）。review/ の記入済みのものから記入を引き継ぐ。設計業務は、記録と本文の値の食い違いも知らせる
python -m kenkon delivery projects/<業務フォルダ>                     # 成果品の取りまとめ（下書き・[要確認]の残りを調べ、なければZIP）
python -m kenkon edelivery projects/<業務フォルダ>                    # 電子納品の事前確認（栃木県 電子納品運用ガイドライン 第11版。図面の SFC のレイヤ名・禁則文字・表題欄も）
python -m kenkon todo projects/<業務フォルダ>                         # 下書きに残っている [要確認] の一覧表（書類・章節・何をすれば消えるか・もとの記録。担当などの記入を引き継ぐ。output/要確認の一覧.xlsx）
python -m kenkon tables projects/<業務フォルダ>                       # 表の差し込みの確認（〔設計条件〕〔業務工程表〕などが Word でどんな表になるか。output/表の差し込みの確認.md）
python -m kenkon report projects/<業務フォルダ>                       # 報告書のとりまとめ（drafts/報告書_第n章*.md を順につなぎ、表紙・目次・ページ番号つきWord）
python -m kenkon monthly projects/<業務フォルダ> [--month 2026-10]     # 履行状況報告書（工程表から予定の進捗率を計算。実績は drafts/履行状況.csv に技術者が記入）
python -m kenkon changes projects/<業務フォルダ>                      # 業務内容の変更対比表（当初と変更の数量・増減。drafts/業務内容の変更.csv に記入）
python -m kenkon extension projects/<業務フォルダ>                    # 履行期間の変更（延長理由書と変更工程表。drafts/履行期間の変更.yaml に記入）
python -m kenkon sitework projects/<業務フォルダ>                     # 現地作業の管理表（休日等・夜間作業の届出、身分証明書の返却期限。drafts/現地作業.csv・身分証明書.csv に記録）
python -m kenkon plancheck projects/<業務フォルダ>                    # 業務計画書の下書きの記載事項チェック（第1112条の11項目・個人情報・安全・流出防止・照査計画・台帳と同じ氏名など。設計種別・調査種別に当たる業務内容は、その条の業務内容の項目と条の番号）
python -m kenkon submittals projects/<業務フォルダ>                   # 提出書類の管理簿（業務計画書・着手・テクリス登録・成果品の期限を計算。部分使用同意書（第1127条）・成果品の公表の承諾・第三者の権利の補償交渉の承諾（第1129条）は起きたときに行を足す。提出日は drafts/提出書類管理簿.csv に記録）
python -m kenkon completion projects/<業務フォルダ>                   # 完了検査の準備表（成果品と管理状況の記録がそろっているか。第1117条・第1119条）
python -m kenkon repairs projects/<業務フォルダ>                      # 修補の管理表（検査職員の修補の指示・期限・完了の確認。第1120条。記録は drafts/修補の記録.csv）
python -m kenkon subcontract projects/<業務フォルダ>                  # 再委託の管理表（区分・発注者の承諾・書面の契約・業務委託料に対する割合。第1128条。記録は drafts/再委託.csv）
python -m kenkon liaison projects/<業務フォルダ>                      # 関係官公庁・地元関係者との協議記録（監督職員への報告・承諾。第1114条・第1115条。記録は drafts/関係者との協議.csv）
python -m kenkon incidents projects/<業務フォルダ>                    # 事故・臨機の措置・一時中止・不当介入の記録と屋外作業の安全確認表（第1124条・第1132条・第1133条・第1137条。記録は drafts/事故・中止等の記録.csv）
python -m kenkon privacy projects/<業務フォルダ>                      # 個人情報の管理台帳（資料の複製・承諾・返却等、従事者への周知。第1131条。記録は drafts/個人情報管理台帳.csv・個人情報_周知.csv）
python -m kenkon outline projects/<業務フォルダ> [--doc 報告書|業務計画書] [--ref 設計/参考A] [--file 報告書.pdf] [--force]  # 参考報告書の章・節の見出しから報告書の章立てと章ごとの下書きのひな形（見出しと [要確認] だけ。本文は写さない）を作る。特記仕様書（なければ共通仕様書の各条の標準）の業務内容と章立てを比べる。--doc 業務計画書 は drafts/業務計画書.md（第1112条の記載事項がなければ補う。参考報告書に業務計画書に当たる章がなければほかの参考報告書から探し、なければ標準のひな形）。参考報告書が Word なら本文を消した書式の見本（書式/報告書.docx）も作る
python -m kenkon wordstyle projects/<業務フォルダ> [--doc 報告書|業務計画書] [--file 報告書.docx | --source 会社の書式.docx] [--force]  # 書式の見本（用紙・余白・スタイル・ページ番号と表紙。表紙の業務名・発注者などは今回の業務台帳の値にする。--no-cover で表紙なし）を作る。report・docx がその書式で Word を作る
python -m kenkon references [--force]                                 # 参考報告書（過去の業務の報告書 PDF・Word・Excel。projects/_参考報告書/<種類>/<業務>/）を章ごとの文字・目次・写さない言葉にする（check が下書きに残った写さない言葉と、参考報告書の本文の40文字以上の写しを知らせる）
python -m kenkon references --reviewed 設計/参考A --by 氏名          # 写さない言葉を技術者が見直したと記録する（後で言葉が変わると知らせる。画面の「写さない言葉を見直す」の「見直した」と同じ）
python -m kenkon references --allow "氏名" [--allow ...]             # 社内の人の氏名などを写してよい言葉に足し、各参考報告書の写さない言葉の同じ行を消す（画面の「写してよい言葉を編集する」と同じ）
python -m kenkon carry projects/<業務フォルダ> projects/<前の業務> [--pick 1,3]  # 前の業務から、体制・使う機器・技術基準・緊急時の連絡先・発注者の様式を選んで写す（日付は写さない。画面は「前の業務から写す」）
python -m kenkon ocr projects/<業務フォルダ> [--file input/設計書.pdf] [--pages 1-8]  # 文字のないスキャンのページを、このパソコンの Tesseract で読み取る（外に送らない。読み違いがある）
python -m kenkon search 打合せ 着手時 [--project projects/<業務フォルダ>] [--references]  # 言葉でさがす（発注者資料・台帳・下書き・記録、作った Word・Excel・PDF、基準の要点と原本、参考報告書のページ・行。画面は「言葉でさがす」）
python -m kenkon kinds [--kind 設計] [--out 設計種別・調査種別の一覧.xlsx]   # 道路編・河川編の設計種別ごとの業務内容・設計概要書の項目・標準の貸与資料・成果品一覧表と、環境影響評価・河川水辺環境調査の調査種別ごとの業務内容・条文が求めることの一覧（roadwork・deliverables が使う写し。画面は「基準の要点」→「設計種別・調査種別の一覧」）
python -m kenkon articles [--kind 設計] [--out 条文の対応表.xlsx]       # 共通仕様書の条文ごとに、建コンナビで見ること・コマンド・技術者が行うことの対応表（standards/tochigi/条文の対応表.yaml。画面は「基準の要点」→「条文の対応表」）
python -m kenkon staff [--days 90]                                    # 技術者の配置（業務ごとの体制）と資格の有効期限。会社の技術者名簿は projects/技術者名簿.csv。橋梁点検は点検データの定期点検者と道路橋に関する資格（道路橋定期点検要領 3.）も見る
python -m kenkon deadlines [--days 30]                               # すべての業務の期限の一覧（過ぎたもの・近いもの）。期限一覧.xlsx と予定表に取り込める 期限一覧.ics も出す
python -m kenkon planchange projects/<業務フォルダ>                   # 提出した業務計画書から業務台帳が変わった項目（変更業務計画書。drafts/変更業務計画書.csv に提出・判断を記録）
python -m kenkon sensitive projects/<業務フォルダ>                   # 重要種の位置の確認（公開版＝ファイル名に「公開」の文書に、重要種の確認地点・座標が出ていないか。一覧は取扱注意）
python -m kenkon envplan projects/<業務フォルダ>                     # 環境調査の調査計画と実施状況（drafts/調査計画.csv と確認記録 env/observations.csv の突き合わせ）
python -m kenkon infosec projects/<業務フォルダ>                     # 行政情報の流出防止対策の記録（使うパソコン・記録媒体、重要情報の移送、社員等への周知。第1136条）
python -m kenkon results projects/<業務フォルダ>                     # 環境調査・橋梁点検の報告書の章の下書きが調査業務の成果（第1210条：特記仕様書の調査項目への対応、現地の状況を示す写真、理論・公式・文献の明記、成果品の構成）に沿っているかを言葉とファイルの有無で確かめる
python -m kenkon roadwork projects/<業務フォルダ>                    # 設計業務の業務内容の設計種別から、道路編 第6403条〜第6432条・地下構造物設計 第6503条〜第6516条・地下駐車場 第6603条〜第6610条・トンネル設計 第6703条〜第6715条・橋梁設計 第6803条〜第6810条・河川編 第2303条〜第2322条の業務内容（設計計画・現地踏査・…・照査・報告書作成）・設計概要書の項目・標準の貸与資料（standards/design/道路設計_業務内容.yaml・河川構造物設計_業務内容.yaml）を一覧にし、下書き・記録のファイル・貸与資料管理簿にあるかを確かめる（言葉の有無だけの目安）。環境調査の業務では、河川編 第2111条〜第2121条（河川水辺環境調査。standards/environment/河川水辺環境調査_業務内容.yaml）の調査種別（魚類調査・底生動物調査など）ごとの業務内容と、条文が求めること（基本調査マニュアル・学識経験者の助言・現地調査計画の承諾・入出力システム・標本の提出）を一覧にする（output/調査種別の業務内容の確認.xlsx）。環境影響評価（道路編 第6101条〜第6110条・河川編 第2102条〜第2110条。standards/environment/環境影響評価_道路編_業務内容.yaml・環境影響評価_河川編_業務内容.yaml）の配慮書・方法書・準備書・評価書などの業務内容、技術指針省令への準拠と成果品（表6.1.1・表2.1.1）も同じ一覧で確かめる
python -m kenkon deliverables projects/<業務フォルダ>                # 設計業務の業務内容（道路詳細設計・一般構造物詳細設計・護岸詳細設計など）から成果品一覧表（道路編 第6433条 表6.4.1〜6.4.8、地下構造物設計は第6517条 表6.5.1〜6.5.12、地下駐車場は第6611条 表6.6.1、トンネル設計は第6716条 表6.7.1〜6.7.10、河川編 第2323条 表2.3.1・2.3.2、橋梁設計は第6811条 表6.8.1〜6.8.3。standards/design/道路設計_成果品一覧表.yaml）の図面・計算書と縮尺を一覧にし、成果品の構成・ファイル名と照らし合わせる（図面が SFC・SFZ なら縮尺の文字を読んで表の縮尺と比べる）
python -m kenkon eco projects/<業務フォルダ>                         # 設計業務の環境配慮（エコマテリアル・現場発生材、グリーン購入、建設リサイクル、建設汚泥。第1212条）と維持管理への配慮（第1213条）の検討一覧（drafts/環境配慮・維持管理の検討.csv。検討の内容・対象外の理由・協議日は技術者が書く）
python -m kenkon conditions projects/<業務フォルダ>                  # 設計条件（設計。第1209条）・調査条件（環境調査・橋梁点検。第1207条。drafts/調査条件.csv）の一覧と監督職員の承諾（現地踏査・資料収集の調査対象項目と貸与資料との相違、解析方法・特殊な工法・計算プログラム・新技術、リサイクル計画書など。第1209条。drafts/設計条件.csv に記録）
python -m kenkon basis projects/<業務フォルダ>                        # 使用する技術基準の一覧（監督職員の承諾の記録。drafts/使用する技術基準.csv に記録）
python -m kenkon thirdparty projects/<業務フォルダ>                  # 第三者被害のおそれと応急措置の記録（橋梁点検。drafts/第三者被害の記録.csv に記録。区分（案）IV の橋の報告の確認）
python -m kenkon inquiries projects/<業務フォルダ>                   # 質疑応答の記録（質問・問合せと回答までの日数。ワンデーレスポンス。設計図書の点検と疑義の報告・指示（第1105条第2項）。drafts/質疑応答.csv に記録）
python -m kenkon loans projects/<業務フォルダ>                        # 貸与資料管理簿（受領から返却・消去まで、守秘義務の資料の複写・損傷の修復・着手後の貸与。第1113条・第1130条。drafts/貸与資料管理簿.csv に記録）
python -m kenkon meetings projects/<業務フォルダ>                     # 打合せの協議・指示事項の処理一覧（drafts/協議事項一覧.csv に対応状況を書く）
python -m kenkon status projects/<業務フォルダ>                       # 業務の進み具合（手順ごとの 済／要確認／未、次に使うボタン、期限）
python -m kenkon review  projects/<業務フォルダ> [--stage 2] [--final] # 照査報告書（記入済みの照査チェックリストを集計、Word）
```

画面で書いた下書き・記録・業務台帳は、業務の画面の「変更の履歴」で前の内容と見比べて戻せます（業務フォルダの `.history/`。発注者資料・写真・Word・Excel は対象外）。

画面では、上の「使い方」から練習用の業務（架空の見本の写し。設計・橋梁点検・環境調査）を利用者ごとに作り、手順を見ながら試せます（期限の一覧・技術者の配置には出ません。もとは `samples/` と `samples/_練習/`、手順は `kenkon/practice.py`）。

`samples/` に架空の業務（設計・橋梁点検・環境調査）があるので、試しに動かせます。

```bash
python -m kenkon quantity samples/design
python -m kenkon bridge samples/bridge
python -m kenkon env samples/env
```

## フォルダ構成

```
CLAUDE.md                 会社全体のルール（レベル1）
standards/
  company/                会社名、用語統一表（terms.csv）、文例集、参考報告書の使い方
  tochigi/                栃木県 業務委託共通仕様書の要点（レベル2）
  design/ bridge/ environment/   業種別の要点（レベル3）
.claude/agents/           専門AI担当（8名）
.claude/skills/           よく使う手順（スラッシュコマンド）
templates/project/        業務フォルダのひな形
kenkon/                   ツール本体（Python）
samples/                  架空の業務サンプル
tests/                    テスト（python -m pytest）
projects/                 実際の業務フォルダ（Gitの管理対象外）。_参考報告書/ に過去の業務の報告書（PDF・Word・Excel）
```

## 今後の予定

- フェーズ2：数量計算の部品（土工・擁壁・舗装）… 対応済み（`python -m kenkon parts`、画面の「数量計算の部品」）。照査チェックリスト … 対応済み（`python -m kenkon check` で `output/照査チェックリスト.xlsx`、標準項目は `standards/company/checklist.yaml`）。発注者指定様式 … 対応済み（`python -m kenkon form`。発注者の様式（.xlsx）と差し込み定義（YAML）で、台帳・数量・点検データ・下書きの値をセルに書き込む。栃木県の打合せ簿（様式総－1）の定義を同梱、書き方は `templates/project/form_sample.yaml`）
- フェーズ3：ブラウザからアップロードするだけで使える社内向け画面 … 対応済み（下記「社内サーバー」）

## 社内サーバー（ブラウザ画面）

会社の Windows Server で動かし、社内LANのブラウザから使える画面を用意している（AIは使わず、計算・様式・チェックだけを行う）。
導入手順は [deploy/windows/README.md](deploy/windows/README.md) を参照。

```bash
python -m kenkon adduser admin --admin      # 最初の管理者を登録
python -m kenkon serve --host 0.0.0.0 --port 8080
```

業務の画面の「光AIで下書きを作る」で、光AI（社外の生成AIサービス）に貼り付ける指示文を作り、回答を drafts/ に貼り戻せる（伏せ字の自動復元つき）。書類「ひな形の [要確認] を埋める」は、参考報告書の章立てから作ったひな形（drafts/）を1つ選んで指示文に入れ、見出しと表の形を変えずに [要確認] を資料から埋めるよう求める（回答は同じファイル名で上書き保存する）。資料を選ばなければ、ひな形の「今回の資料の手がかり」のページを資料として入れる。

業務名・履行期間・発注者などを1つずつ書く節は、`〔業務概要：履行期間〕` のように項目を書くと業務台帳の値だけが入る。`〔調査計画：地点〕` は調査計画の地点だけの表、`〔現地踏査：写真〕` は踏査の写真だけになる。

業務の画面の「いま行うこと」には、要確認の手順と、まだの手順のうち時期の早いものが出る（時期は目安。残りは「すべての手順」を開く）。ボタンは目的ごとにまとめてあり、まとまりを押すと開く（開いたかどうかはブラウザが覚える）。「やりたいことの言葉でさがす」に「工事費」などと書くと、当たるボタンだけが出る。ボタンの下の「書くところ」から、そのボタンが使う記録の表を開ける。

記録の表（提出書類・現地作業・設計条件・協議など）は、業務の画面の「記録の表に書く」から画面の表で書ける（Excel からの貼り付けも可）。業務工程表の日付と、橋梁点検の点検データ（橋ごと）、数量計算の式と値、環境調査の確認記録、成果品の構成、電子納品の準備、履行期間の変更も画面で書ける。写真台帳は写真を見ながら書ける。発注者の様式への差し込みは、様式の見取り図を見ながら決められる。下書きの 〔写真：P001.jpg〕・〔図：位置図.png｜業務位置図〕 は Word で写真・図と題になる。下書きの [要確認] は「下書きの [要確認] を1件ずつ埋める」で、開いた一覧からその場所に書き込める。

データは環境変数 `KENKON_DATA_DIR`（省略時は `server-data/`、Git管理外）に保存する。
