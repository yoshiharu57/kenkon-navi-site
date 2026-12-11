# 建コンナビ 社内サーバー（Windows Server）導入手順

社内LANのブラウザから使う「建コンナビ」の画面を、会社の Windows Server で動かす手順である。

## このサーバーがすること・しないこと

| する（プログラムで処理） | しない |
|---|---|
| 業務フォルダの登録・資料のアップロード・ダウンロード | **AIによる文章作成**（サーバーはインターネット上のAIに接続しない） |
| 業務台帳の入力と検証（栃木県 共通仕様書 第1107・1109条の体制チェックなど） | 健全性の診断・照査の合否などの技術的な判断 |
| 数量計算書（Excel）、点検調書 様式1〜3（Excel）、確認種リスト（Excel）の作成 | |
| 下書き（Markdown）からWord（表紙・下書き表示つき）の作成 | |
| 整合チェック（台帳と書類の業務名・日付・数量・用語） | |
| ログイン、業務ごとの閲覧制限、操作記録 | |

文章の下書きは、各自のパソコンの Claude Code（専門AI担当）で作り、`drafts/` にアップロードする。

## 必要なもの

- Windows Server 2019 以降（Windows 10/11 でも可）
- Python 3.11 以上（https://www.python.org/ から入手。「py ランチャー」を含めてインストールする）
- インストール時のみ、ライブラリ取得のため pypi.org へ接続できること
- このリポジトリ一式（例：`C:\kenkon-navi-site`）

## インストール

管理者権限の PowerShell で実行する。

```powershell
cd C:\kenkon-navi-site
powershell -ExecutionPolicy Bypass -File deploy\windows\install.ps1 -DataDir D:\kenkon-data -Port 8080
```

- 途中で最初の管理者（ログイン名 `admin`）のパスワードを聞かれる（10文字以上）。
- 完了すると、Windows 起動時に自動で動くタスク `KenkonNavi` が登録される。
- ファイアウォールは **社内LAN（ローカルサブネット）からだけ** 接続を許可する。インターネットには公開しない。
- 社内のパソコンのブラウザで `http://サーバー名:8080/` を開く。

## 利用者の登録

管理者でログインし、画面上部の「利用者管理」から追加する。退職・異動した人は「無効にする」（操作記録を残すため削除はしない）。
サーバー上で登録することもできる。

```powershell
$env:KENKON_DATA_DIR = "D:\kenkon-data"
.\.venv\Scripts\python.exe -m kenkon adduser yamada --display "山田 一郎"
```

## 守秘（共通仕様書 第1130条）への対応

- 業務を開けるのは、その業務の担当者に登録された人と管理者だけ（業務組織計画に記載した人だけを登録する）。
- ログイン・閲覧拒否・アップロード・ダウンロード・Word作成などはすべて「操作記録」に残る。
- データフォルダは Administrators と SYSTEM だけがアクセスできるように設定される。
- 業務フォルダのZIPをダウンロードできるが、社外のサービスにアップロードしない。

## HTTPS（推奨）

社内の証明書（社内CAで発行したもの）がある場合は、PEM形式の証明書と鍵を指定する。

```powershell
powershell -ExecutionPolicy Bypass -File deploy\windows\install.ps1 -DataDir D:\kenkon-data -Cert C:\certs\kenkon.pem -Key C:\certs\kenkon-key.pem
```

IIS などのリバースプロキシで HTTPS 化してもよい。その場合は `--host 127.0.0.1` で起動し、IIS から転送する。

## バックアップ

`D:\kenkon-data`（業務フォルダ・利用者・操作記録）をバックアップする。例：毎日 NAS に30世代。

```powershell
powershell -ExecutionPolicy Bypass -File deploy\windows\backup.ps1 -Dest \\NAS\backup\kenkon -Keep 30
```

## 更新・停止

- 更新：リポジトリを新しい版に差し替え、`.\.venv\Scripts\python.exe -m pip install -r requirements.txt` の後、タスク `KenkonNavi` を再起動する。
- 停止と登録解除：`deploy\windows\uninstall.ps1`（データフォルダは残る）。

## 困ったとき

| 症状 | 確認すること |
|---|---|
| ブラウザで開けない | タスク `KenkonNavi` が実行中か、ファイアウォール規則 `KenkonNavi`、ポート番号 |
| 「画面の有効期限が切れました」 | ログインし直す（10時間でログインが切れる） |
| 業務が一覧に出ない | 管理者に担当者として登録してもらう |
| 管理者のパスワードを忘れた | サーバーで `adduser` を使い別の管理者を登録し、画面から再設定する |
