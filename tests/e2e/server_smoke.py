"""動いている社内サーバーに、ブラウザと同じ操作をして確かめる（CI の Windows での導入テスト用）。

    python tests/e2e/server_smoke.py --url http://127.0.0.1:8080 --user admin
    （パスワードは環境変数 KENKON_SMOKE_PASSWORD で渡す）

確かめること：ログイン、業務の登録（橋梁点検・設計）、ファイルのアップロード、
点検調書と国交省様式（写真の貼り付けを含む）、数量計算書、Word 化、整合チェック、ダウンロード（1件・ZIP）。
テスト用の業務を作るので、本番のサーバーでは使わない。
"""

from __future__ import annotations

import argparse
import csv
import io
import os
import re
import sys
import time
import zipfile
from pathlib import Path
from urllib.parse import unquote

import httpx

ROOT = Path(__file__).resolve().parents[2]
SAMPLE = ROOT / "samples" / "bridge"


def step(msg: str) -> None:
    print(f"- {msg}", flush=True)


def csrf(c: httpx.Client, url: str = "/") -> str:
    r = c.get(url)
    r.raise_for_status()
    return re.search(r'name="csrf" value="([0-9a-f]+)"', r.text).group(1)


def message(r: httpx.Response) -> str:
    """操作の結果（リダイレクト先の msg= / err=）を取り出す。"""
    loc = unquote(r.headers.get("location", ""))
    if "err=" in loc:
        raise AssertionError(f"エラーになりました: {loc}")
    return loc


def new_project(c: httpx.Client, number: str, name: str, kind: str) -> str:
    r = c.post("/projects", data={"csrf": csrf(c), "number": number, "name": name, "kind": kind})
    assert r.status_code == 303, r.text[:300]
    folder = unquote(r.headers["location"]).rsplit("/p/", 1)[-1].split("?")[0]
    step(f"業務を登録: {folder}")
    return folder


def upload(c: httpx.Client, folder: str, area: str, paths: list[Path]) -> None:
    files = [("files", (p.name, p.read_bytes())) for p in paths]
    r = c.post(f"/p/{folder}/upload", data={"csrf": csrf(c, f"/p/{folder}"), "area": area}, files=files)
    message(r)


def run(c: httpx.Client, folder: str, action: str, **data) -> str:
    r = c.post(f"/p/{folder}/run/{action}", data={"csrf": csrf(c, f"/p/{folder}"), **data})
    msg = message(r)
    step(f"{action}: {msg.split('msg=')[-1][:120]}")
    return msg


def download(c: httpx.Client, folder: str, rel: str) -> bytes:
    r = c.get(f"/p/{folder}/file", params={"path": rel})
    assert r.status_code == 200 and r.content[:2] == b"PK", f"{rel}: {r.status_code}"
    return r.content


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("--url", default="http://127.0.0.1:8080")
    ap.add_argument("--user", default="admin")
    ap.add_argument("--wait", type=int, default=90, help="サーバーの起動を待つ秒数")
    a = ap.parse_args()
    pw = os.environ.get("KENKON_SMOKE_PASSWORD")
    if not pw:
        print("環境変数 KENKON_SMOKE_PASSWORD にパスワードを入れてください", file=sys.stderr)
        return 2

    with httpx.Client(base_url=a.url, follow_redirects=False, timeout=60) as c:
        for _ in range(a.wait // 3):
            try:
                if c.get("/healthz").status_code == 200:
                    break
            except httpx.HTTPError:
                pass
            time.sleep(3)
        r = c.get("/healthz")
        assert r.status_code == 200, r.text
        step(f"healthz: {r.text.strip()}")

        r = c.post("/login", data={"username": a.user, "password": pw})
        assert r.status_code == 303 and r.headers["location"] == "/", f"ログインできません: {r.status_code}"
        step("ログイン")

        # 橋梁点検：点検調書と国交省様式（写真の貼り付けを含む）
        b = new_project(c, "CI-001", "サンプル橋点検", "橋梁点検")
        upload(c, b, "bridge", [SAMPLE / "bridge" / "inspection.yaml"])
        upload(c, b, "photos", sorted((SAMPLE / "photos").glob("*.jpg")))
        assert "点検結果総括表" in run(c, b, "bridge")
        data = download(c, b, "output/点検記録様式_サンプル橋.xlsx")
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            drawings = [n for n in z.namelist() if n.startswith("xl/drawings/kenkon_drawing")]
            media = [n for n in z.namelist() if n.startswith("xl/media/kenkon_")]
        assert drawings and len(media) == 6, (drawings, media)
        step(f"国交省様式：写真 {len(media)} 枚")
        msg = run(c, b, "thirdparty")
        assert "第三者被害・応急措置の記録.xlsx を作成しました（0件" in msg, msg
        step("第三者被害・応急措置の記録")
        msg = run(c, b, "bridgestatus")
        assert "橋ごとの点検の進み具合.xlsx を作成しました（全1橋" in msg, msg
        step("橋ごとの点検の進み具合")
        download(c, b, "output/点検調書_サンプル橋.xlsx")
        download(c, b, "output/点検結果総括表.xlsx")
        assert "写真台帳.xlsx" in run(c, b, "photos")
        with zipfile.ZipFile(io.BytesIO(download(c, b, "output/写真台帳.xlsx"))) as z:
            pics = [n for n in z.namelist() if n.startswith("xl/media/")]
        assert len(pics) == 6, pics
        step(f"写真台帳：写真 {len(pics)} 枚")
        run(c, b, "check")
        # 照査：照査技術者が記入した照査チェックリストを「照査」に入れ、作り直しても記入が残ること、照査報告書
        from openpyxl import load_workbook
        wb = load_workbook(io.BytesIO(download(c, b, "output/照査チェックリスト.xlsx")))
        ws = wb["照査チェックリスト"]
        ws["H9"], ws["I9"] = "×", "CIの指摘"
        filled = ROOT / "tests" / "e2e" / "照査済.xlsx"
        wb.save(filled)
        try:
            upload(c, b, "review", [filled])
        finally:
            filled.unlink()
        run(c, b, "check")
        ws = load_workbook(io.BytesIO(download(c, b, "output/照査チェックリスト.xlsx")))["照査チェックリスト"]
        assert ws["I9"].value == "CIの指摘", "照査技術者の記入が引き継がれていません"
        assert "×1" in run(c, b, "review")
        with zipfile.ZipFile(io.BytesIO(download(c, b, "output/照査報告書.docx"))) as z:
            assert "CIの指摘" in z.read("word/document.xml").decode("utf-8")
        step("照査報告書：記入の引き継ぎと集計")
        assert "ひな形" in run(c, b, "delivery") and "ZIP は作っていません" in run(c, b, "delivery")  # 下書きが残っている
        download(c, b, "output/成果品一覧.xlsx")

        # 環境調査：確認記録から調査計画のひな形を作り、実施状況を突き合わせる
        e = new_project(c, "CI-003", "サンプル川環境調査", "環境調査")
        upload(c, e, "env", [ROOT / "samples" / "env" / "env" / "observations.csv"])
        assert "（計画 4件、実施済み 4件" in run(c, e, "envplan")
        download(c, e, "output/調査計画と実施状況.xlsx")
        msg = run(c, e, "sensitive")
        assert "重要種の位置の確認.xlsx を作成しました（重要種 1種" in msg, msg
        download(c, e, "output/重要種の位置の確認.xlsx")
        step("重要種の位置の確認")
        # 調査種別の業務内容（環境影響評価・河川水辺環境調査）：台帳の業務内容に調査種別がなければ 0件
        msg = run(c, e, "roadwork")
        assert "調査種別の業務内容の確認.xlsx を作成しました（調査種別 0件" in msg, msg
        download(c, e, "output/調査種別の業務内容の確認.xlsx")
        step("調査種別の業務内容（環境影響評価・河川水辺環境調査）")

        # 設計：数量計算書（ひな形の数量計算データ）と Word 化
        d = new_project(c, "CI-002", "町道サンプル線道路設計", "設計")
        run(c, d, "quantity")
        # 業務工程表：台帳の履行期間・業務内容・打合せからひな形を作る
        r = c.post(f"/p/{d}/ledger", data={
            "csrf": csrf(c, f"/p/{d}/ledger"), "業務番号": "CI-002", "業務名": "町道サンプル線道路設計", "業務区分": "設計",
            "着手": "2026-06-01", "完了": "2027-02-26", "業務内容": "道路詳細設計, 0.8, km", "打合せ回数": "3",
            "打合せ時期": "着手時, 中間, 成果品納入時", "契約日": "2026-05-28", "契約金額": "9,350,000"})
        assert r.status_code == 303, r.status_code
        assert "ひな形" in run(c, d, "schedule")
        download(c, d, "output/業務工程表.xlsx")
        # 履行状況報告：工程データから月ごとの予定を計算し、実績の記入欄を作る（ひな形の日付は空欄）
        assert "履行状況報告書_令和8年10月分.xlsx" in run(c, d, "monthly", stage="2026-10")
        download(c, d, "output/履行状況報告書_令和8年10月分.xlsx")
        step("履行状況報告書：令和8年10月分")
        draft = ROOT / "tests" / "e2e" / "業務計画書.md"
        draft.write_text("# 業務計画書\n\n本業務は {{業務名}} である。\n\n## 3 業務工程\n\n〔業務工程表〕\n\n### 照査計画\n\n〔照査計画〕\n",
                         encoding="utf-8")
        try:
            upload(c, d, "drafts", [draft])
        finally:
            draft.unlink()
        run(c, d, "docx", path="drafts/業務計画書.md", title="業務計画書")
        with zipfile.ZipFile(io.BytesIO(download(c, d, "output/業務計画書.docx"))) as z:
            body = z.read("word/document.xml").decode("utf-8")
        assert "道路詳細設計" in body and "〔業務工程表〕" not in body, "工程表が Word に入っていません"
        assert "〔照査計画〕" not in body and "照査技術者" in body, "照査計画が Word に入っていません"
        step("業務計画書：工程表を差し込み")
        minutes = ROOT / "tests" / "e2e" / "打合せ記録簿_第1回.md"
        minutes.write_text("# 打合せ記録簿\n打合年月日：令和8年6月3日\n\n## 内容\n\n| No. | 区分 | 協議・指示事項 | 回答 |\n"
                           "|---|---|---|---|\n| 1 | 指示 | 起点側の取付位置は現道に合わせること | 承知しました |\n", encoding="utf-8")
        try:
            upload(c, d, "drafts", [minutes])
        finally:
            minutes.unlink()
        assert "未処理 1件" in run(c, d, "meetings")
        ch = [ROOT / "tests" / "e2e" / n for n in ("報告書_第1章.md", "報告書_第2章_設計条件.md")]
        ch[0].write_text("# 第1章 業務概要\n\n本業務は 〔業務名〕 である。\n", encoding="utf-8")
        ch[1].write_text("# 第2章 設計条件\n\n## 2.1 道路規格\n\n第3種第4級（案）とする。\n", encoding="utf-8")
        try:
            upload(c, d, "drafts", ch)
        finally:
            for f in ch:
                f.unlink()
        assert "2章" in run(c, d, "report")
        r = c.post(f"/p/{d}/ledger", data={
            "csrf": csrf(c, f"/p/{d}/ledger"), "業務番号": "CI-002", "業務名": "町道サンプル線道路設計", "業務区分": "設計",
            "着手": "2026-06-01", "完了": "2027-02-26", "業務内容": "道路詳細設計, 0.8, km", "打合せ回数": "3",
            "打合せ時期": "着手時, 中間, 成果品納入時", "貸与資料": "路線測量成果",
            "適用基準": "道路構造令（令和3年3月）\n道路土工要綱（平成21年度版）",
            "主任技術者": "建設 太郎", "照査技術者": "照査 花子"})
        assert r.status_code == 303, r.status_code
        assert "記録なし 1件" in run(c, d, "loans")
        # 使用する技術基準の一覧：台帳の適用基準から作る（承諾の記録はまだない）
        assert "（2件、承諾の記録なし 2件" in run(c, d, "basis")
        download(c, d, "output/使用する技術基準一覧.xlsx")
        # 業務内容の変更対比表：台帳の業務内容から一覧を作る（変更はまだない）
        assert "変更 0項目" in run(c, d, "changes")
        download(c, d, "output/業務内容変更対比表.xlsx")
        # 履行期間の変更：業務台帳と工程データから元データを作り、延長理由書と変更工程表を出す
        assert "変更工程表.xlsx" in run(c, d, "extension")
        download(c, d, "output/履行期間変更理由書.xlsx")
        download(c, d, "output/変更工程表.xlsx")
        # 現地作業の管理表：記録の表（見出しだけ）を作る
        assert "現地作業管理表.xlsx" in run(c, d, "sitework")
        download(c, d, "output/現地作業管理表.xlsx")
        # 提出書類の管理簿：契約日・契約金額から着手・テクリス登録の期限を計算する
        # （着手は打合せ記録簿の下書きの打合年月日から「済」になる）
        assert "（5件、未提出 4件" in run(c, d, "submittals")
        download(c, d, "output/提出書類管理簿.xlsx")
        # 業務計画書の変更の確認：業務計画書の提出日を管理簿に書いてから、提出時の台帳を記録する
        r = c.get(f"/p/{d}/file", params={"path": "drafts/提出書類管理簿.csv"})
        rows = list(csv.reader(r.content.decode("utf-8-sig").splitlines()))
        at = rows[0].index("提出日")
        for row in rows:
            if row and row[0] == "業務計画書":
                row[at] = "2026-06-10"
        buf = io.StringIO()
        csv.writer(buf, lineterminator="\n").writerows(rows)
        text = buf.getvalue()
        r = c.post(f"/p/{d}/edit", data={"csrf": csrf(c, f"/p/{d}/edit?path=drafts/提出書類管理簿.csv"),
                                         "path": "drafts/提出書類管理簿.csv", "text": text})
        message(r)
        assert "変わった項目 0" in run(c, d, "planchange")
        download(c, d, "output/業務計画書の変更の確認.xlsx")
        # 業務計画書の記載事項チェック（業務計画書.md の下書きを上で送っている）
        assert "業務計画書_記載事項チェック.xlsx を作成しました" in run(c, d, "plancheck")
        download(c, d, "output/業務計画書_記載事項チェック.xlsx")
        # 完了検査の準備表：成果品と管理状況の記録がそろっているかの一覧
        assert "完了検査準備表.xlsx を作成しました" in run(c, d, "completion")
        download(c, d, "output/完了検査準備表.xlsx")
        # 個人情報の管理台帳：資料の記録の表と、業務台帳の体制から従事者への周知の表を作る
        assert "個人情報管理台帳.xlsx を作成しました" in run(c, d, "privacy")
        wb = load_workbook(io.BytesIO(download(c, d, "output/個人情報管理台帳.xlsx")))
        assert "従事者への周知" in wb.sheetnames, "従事者への周知のシートがありません"
        # 事故・一時中止等の記録：記録の表（見出しだけ）と安全確認表を作る
        assert "事故・中止等の記録.xlsx を作成しました" in run(c, d, "incidents")
        wb = load_workbook(io.BytesIO(download(c, d, "output/事故・中止等の記録.xlsx")))
        assert "安全確認表" in wb.sheetnames, "安全確認表のシートがありません"
        # 関係者との協議記録：記録の表（見出しだけ）を作る
        assert "関係者協議記録.xlsx を作成しました" in run(c, d, "liaison")
        download(c, d, "output/関係者協議記録.xlsx")
        # 質疑応答の記録：記録の表（見出しだけ）を作る
        assert "質疑応答記録.xlsx を作成しました（0件" in run(c, d, "inquiries")
        msg = run(c, d, "conditions")
        assert "設計条件の一覧.xlsx を作成しました（0件" in msg, msg
        step("設計条件の一覧")
        msg = run(c, d, "roadwork")
        assert "設計種別の業務内容の確認.xlsx を作成しました（設計種別 1件" in msg, msg
        download(c, d, "output/設計種別の業務内容の確認.xlsx")
        step("設計種別の業務内容と貸与資料")
        msg = run(c, d, "deliverables")
        assert "設計種別の成果品一覧表との照合.xlsx を作成しました（設計種別 1件" in msg, msg
        step("設計種別の成果品一覧表との照合")
        msg = run(c, d, "eco")
        assert "環境配慮・維持管理の検討一覧.xlsx を作成しました（5件、未検討・協議待ち 5件" in msg, msg
        download(c, d, "output/環境配慮・維持管理の検討一覧.xlsx")
        step("環境配慮・維持管理の検討一覧")
        msg = run(c, b, "conditions")
        assert "調査条件の一覧.xlsx を作成しました（0件" in msg, msg
        step("調査条件の一覧（橋梁点検）")
        msg = run(c, b, "results")
        assert "調査業務の成果の確認.xlsx を作成しました（報告書の章 0件" in msg, msg
        step("調査業務の成果の確認（橋梁点検）")
        msg = run(c, d, "infosec")
        assert "行政情報の流出防止対策.xlsx を作成しました（機器・媒体 0件" in msg, msg
        step("行政情報の流出防止対策")
        download(c, d, "output/質疑応答記録.xlsx")
        # 再委託の管理表：記録の表（見出しだけ）を作る
        assert "再委託管理表.xlsx を作成しました" in run(c, d, "subcontract")
        download(c, d, "output/再委託管理表.xlsx")
        # 修補の管理表：記録の表（見出しだけ）を作る
        assert "修補管理表.xlsx を作成しました" in run(c, d, "repairs")
        download(c, d, "output/修補管理表.xlsx")
        # 期限の一覧（業務をまたいで）：画面・Excel・予定表（.ics）
        r = c.get("/deadlines", params={"days": 400})
        assert r.status_code == 200 and "期限の一覧" in r.text and "履行期限（成果品の納入）" in r.text, "期限の一覧が出ません"
        r = c.get("/deadlines.xlsx")
        assert r.status_code == 200 and r.content[:2] == b"PK", "期限一覧.xlsx を取得できません"
        r = c.get("/deadlines.ics")
        assert r.status_code == 200 and r.content.startswith(b"BEGIN:VCALENDAR"), "期限一覧.ics を取得できません"
        print("- 期限の一覧（画面・Excel・ics）: OK")
        # 技術者の配置（業務をまたいで）：画面・Excel・名簿の編集画面（名簿は書き換えない）
        r = c.get("/staff")
        assert r.status_code == 200 and "技術者の配置" in r.text and "建設 太郎" in r.text, "技術者の配置が出ません"
        r = c.get("/staff.xlsx")
        assert r.status_code == 200 and r.content[:2] == b"PK", "技術者配置表.xlsx を取得できません"
        r = c.get("/staff/roster")
        assert r.status_code == 200 and "氏名,資格" in r.text, "技術者名簿の編集画面が出ません"
        print("- 技術者の配置（画面・Excel・名簿）: OK")
        # 共通仕様書の条文と建コンナビの対応表（画面・Excel）
        r = c.get("/standards/articles")
        assert r.status_code == 200 and "第1105条" in r.text, "条文の対応表が出ません"
        r = c.get("/standards/articles.xlsx", params={"kind": "設計"})
        assert r.status_code == 200 and r.content[:2] == b"PK", "条文の対応表.xlsx を取得できません"
        print("- 条文の対応表（画面・Excel）: OK")
        # 設計種別・調査種別の一覧（画面・Excel）
        r = c.get("/standards/kinds")
        assert r.status_code == 200 and "道路詳細設計" in r.text and "魚類調査" in r.text, "設計種別・調査種別の一覧が出ません"
        r = c.get("/standards/kinds.xlsx", params={"kind": "環境調査"})
        assert r.status_code == 200 and r.content[:2] == b"PK", "設計種別・調査種別の一覧.xlsx を取得できません"
        print("- 設計種別・調査種別の一覧（画面・Excel）: OK")
        # 参考報告書：追加・PDF のアップロード・読み込み・削除（試験用の名前で作って最後に消す）
        from pypdf import PdfWriter
        buf = io.BytesIO()
        w = PdfWriter()
        w.add_blank_page(width=595, height=842)
        w.write(buf)
        name = "通し確認用（削除してよい）"
        t = csrf(c, "/references")
        r = c.post("/references/new", data={"csrf": t, "kind": "設計", "name": name}, follow_redirects=True)
        assert "を作りました" in r.text or "もうあります" in r.text, message(r)
        r = c.post("/references/upload", data={"csrf": t, "kind": "設計", "name": name},
                   files=[("files", ("試験.pdf", buf.getvalue(), "application/pdf"))], follow_redirects=True)
        assert "1件をアップロードしました" in r.text, message(r)
        r = c.post("/references/run", data={"csrf": t}, follow_redirects=True)
        assert "読み込みを始めました" in r.text or "読み込み中です" in r.text, message(r)
        for _ in range(300):          # 読み込みは裏で動く。終わるまで待つ（実際の参考報告書があると数分かかる）
            r = c.get("/references")
            if "読み込み中です" not in r.text:
                break
            time.sleep(1)
        assert "業務を読み込みました" in r.text and "_text/試験.txt" in r.text, message(r)
        r = c.post("/references/delete", data={"csrf": t, "kind": "設計", "name": name}, follow_redirects=True)
        assert "を削除しました" in r.text, message(r)
        print("- 参考報告書（追加・アップロード・読み込み・削除）: OK")
        download(c, d, "output/貸与資料管理簿.xlsx")
        with zipfile.ZipFile(io.BytesIO(download(c, d, "output/報告書.docx"))) as z:
            body = z.read("word/document.xml").decode("utf-8")
        assert "TOC" in body and "町道サンプル線道路設計" in body, "報告書に目次・業務名が入っていません"
        ws = load_workbook(io.BytesIO(download(c, d, "output/協議事項処理一覧.xlsx")))["協議事項処理一覧"]
        assert ws["E5"].value.startswith("起点側"), ws["E5"].value
        assert "電子納品_事前確認.xlsx" in run(c, d, "edelivery")
        download(c, d, "output/電子納品_事前確認.xlsx")
        page = c.get(f"/p/{d}").text
        assert "進み具合" in page and "業務工程表.xlsx" in page, "業務の画面に進み具合が出ていません"
        step("業務の進み具合を表示")

        r = c.get(f"/p/{b}/zip")
        assert r.status_code == 200 and r.content[:2] == b"PK"
        step(f"ZIP ダウンロード: {len(r.content) // 1024} KB")
    print("すべて OK")
    return 0


if __name__ == "__main__":
    sys.exit(main())
