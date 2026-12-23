"""完了検査の準備表（python -m kenkon completion、画面の「完了検査の準備表を作る」）。

栃木県 業務委託共通仕様書（令和2年度版）
- 第1117条第1項：成果品（照査が定められた場合は照査報告書を含む）を業務完了報告書とともに提出し、検査を受ける
- 第1119条第1項：業務完了報告書を提出する際には、契約図書で義務付けられた資料の整備がすべて完了し、
  監督職員に提出していなければならない
- 第1119条第3項：検査は (1) 成果品の検査 (2) 管理状況の検査（書類・記録・写真等）

業務フォルダの記録（成果品の構成、提出書類管理簿、打合せ記録簿、協議事項一覧、履行状況報告、
現地作業・身分証明書、貸与資料管理簿など）を集め、検査の前に足りないものを一覧にする。
見るのはファイルと記録の有無・件数だけで、内容の良し悪しや検査を受けられるかどうかは判断しない
（判断は主任技術者が行う。表の「確認」欄は技術者が書く）。
"""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from . import basis as basis_mod, extension, records, bridgestatus, conditions, deliverables, roadwork, ecodesign, studyresults, delivery, envplan, infosec, inquiries, thirdparty, sensitive, planchange, incidents, liaison, loans, meeting_items, privacy, repairs, sitework, subcontract, submittals
from .forms import wareki
from .monthly import month_end, wareki_month

OUT_NAME = "完了検査準備表.xlsx"
BASIS = "栃木県 業務委託共通仕様書（令和2年度版）"
READY, ACTION, ENGINEER, NA = "そろっている", "要対応", "技術者が確認", "該当なし"
GOODS = "成果品の検査（第1119条第3項第1号）"
MANAGE = "管理状況の検査（第1119条第3項第2号）"


@dataclass
class Row:
    group: str
    name: str
    basis: str
    state: str
    detail: str
    action: str = ""      # 直すときに使うボタン（progress.BUTTONS のキー）


@dataclass
class Result:
    path: Path
    rows: list[Row]
    notes: list[str] = field(default_factory=list)
    today: date = field(default_factory=date.today)

    def count(self, state: str) -> int:
        return sum(1 for r in self.rows if r.state == state)


def _none_yet(name: str, basis: str, what: str, action: str) -> Row:
    """記録の表がひな形のまま（1件も書いていない）とき。抜けがないとは言えないので、技術者が確かめる。"""
    return Row(MANAGE, name, basis, ENGINEER, f"記録が1件もありません。{what}がなかったかを確かめる", action)


def _files(d: Path, pattern: str) -> list[Path]:
    return sorted(f for f in d.glob(pattern) if f.is_file() and not f.name.startswith((".", "~$"))) if d.is_dir() else []


def _few(names: list[str], n: int = 3) -> str:
    return "、".join(names[:n]) + (f" ほか{len(names) - n}件" if len(names) > n else "")


def report_months(begin: date | None, finish: date | None, today: date) -> list[tuple[int, int]]:
    """履行状況報告書があるはずの月。着手の月から、終わった月まで（履行期限を過ぎていれば完了の月まで）。"""
    if not begin:
        return []
    last = min(today, finish) if finish else today
    y, m = last.year, last.month
    if last != finish and last != month_end(y, m):   # 今月はまだ終わっていない
        y, m = (y, m - 1) if m > 1 else (y - 1, 12)
    out, (cy, cm) = [], (begin.year, begin.month)
    while (cy, cm) <= (y, m):
        out.append((cy, cm))
        cy, cm = (cy, cm + 1) if cm < 12 else (cy + 1, 1)
    return out


# ---- 成果品の検査 ----

def _goods(p: Path, led, notes: list[str]) -> list[Row]:
    rows = []
    if not (p / delivery.FILE).exists():
        rows.append(Row(GOODS, "成果品の構成と内容", "第1117条第1項", ACTION,
                        "成果品の構成（delivery/成果品.yaml）がまだありません。「成果品をまとめる」で作る", "delivery"))
    else:
        try:
            items = delivery.load(p)
        except delivery.DeliveryError as e:
            items = None
            rows.append(Row(GOODS, "成果品の構成と内容", "第1117条第1項", ACTION, str(e), "delivery"))
        if items is not None:
            for it in items:
                it.checks = [(f, delivery.check_file(p, f)) for f in it.files]
            probs = [f"{it.name}：{x}" for it in items for x in it.problems]
            nfiles = sum(len(it.files) for it in items)
            if probs:
                rows.append(Row(GOODS, "成果品の構成と内容", "第1117条第1項", ACTION,
                                f"{len(items)}品目のうち指摘 {len(probs)}件（下書き表示・[要確認] の残り、ファイルの不足など）。確認事項を参照",
                                "delivery"))
                notes += [f"成果品：{x}" for x in probs]
            else:
                rows.append(Row(GOODS, "成果品の構成と内容", "第1117条第1項", READY,
                                f"{len(items)}品目、ファイル {nfiles}件（下書き表示・[要確認] の残りなし）", "delivery"))
    zips = _files(p / "output", "成果品_*.zip")
    rows.append(Row(GOODS, "成果品のまとめ（ZIP）", "第1117条第1項", READY if zips else ACTION,
                    zips[-1].name if zips else "まだできていません（成果品の構成の指摘がなくなるとできる）", "delivery"))

    from . import report as report_mod, review_plan
    chs = report_mod.chapters(p)
    if chs:
        word = p / "output" / f"{report_mod.default_title(led)}.docx"
        srcs = [c.path for c in chs] + review_plan.table_sources(p, [c.path.read_text(encoding="utf-8") for c in chs])
        if not word.exists():
            rows.append(Row(GOODS, "報告書（章の下書きと表の記録）", "第1117条第1項", ACTION,
                            f"報告書の Word（output/{word.name}）がまだありません", "report"))
        else:
            newer = [f for f in srcs if f.stat().st_mtime > word.stat().st_mtime + 1]
            rows.append(Row(GOODS, "報告書（章の下書きと表の記録）", "第1117条第1項", ACTION if newer else READY,
                            ("報告書の Word より新しい下書き・記録があります（" + "、".join(f.relative_to(p).as_posix() for f in newer[:3])
                             + (f" ほか{len(newer) - 3}件" if len(newer) > 3 else "") + "）。報告書をまとめ直す") if newer
                            else f"章の下書き {len(chs)}章と表のもとの記録は、報告書の Word に入っている", "report"))

    checker = ((led.get("体制") or {}).get("照査技術者") or "")
    if not checker:
        rows.append(Row(GOODS, "照査報告書", "第1117条第1項・第1108条", NA, "業務台帳に照査技術者がいません", "review"))
    else:
        reps = _files(p / "output", "照査報告書*.docx")
        filled = _files(p / "review", "*.xlsx")
        if not reps:
            rows.append(Row(GOODS, "照査報告書", "第1117条第1項・第1108条", ACTION,
                            "まだありません" + ("" if filled else "（照査チェックリストの記入もまだ）"), "review"))
        else:
            left = [f"{r.name}：{x}" for r in reps for x in delivery.check_file(p, f"output/{r.name}")]
            rows.append(Row(GOODS, "照査報告書", "第1117条第1項・第1108条", ACTION if left else READY,
                            ("、".join(left[:2]) if left else _few([r.name for r in reps])), "review"))

    ed = p / "output" / "電子納品_事前確認.xlsx"
    if not ed.exists():
        rows.append(Row(GOODS, "電子納品の事前確認", "第1117条第4項", ACTION,
                        "まだ確認していません（栃木県 電子納品運用ガイドライン）", "edelivery"))
    else:
        from .progress import _edelivery_ng
        ng = _edelivery_ng(ed)
        rows.append(Row(GOODS, "電子納品の事前確認", "第1117条第4項",
                        ENGINEER if ng is None else (ACTION if ng else READY),
                        "結果を読めませんでした。電子納品_事前確認.xlsx を開いて確かめる" if ng is None
                        else (f"要修正 {ng}件" if ng else "要修正なし"), "edelivery"))

    if led.get("業務区分") == "設計":
        for d in conditions.deliverables(p, led):
            if d.needed:
                rows.append(Row(GOODS, d.name, f"第1209条{d.basis}", READY if d.found else ENGINEER,
                                _few(d.found) if d.found else f"見つかりません（{d.note}）。特記仕様書の定めとあわせて確かめる", "conditions"))
        d_miss = deliverables.missing_count(p, led)
        if d_miss is not None:
            rows.append(Row(GOODS, "設計種別の成果品一覧表（図面・計算書）", "道路編 第6433条・第6517条・第6611条・第6716条・第6811条、河川編 第2323条", ENGINEER if d_miss else READY,
                            f"名前が見当たらない成果品 {d_miss}件（特記仕様書の定めとあわせて確かめる）" if d_miss
                            else "一覧表の成果品の名前がすべて見つかった（縮尺・内容は照査で確かめる）", "deliverables"))
        r_miss = roadwork.missing_count(p, led)
        if r_miss is not None:
            rows.append(Row(GOODS, "設計種別の業務内容と設計概要書", "道路編 第6403条〜第6432条・第6503条〜第6516条・第6603条〜第6610条・第6703条〜第6715条・第6803条〜第6810条、河川編 第2303条〜第2322条", ENGINEER if r_miss else READY,
                            f"下書き・記録に見当たらない項目 {r_miss}件（特記仕様書の業務内容とあわせて確かめる）" if r_miss
                            else "業務内容・設計概要書の項目の言葉がすべて見つかった（内容は照査で確かめる）", "roadwork"))
        e_open = ecodesign.open_count(p)
        rows.append(Row(GOODS, "環境配慮・維持管理への配慮の検討", "第1212条・第1213条",
                        ACTION if e_open is None else (ENGINEER if e_open else READY),
                        "検討一覧がありません" if e_open is None
                        else (f"未検討・協議待ち {e_open}件" if e_open else "すべて検討の内容か対象外の理由あり（内容は照査で確かめる）"), "eco"))

    if studyresults.applies(led):
        miss = studyresults.missing_count(p, led)
        rows.append(Row(GOODS, "調査業務の成果（調査項目・写真・文献・成果品）", "第1210条",
                        ACTION if miss is None else (ENGINEER if miss else READY),
                        "報告書の章の下書きがありません" if miss is None
                        else (f"見当たらない {miss}件（言葉とファイルの有無だけを見る目安）" if miss
                              else "すべて見つかった（内容は照査で確かめる）"), "results"))
    if led.get("業務区分") == roadwork.ENV:
        r_miss = roadwork.missing_count(p, led)
        if r_miss is not None:
            rows.append(Row(GOODS, "調査種別の業務内容（環境影響評価・河川水辺環境調査）", "道路編 第6101条〜第6110条、河川編 第2102条〜第2121条", ENGINEER if r_miss else READY,
                            f"下書き・記録に見当たらない項目 {r_miss}件（特記仕様書の業務内容とあわせて確かめる）" if r_miss
                            else "業務内容と条文が求めることの言葉がすべて見つかった（内容は照査で確かめる）", "roadwork"))

    if led.get("業務区分") == "環境調査" and (p / "env" / "observations.csv").exists():
        try:
            sres = sensitive.scan(p)
        except (OSError, ValueError):
            sres = None
        if sres is not None and sres.species:
            if sres.public_hits:
                state, text = ACTION, f"公開版に重要種の位置の手がかり {len(sres.public_hits)}箇所（{sres.public_hits[0].file}）"
            elif sres.public_files:
                state, text = READY, f"公開版 {len(sres.public_files)}件に重要種の位置の手がかりなし（図面・地図・写真は技術者が見る）"
            else:
                state, text = ENGINEER, "公開版（ファイル名に「公開」）がありません。公開版が要るか特記仕様書・監督職員の指示で確かめる"
            rows.append(Row(GOODS, "重要種の位置の取扱い（公開版）", "特記仕様書・社内の取扱い", state, text, "sensitive"))
    return rows


# ---- 管理状況の検査 ----

def _submitted(its: list[submittals.Item], name: str) -> submittals.Item | None:
    return next((x for x in its if x.name == name), None)


def _manage(p: Path, led, today: date, notes: list[str]) -> list[Row]:
    rows = []
    its = submittals.items(p, led)
    for name, basis, action in ((submittals.PLAN, "第1112条", "submittals"),
                                (submittals.START, "第1104条", "submittals"),
                                (submittals.TECRIS_ORDER, "第1110条第3項", "submittals")):
        x = _submitted(its, name)
        if x is None:
            rows.append(Row(MANAGE, name, basis, NA, "契約金額が100万円未満のため登録不要", action))
        elif x.submitted:
            late = x.due and x.submitted > x.due
            rows.append(Row(MANAGE, name, basis, ENGINEER if late else READY,
                            f"{wareki(x.submitted)}" + (f"（{x.source}）" if x.source else "")
                            + (f"。期限（{wareki(x.due)}）より後" if late else ""), action))
        else:
            rows.append(Row(MANAGE, name, basis, ACTION,
                            "提出日の記録がありません（提出書類管理簿に書く）", action))
    custom = [x for x in its if not x.standard]
    if custom:
        left = [x.name for x in custom if not x.submitted and not x.optional]
        rows.append(Row(MANAGE, "そのほかの提出書類", "提出書類管理簿", ACTION if left else READY,
                        f"未提出 {len(left)}件（{_few(left)}）" if left else f"{len(custom)}件すべて提出済み", "submittals"))

    from . import meeting_items
    mins = meeting_items.minutes(p)
    planned = (led.get("打合せ") or {}).get("回数")
    if not mins:
        rows.append(Row(MANAGE, "打合せ記録簿", "第1111条", ACTION, "打合せ記録簿の下書きがありません", "form"))
    else:
        short = isinstance(planned, int) and len(mins) < planned
        rows.append(Row(MANAGE, "打合せ記録簿", "第1111条", ENGINEER if short else READY,
                        f"{len(mins)}件" + (f"（業務台帳の打合せ回数 {planned}回）" if planned else ""), "form"))
        n = meeting_items.open_count(p)
        if n is None:
            rows.append(Row(MANAGE, "協議・指示事項の処理", "第1111条", ACTION, "処理一覧をまだ作っていません", "meetings"))
        else:
            rows.append(Row(MANAGE, "協議・指示事項の処理", "第1111条", ACTION if n else READY,
                            f"未処理（未・対応中）{n}件" if n else "すべて済・対象外", "meetings"))

    begin, finish = led.period
    months = report_months(begin, finish, today)
    if months:
        missing = [wareki_month(y, m) for y, m in months
                   if not (p / "output" / f"履行状況報告書_{wareki_month(y, m)}分.xlsx").exists()]
        rows.append(Row(MANAGE, "履行状況報告", "第1134条", ACTION if missing else READY,
                        f"{len(months)}か月のうち報告書がない月 {len(missing)}か月（{_few(missing)}）" if missing
                        else f"{len(months)}か月分そろっている", "monthly"))

    from .progress import _CHANGE_COLUMNS
    dr = p / "drafts"
    if (dr / "業務内容の変更.csv").exists() and not records.is_blank(dr / "業務内容の変更.csv", *_CHANGE_COLUMNS):
        made = (p / "output" / "業務内容変更対比表.xlsx").exists()
        rows.append(Row(MANAGE, "業務内容の変更", "第1121条・第1122条", ENGINEER if made else ACTION,
                        "対比表あり。変更契約の手続きが済んでいるか、成果品の数量と合っているかを確かめる" if made
                        else "変更の記録はあるが対比表を作っていません", "changes"))
    if (dr / "履行期間の変更.yaml").exists() and not extension.is_blank(p):
        made = (p / "output" / "履行期間変更理由書.xlsx").exists()
        rows.append(Row(MANAGE, "履行期間の変更", "第1123条", ENGINEER if made else ACTION,
                        "延長理由書あり。変更契約後の履行期限が業務台帳に入っているかを確かめる" if made
                        else "変更の記録はあるが延長理由書を作っていません", "extension"))

    work, ids = p / "drafts" / sitework.WORK_NAME, p / "drafts" / sitework.ID_NAME
    if any(f.exists() and not records.is_blank(f) for f in (work, ids)):
        sn: list[str] = []
        works = sitework.load_works(work, sn) if work.exists() else []
        cards = sitework.load_cards(ids, sn) if ids.exists() else []
        sn += sitework.check(works, cards, led.period, today)
        off = [w for w in works if (w.closed or w.night) and not w.notice]
        rows.append(Row(MANAGE, "休日等・夜間の作業の届出", "第1135条第2項", ACTION if off else READY,
                        f"理由の提出日がない作業 {len(off)}日" if off
                        else (f"休日等・夜間の作業 {n_off}日（すべて提出日あり）" if (n_off := sum(1 for w in works if w.closed or w.night))
                              else "休日等・夜間の作業の記録はありません"), "sitework"))
        if cards:
            back = [c.name for c in cards if not c.returned]
            rows.append(Row(MANAGE, "身分証明書の返却", "第1116条第4項", ACTION if back else READY,
                            f"返却の記録がない {len(back)}人（{_few(back)}）" if back else f"{len(cards)}人すべて返却済み", "sitework"))
        notes += [f"現地作業：{x}" for x in sn]
    else:
        rows.append(Row(MANAGE, "現地作業の記録", "第1135条・第1116条", ENGINEER,
                        "記録がありません。現地作業がなかったか確かめる", "sitework"))

    if led.get("業務区分") == "環境調査":
        ep = envplan.load(p, led, today)
        if ep is None:
            rows.append(Row(MANAGE, "調査計画のとおりの実施", "特記仕様書", ACTION, "調査計画がありません", "envplan"))
        else:
            left = [x for x in ep.plans if x.state != envplan.DONE]
            if not ep.plans:
                rows.append(Row(MANAGE, "調査計画のとおりの実施", "特記仕様書", ACTION, "調査計画が1件も書いてありません", "envplan"))
        if ep is not None and ep.plans:
            rows.append(Row(MANAGE, "調査計画のとおりの実施", "特記仕様書", ACTION if left else READY,
                            f"実施の記録がない調査 {len(left)}件（" + "、".join(f"{x.group}・{x.season}" for x in left[:4]) + "）"
                            if left else f"計画 {len(ep.plans)}件すべて実施の記録あり", "envplan"))

    if led.get("業務区分") in ("環境調査", "橋梁点検"):
        c_open = conditions.open_count(p, led)
        if c_open is not None and records.is_blank(dr / conditions.SURVEY_LIST_NAME):
            c_open = None
        rows.append(Row(MANAGE, "調査条件の確認と承諾", "第1207条", ACTION if c_open is None else (ENGINEER if c_open else READY),
                        "調査条件の一覧がないか、1件も書いてありません" if c_open is None
                        else (f"承諾・協議の記録がない {c_open}件" if c_open else "承諾・協議の記録の抜けなし"), "conditions"))

    if led.get("業務区分") == "設計":
        c_open = conditions.open_count(p)
        if c_open is not None and conditions.is_blank(dr / conditions.LIST_NAME):
            c_open = None
        rows.append(Row(MANAGE, "設計条件の承諾", "第1209条", ACTION if c_open is None else (ENGINEER if c_open else READY),
                        "設計条件の一覧がないか、1件も書いてありません" if c_open is None
                        else (f"承諾・協議の記録がない {c_open}件" if c_open else "すべて承諾・協議の記録あり"), "conditions"))

    if led.get("業務区分") == "橋梁点検":
        bs = bridgestatus.build(p, today)
        if bs.rows:
            left = [r for r in bs.rows if r.state != bridgestatus.CONFIRMED or r.sheets != "作成済み"]
            rows.append(Row(MANAGE, "全橋の点検・区分の確定・様式の作成", "道路橋定期点検要領", ACTION if left else READY,
                            f"残り {len(left)}橋（" + "、".join(f"{r.name}：{r.state if r.state != bridgestatus.CONFIRMED else '様式を作り直す'}" for r in left[:3]) + "）"
                            if left else f"{len(bs.rows)}橋すべて区分確定・様式作成済み", "bridgestatus"))
        t_open = thirdparty.open_count(p)
        if t_open is not None and records.is_blank(dr / thirdparty.LIST_NAME):
            rows.append(_none_yet("第三者被害・応急措置の記録", "道路橋定期点検要領 様式3", "第三者被害のおそれのある箇所", "thirdparty"))
        elif t_open is not None:
            rows.append(Row(MANAGE, "第三者被害・応急措置の記録", "道路橋定期点検要領 様式3", ENGINEER if t_open else READY,
                            f"対応が残っている記録 {t_open}件（措置なし・未報告、または措置の要否が空欄）" if t_open
                            else "すべて措置または報告と措置の要否の記録あり", "thirdparty"))

    q_open = inquiries.open_items(p)
    if q_open is not None and records.is_blank(dr / inquiries.LIST_NAME):
        rows.append(_none_yet("質疑応答（質問・問合せの回答）", "第1111条", "質問・問合せ", "inquiries"))
    elif q_open is not None:
        rows.append(Row(MANAGE, "質疑応答（質問・問合せの回答）", "第1111条", ENGINEER if q_open else READY,
                        f"回答の記録がない {len(q_open)}件。打合せ記録簿に残すものがないかも確かめる" if q_open
                        else "すべて回答の記録あり", "inquiries"))
    ds = inquiries.doc_status(p)
    rows.append(Row(MANAGE, "設計図書の点検と疑義の報告", "第1105条第2項",
                    ACTION if not ds or not ds[0] else (ENGINEER if ds[1] else READY),
                    "設計図書を点検した記録がありません（質疑応答の記録に書く）" if not ds or not ds[0]
                    else (f"指示を受けていない疑義 {ds[1]}件" if ds[1] else "点検の記録あり。疑義はすべて指示を受けた"), "inquiries"))

    try:
        found = planchange.latest_diffs(p, led)
    except ValueError:
        found = None
    if found is not None:
        base, diffs = found
        rows.append(Row(MANAGE, "変更業務計画書", "第1112条第3項", ENGINEER if diffs else READY,
                        f"{base['区分']}（{base['日付']}）のあとに台帳の {len(diffs)}項目が変わった（"
                        + "、".join(d.item for d in diffs[:4]) + "）。変更業務計画書が要るか確かめる" if diffs
                        else f"{base['区分']}（{base['日付']}）から台帳は変わっていない", "planchange"))

    b_open = basis_mod.open_count(p)
    if b_open is None:
        rows.append(Row(MANAGE, "使用する技術基準の承諾", "第1201条", ACTION if basis_mod.ledger_names(led) else NA,
                        "一覧がありません（承諾の記録を確かめる）" if basis_mod.ledger_names(led) else "業務台帳に適用基準がありません", "basis"))
    else:
        rows.append(Row(MANAGE, "使用する技術基準の承諾", "第1201条", ACTION if b_open else READY,
                        f"承諾の記録がない基準 {b_open}件" if b_open else "すべて承諾の記録あり", "basis"))

    n_open = loans.open_count(p)
    if n_open is None:
        rows.append(Row(MANAGE, "貸与資料の返却等", "第1130条第6項", ACTION if loans.ledger_names(led) else NA,
                        "管理簿がありません" if loans.ledger_names(led) else "業務台帳に貸与資料がありません", "loans"))
    else:
        rows.append(Row(MANAGE, "貸与資料の返却等", "第1130条第6項", ACTION if n_open else READY,
                        f"返却・消去・破棄の記録がない {n_open}件（業務完了時に返却等）" if n_open else "すべて返却等の記録あり", "loans"))

    pv = privacy.open_count(p, led)
    if pv is not None and not privacy.has_records(p) and not pv[2]:
        rows.append(_none_yet("個人情報の管理", "第1131条", "個人情報を含む資料", "privacy"))
    elif pv is not None:
        recs, untold, has_manager = pv
        why = [x for x in (f"返却等・承諾の記録がない資料 {recs}件" if recs else "",
                           f"周知していない従事者 {untold}人" if untold else "",
                           "管理の責任者が業務台帳にない" if not has_manager else "") if x]
        rows.append(Row(MANAGE, "個人情報の管理", "第1131条", ACTION if why else READY,
                        "、".join(why) or "返却等・承諾・周知の記録あり", "privacy"))

    io = infosec.open_count(p, led, today)
    rows.append(Row(MANAGE, "行政情報の流出防止対策", "第1136条", ACTION if io is None or io else READY,
                    "使うパソコン・記録媒体と周知の記録がありません" if io is None
                    else (f"確認事項 {io}件（使用の許可・対策・移送の許可・周知・業務完了後の消去）" if io else "記録の抜けなし"), "infosec"))

    evs = incidents.open_items(p)
    if evs is not None and records.is_blank(dr / incidents.LIST_NAME):
        rows.append(_none_yet("事故・臨機の措置・一時中止・不当介入", "第1124条・第1132条・第1133条・第1137条", "事故・臨機の措置・一時中止・不当介入", "incidents"))
    elif evs is not None:
        must = [e for e in evs if e.kind != incidents.SUSPEND]
        stop = [e for e in evs if e.kind == incidents.SUSPEND]
        rows.append(Row(MANAGE, "事故・臨機の措置・一時中止・不当介入", "第1124条・第1132条・第1133条・第1137条",
                        ACTION if must else (ENGINEER if stop else READY),
                        "、".join(x for x in (f"報告・通報・事故報告書の記録が足りない {len(must)}件" if must else "",
                                              f"再開日のない一時中止 {len(stop)}件" if stop else "") if x)
                        or "報告・通報・事故報告書の記録あり", "incidents"))

    talks = liaison.open_items(p)
    if talks is not None and records.is_blank(dr / liaison.LIST_NAME):
        rows.append(_none_yet("関係官公庁・地元関係者との協議", "第1114条・第1115条", "交渉・説明・地元協議", "liaison"))
    elif talks is not None:
        rows.append(Row(MANAGE, "関係官公庁・地元関係者との協議", "第1114条・第1115条", ACTION if talks else READY,
                        f"監督職員への報告・承諾の記録が足りない {len(talks)}件（{_few([t.party or f'協議{t.no}' for t in talks])}）"
                        if talks else "報告・承諾の記録あり", "liaison"))

    subs = subcontract.open_items(p)
    if subs is not None and records.is_blank(dr / subcontract.LIST_NAME):
        rows.append(_none_yet("再委託の承諾・書面の契約", "第1128条", "再委託", "subcontract"))
    elif subs is not None:
        rows.append(Row(MANAGE, "再委託の承諾・書面の契約", "第1128条", ACTION if subs else READY,
                        f"承諾日・書面の契約日の記録が足りない {len(subs)}件（{_few([s.partner or f'再委託{s.no}' for s in subs])}）"
                        if subs else "記録あり（区分が正しいかは技術者が確かめる）", "subcontract"))

    left = repairs.open_items(p)
    if left is not None and records.is_blank(dr / repairs.LIST_NAME):
        rows.append(_none_yet("修補", "第1120条", "修補の指示", "repairs"))
    elif left is not None:
        rows.append(Row(MANAGE, "修補", "第1120条", ACTION if left else READY,
                        f"未完了・確認待ち {len(left)}件（{_few([r.label for r in left])}）" if left
                        else "すべて完了し、検査職員の確認済み", "repairs"))

    photos = [f for f in _files(p / "photos", "*") if f.suffix.lower() in (".jpg", ".jpeg", ".png")]
    if photos:
        book = p / "output" / "写真台帳.xlsx"
        stale = book.exists() and max(f.stat().st_mtime for f in photos) > book.stat().st_mtime + 1
        rows.append(Row(MANAGE, "写真（写真台帳）", "第1119条第3項第2号", READY if book.exists() and not stale else ACTION,
                        f"写真 {len(photos)}枚" + ("。写真台帳より新しい写真があります。作り直す" if stale
                                                    else ("" if book.exists() else "。写真台帳をまだ作っていません")), "photos"))
    return rows


# ---- 出力 ----

_HEAD = PatternFill("solid", fgColor="14305A")
_GROUP = PatternFill("solid", fgColor="EAF1F9")
_FILL = {ACTION: PatternFill("solid", fgColor="FDE2E2"), ENGINEER: PatternFill("solid", fgColor="FFF4E0"),
         READY: PatternFill("solid", fgColor="E8F3EA")}
_THIN = Side(style="thin", color="999999")
_BOX = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_F = Font(name="游ゴシック", size=10)
_B = Font(name="游ゴシック", size=10, bold=True)
_RED = Font(name="游ゴシック", size=10, bold=True, color="C00000")


def write_excel(res: Result, led, products: submittals.Item | None, out: Path, draft: bool) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "完了検査準備表"
    ws["A1"] = f"{led.get('業務名') or ''}　完了検査準備表"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    _, finish = led.period
    sub = f"業務番号 {led.get('業務番号') or ''}　履行期限 {wareki(finish) if finish else '[要確認：履行期限]'}　" \
          + ("成果品・業務完了報告書の提出 " + (wareki(products.submitted) if products and products.submitted else "未") + "　") \
          + "検査日は発注者から通知される（第1119条第2項）"
    ws["A2"] = ("【下書き】" if draft else "") + sub
    ws["A2"].font = _RED if draft else _F
    ws["A3"] = (f"作成日 {wareki(res.today)}。{BASIS} 第1117条・第1119条による。ファイルと記録の有無を見た目安であり、"
                f"検査を受けられるかどうかは主任技術者が判断する。要対応 {res.count(ACTION)}件・技術者が確認 {res.count(ENGINEER)}件")
    ws["A3"].font = _F
    for r in (2, 3):
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
        ws.cell(row=r, column=1).alignment = Alignment(wrap_text=True, vertical="top")
        ws.row_dimensions[r].height = 28
    heads = [("No.", 5), ("項目", 26), ("根拠", 18), ("状況", 14), ("内容", 62), ("使うボタン", 26), ("確認（技術者）", 16)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=5, column=c, value=h)
        cell.font, cell.fill, cell.border = Font(name="游ゴシック", size=10, bold=True, color="FFFFFF"), _HEAD, _BOX
        cell.alignment = Alignment(horizontal="center", vertical="center")
        ws.column_dimensions[cell.column_letter].width = w
    from .progress import BUTTONS
    r, n, group = 6, 0, None
    for row in res.rows:
        if row.group != group:
            group = row.group
            ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(heads))
            cell = ws.cell(row=r, column=1, value=group)
            cell.font, cell.fill = _B, _GROUP
            for c in range(1, len(heads) + 1):
                ws.cell(row=r, column=c).border = _BOX
            r += 1
        n += 1
        vals = [n, row.name, row.basis, row.state, row.detail, BUTTONS.get(row.action, ""), ""]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=r, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _BOX, Alignment(wrap_text=True, vertical="top")
        if row.state in _FILL:
            ws.cell(row=r, column=4).fill = _FILL[row.state]
        if row.state == ACTION:
            ws.cell(row=r, column=4).font = _RED
        r += 1
    ws.freeze_panes = "A6"
    ws.print_title_rows = "5:5"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    if res.notes:
        ns = wb.create_sheet("確認事項")
        ns["A1"] = "確認事項（各管理簿・成果品の構成から）"
        ns["A1"].font = Font(name="游ゴシック", bold=True, size=12)
        ns.column_dimensions["A"].width = 120
        for k, t in enumerate(res.notes, 2):
            ns.cell(row=k, column=1, value=t).alignment = Alignment(wrap_text=True)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


def run(project_dir: str | Path, draft: bool = True, today: date | None = None) -> Result:
    from . import ledger
    project = Path(project_dir)
    led = ledger.load(project)
    today = today or date.today()
    notes: list[str] = []
    rows = _goods(project, led, notes) + _manage(project, led, today, notes)
    _, finish = led.period
    products = _submitted(submittals.items(project, led), submittals.PRODUCTS)
    if finish and not (products and products.submitted) and today > finish:
        notes.insert(0, f"履行期限（{finish.isoformat()}）を過ぎていますが、成果品・業務完了報告書の提出日の記録がありません")
    elif finish and timedelta(0) <= finish - today <= timedelta(days=14):
        notes.insert(0, f"履行期限（{finish.isoformat()}）まで {(finish - today).days}日です")
    res = Result(Path(), rows, notes, today)
    res.path = write_excel(res, led, products, project / "output" / OUT_NAME, draft)
    return res
