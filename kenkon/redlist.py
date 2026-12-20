"""重要種リスト（standards/environment/redlist.csv）を、公表されているレッドリストの Excel から作る。

対応する資料：
- 栃木県版レッドリスト（第4次／2023年版）〈カテゴリー順〉（Excel、分類群ごと）
  栃木県 自然環境課「栃木県版レッドリスト・レッドデータブックについて」
  https://www.pref.tochigi.lg.jp/d04/redlist.html
  各ファイルの列：№, 科和名, 種和名, 学名, 栃木県カテゴリー(2023), 選定理由, 環境省2020, (参考)旧カテゴリー 2011, 2018

注意：
- 環境省レッドリストの区分は、この資料に載っている種（栃木県版の掲載種）についてだけ入る。
  栃木県版に載っていない環境省レッドリスト掲載種は含まれないため、環境省の一覧での確認も別に行う。
- 文化財保護法（天然記念物）・種の保存法などは「その他」列に手で書く。取り込み直しても「その他」は残す。
- どのリストで照合するか（重要種の選定基準）は、特記仕様書に従って技術者が決める。
"""

from __future__ import annotations

import csv
import re
import warnings
from datetime import date
from pathlib import Path

from openpyxl import load_workbook

from .env import REDLIST_FILE, normalize_name

COLUMNS = ("和名", "学名", "分類群", "科和名", "環境省RL", "栃木県RDB", "備考", "その他")
SOURCE_FILE = REDLIST_FILE.with_name("redlist_出典.md")

TOCHIGI = {"絶滅": "絶滅", "Ⅰ類": "絶滅危惧Ⅰ類", "Ⅱ類": "絶滅危惧Ⅱ類", "準": "準絶滅危惧",
           "情報不足": "情報不足", "要注目": "要注目", "個体群": "地域個体群"}
MOE = {"絶滅": "絶滅", "野生絶滅": "野生絶滅", "ⅠA類": "絶滅危惧ⅠA類", "ⅠB類": "絶滅危惧ⅠB類",
       "Ⅰ類": "絶滅危惧Ⅰ類", "Ⅱ類": "絶滅危惧Ⅱ類", "準": "準絶滅危惧", "情報不足": "情報不足",
       "個体群": "絶滅のおそれのある地域個体群"}
_NONE = ("", "－", "-", "ー", "―", "None")


class RedlistError(ValueError):
    pass


def _clean(v) -> str:
    return re.sub(r"\s+", " ", str(v if v is not None else "").replace("　", " ")).strip()


def _category(v, table: dict, where: str, notes: list[str]) -> str:
    v = _clean(v).replace(" ", "")
    if v in _NONE:
        return ""
    if v in table:
        return table[v]
    notes.append(f"{where}: 不明なカテゴリー「{v}」をそのまま取り込みました")
    return v


_KANA = re.compile(r"^[\u30a0-\u30ffー・]+$")


def split_names(names: str, scis: str) -> list[dict]:
    """1つのセルに複数行で書かれた掲載種を分ける。

    - 「スナヤツメ種群／（全角空白）スナヤツメ北方種／スナヤツメ南方種」→ 種群と各種を別の行にする
    - 「イトヨ／（福島県以南の太平洋系淡水型イトヨ）」→ 括弧は対象の個体群などの注記として「備考」へ
    - 「…サシガメ／（オオカモドキサシガメ）」→ 括弧がカタカナだけなら別名として行を足す
    """
    lines = [_clean(x) for x in names.splitlines() if _clean(x)]
    sci = [_clean(x) for x in scis.splitlines() if _clean(x)]
    first = {"和名": lines[0], "学名": sci[0] if sci else "", "備考": ""}
    out = [first]
    for i, line in enumerate(lines[1:], 1):
        if line.startswith(("（", "(")):
            inner = line.strip("（）() ")
            if _KANA.match(inner):
                out.append({"和名": inner, "学名": first["学名"], "備考": f"{first['和名']} の別名として掲載"})
            else:
                first["備考"] = f"（{inner}）"
        else:
            out.append({"和名": line, "学名": sci[i] if i < len(sci) else "", "備考": f"{first['和名']} として掲載（区分は種群のもの）"})
    if first["和名"].endswith("種群"):  # 野帳では「スナヤツメ」と書くことが多い
        plain = first["和名"][:-2]
        if plain not in [o["和名"] for o in out]:
            out.append({"和名": plain, "学名": first["学名"], "備考": f"{first['和名']} として掲載（区分は種群のもの。種の同定を確認）"})
    return out


def read_tochigi(path: Path, notes: list[str]) -> list[dict]:
    """栃木県版レッドリスト（2023年版）の Excel 1ファイル分を読む。"""
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = load_workbook(path, read_only=True, data_only=True)
    rows = []
    try:
        for ws in wb.worksheets:
            it = ws.iter_rows(values_only=True)
            title = header = None
            for r in it:
                if title is None and r and r[0]:
                    title = _clean(r[0])
                if r and _clean(r[0]) == "№":
                    header = [_clean(x) for x in r]
                    break
            if header is None:
                continue
            if len(header) < 7 or "種和名" not in header[2] or "学名" not in header[3] or "環境省" not in header[6]:
                raise RedlistError(f"{path.name}（{ws.title}）: 栃木県版レッドリスト（2023年版）の列の並びと違います: {header[:7]}")
            group = (title or path.stem).replace(" ", "")
            for r in it:
                if not r or not isinstance(r[0], (int, float)) or not _clean(r[2]):
                    continue
                base = {"分類群": group, "科和名": _clean(r[1]),
                        "環境省RL": _category(r[6], MOE, f"{path.name} {_clean(r[2])}", notes),
                        "栃木県RDB": _category(r[4], TOCHIGI, f"{path.name} {_clean(r[2])}", notes), "その他": ""}
                rows.extend({**base, **e} for e in split_names(str(r[2]), str(r[3] or "")))
    finally:
        wb.close()
    if not rows:
        notes.append(f"{path.name}: 種のデータがありません（レッドリストの Excel ではない可能性があります）")
    return rows


def build(paths: list[Path], existing: Path | None = REDLIST_FILE) -> tuple[list[dict], list[str]]:
    notes: list[str] = []
    merged: dict[str, dict] = {}
    for p in sorted(paths):
        for row in read_tochigi(p, notes):
            key = normalize_name(row["和名"])
            if key in merged:
                old = merged[key]
                if (old["栃木県RDB"], old["学名"]) != (row["栃木県RDB"], row["学名"]):
                    notes.append(f"「{row['和名']}」が複数あります（{old['分類群']}・{row['分類群']}）。先の行を使いました")
                continue
            merged[key] = row
    # 手で書いた「その他」（天然記念物・種の保存法など）は残す
    if existing and existing.exists():
        with existing.open(encoding="utf-8-sig", newline="") as f:
            for old in csv.DictReader(f):
                other = (old.get("その他") or "").strip()
                if not other or not old.get("和名"):
                    continue
                key = normalize_name(old["和名"])
                if key in merged:
                    merged[key]["その他"] = other
                else:
                    merged[key] = {c: (old.get(c) or "").strip() for c in COLUMNS}
                    merged[key]["栃木県RDB"] = ""   # 栃木県版から外れた種は、栃木県の区分を残さない
                    notes.append(f"「{old['和名']}」は今回の栃木県版にありませんが、「その他」（{other}）があるため残しました")
    return list(merged.values()), notes


def write(rows: list[dict], out: Path = REDLIST_FILE) -> Path:
    out.parent.mkdir(parents=True, exist_ok=True)
    tmp = out.with_suffix(".tmp")
    with tmp.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=COLUMNS)
        w.writeheader()
        for r in rows:
            w.writerow({c: r.get(c, "") for c in COLUMNS})
    tmp.replace(out)
    return out


def write_source(paths: list[Path], n: int, out: Path = SOURCE_FILE) -> Path:
    out.write_text(
        "# 重要種リスト（redlist.csv）の出典\n\n"
        f"- 作成日：{date.today():%Y-%m-%d}（`python -m kenkon redlist` で作成、{n}種）\n"
        "- 栃木県版レッドリスト（第4次／2023年版）〈カテゴリー順〉（Excel）、栃木県 自然環境課\n"
        "  https://www.pref.tochigi.lg.jp/d04/redlist.html\n"
        f"  取り込んだファイル：{'、'.join(p.name for p in sorted(paths))}\n"
        "- 「環境省RL」列は、上の資料に記載の環境省レッドリスト2020の区分（栃木県版の掲載種のみ）。\n"
        "  栃木県版に載っていない環境省レッドリスト掲載種は含まないため、環境省の一覧でも確認する。\n"
        "- 1つの欄に種群と各種が書かれている場合（スナヤツメ種群など）は別の行に分け、「備考」に掲載のされ方を書いた。\n"
        "  対象の個体群が限られる種（イトヨなど）は「備考」の注記を確認する。\n"
        "- 「その他」列（文化財保護法・種の保存法など）は手で記入する。\n"
        "- 重要種の選定基準（どのリストのどの区分を対象にするか）は特記仕様書に従う。\n",
        encoding="utf-8")
    return out


def run(src: Path, out: Path = REDLIST_FILE) -> tuple[Path, int, list[str]]:
    paths = [src] if src.is_file() else sorted(p for p in src.glob("*.xlsx") if not p.name.startswith("~$"))
    if not paths:
        raise RedlistError(f"レッドリストの Excel（.xlsx）がありません: {src}")
    rows, notes = build(paths, out)
    write(rows, out)
    write_source(paths, len(rows), out.with_name(SOURCE_FILE.name))
    return out, len(rows), notes
