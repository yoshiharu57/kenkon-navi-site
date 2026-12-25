"""環境調査（動植物など）の確認種の整理と重要種の照合。

- 野帳から入力した確認記録（CSV）の種名の表記ゆれをそろえる
- 地点別・季節別の確認種リストと集計表を作る
- 重要種リスト（環境省レッドリスト、レッドデータブックとちぎ 等）と照合する

重要種リストは、栃木県版レッドリスト（2023年版）の Excel から `python -m kenkon redlist` で
standards/environment/redlist.csv を作る（kenkon/redlist.py）。重要種の確認位置は社外に出さないこと。
"""

from __future__ import annotations

import csv
import unicodedata
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

ROOT = Path(__file__).resolve().parent.parent
REDLIST_FILE = ROOT / "standards" / "environment" / "redlist.csv"
ALIAS_FILE = ROOT / "standards" / "environment" / "species_alias.csv"
REDLIST_NOTE = ("照合に使ったリスト：standards/environment/redlist.csv（出典は redlist_出典.md）。"
                "環境省RLの区分は栃木県版レッドリストの掲載種についてのみ。重要種の選定基準は特記仕様書に従い、技術者が確認する。")

OBS_COLUMNS = ("調査時期", "地点", "分類群", "和名", "学名", "個体数", "備考")
# 重要種リストの列のうち、区分ではない列（照合の判定と重要種一覧の区分列から除く）
REDLIST_INFO = ("和名", "学名", "分類群", "科和名")
_NOT_CATEGORY = REDLIST_INFO + ("備考",)


def to_katakana(text: str) -> str:
    return "".join(chr(ord(c) + 0x60) if "ぁ" <= c <= "ゖ" else c for c in text)


def normalize_name(name: str, aliases: dict[str, str] | None = None) -> str:
    n = unicodedata.normalize("NFKC", name or "")
    n = "".join(n.split())
    n = to_katakana(n)
    if aliases and n in aliases:
        n = aliases[n]
    return n


def load_aliases(path: Path = ALIAS_FILE) -> dict[str, str]:
    if not path.exists():
        return {}
    out = {}
    with path.open(encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            if row.get("表記") and row.get("正しい和名"):
                out[normalize_name(row["表記"])] = normalize_name(row["正しい和名"])
    return out


@dataclass
class Record:
    season: str
    site: str
    group: str
    name: str
    raw_name: str
    sci: str
    count: str
    note: str


def load_observations(path: str | Path, aliases: dict[str, str] | None = None) -> tuple[list[Record], list[str]]:
    aliases = load_aliases() if aliases is None else aliases
    records, notes = [], []
    with open(path, encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        missing = [c for c in ("調査時期", "地点", "分類群", "和名") if c not in (reader.fieldnames or [])]
        if missing:
            raise ValueError(f"確認記録CSVに列がありません: {', '.join(missing)}（必要な列: {', '.join(OBS_COLUMNS)}）")
        for i, row in enumerate(reader, 2):
            raw = (row.get("和名") or "").strip()
            if not raw:
                notes.append(f"{i}行目: 和名が空欄のため除外しました")
                continue
            name = normalize_name(raw, aliases)
            if name != raw:
                notes.append(f"{i}行目: 「{raw}」を「{name}」にそろえました")
            records.append(Record(season=(row.get("調査時期") or "").strip(), site=(row.get("地点") or "").strip(),
                                  group=(row.get("分類群") or "").strip(), name=name, raw_name=raw,
                                  sci=(row.get("学名") or "").strip(), count=(row.get("個体数") or "").strip(),
                                  note=(row.get("備考") or "").strip()))
    return records, notes


def is_empty(path: str | Path) -> bool:
    """確認記録が見出しだけ（種の記録が1件もない）か。読めないファイルは空とみなさない。"""
    try:
        return not load_observations(path)[0]
    except (OSError, UnicodeDecodeError, ValueError, csv.Error):
        return False


def load_redlist(path: Path = REDLIST_FILE) -> dict[str, dict]:
    """和名 → {学名, 環境省RL, 栃木県RDB, その他} 。ファイルがなければ空。"""
    if not path.exists():
        return {}
    out = {}
    with path.open(encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            if row.get("和名"):
                out[normalize_name(row["和名"])] = row
    return out


def summarize(records: list[Record], redlist: dict[str, dict]):
    seasons = list(dict.fromkeys(r.season for r in records))
    species: dict[tuple[str, str], dict] = {}
    for r in records:
        key = (r.group, r.name)
        s = species.setdefault(key, {"学名": r.sci, "時期": set(), "地点": set()})
        s["時期"].add(r.season)
        s["地点"].add(r.site)
        if not s["学名"] and r.sci:
            s["学名"] = r.sci
    important = []
    for (group, name), s in species.items():
        rl = redlist.get(name)
        if rl and any((rl.get(k) or "").strip() for k in rl if k not in _NOT_CATEGORY):
            important.append((group, name, s, rl))
    counts = defaultdict(lambda: defaultdict(int))
    for (group, _), s in species.items():
        for season in s["時期"]:
            counts[group][season] += 1
    return seasons, species, important, counts


_THIN = Side(style="thin", color="7F8C9D")
_B = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HF = PatternFill("solid", fgColor="14305A")
_HFONT = Font(name="游ゴシック", bold=True, color="FFFFFF")
_F = Font(name="游ゴシック")


def _hdr(ws, row, labels):
    for c, v in enumerate(labels, 1):
        cell = ws.cell(row=row, column=c, value=v)
        cell.font, cell.fill, cell.border = _HFONT, _HF, _B
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _put(ws, row, values):
    for c, v in enumerate(values, 1):
        cell = ws.cell(row=row, column=c, value=v)
        cell.font, cell.border = _F, _B


def write_excel(records, notes, redlist, out_path: str | Path) -> Path:
    seasons, species, important, counts = summarize(records, redlist)
    wb = Workbook()
    ws = wb.active
    ws.title = "確認種リスト"
    _hdr(ws, 1, ["No.", "分類群", "和名", "学名", *seasons, "確認地点数", "重要種"])
    imp_names = {(g, n) for g, n, _, _ in important}
    for i, ((group, name), s) in enumerate(sorted(species.items()), 1):
        _put(ws, i + 1, [i, group, name, s["学名"], *["○" if se in s["時期"] else "" for se in seasons],
                         len(s["地点"]), "●" if (group, name) in imp_names else ""])
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 22
    ws.column_dimensions["D"].width = 28

    ws2 = wb.create_sheet("季節別集計")
    _hdr(ws2, 1, ["分類群", *seasons, "合計（種数）"])
    for i, group in enumerate(sorted(counts), 2):
        total = len({n for (g, n) in species if g == group})
        _put(ws2, i, [group, *[counts[group].get(se, 0) for se in seasons], total])
    ws2.column_dimensions["A"].width = 16

    ws3 = wb.create_sheet("重要種一覧")
    ws3["A1"] = "※重要種の確認位置は取扱注意。社外への提出範囲は発注者の指示に従うこと。"
    ws3["A1"].font = Font(name="游ゴシック", bold=True, color="C00000")
    extra = [k for k in (next(iter(redlist.values())).keys() if redlist else []) if k not in REDLIST_INFO]
    _hdr(ws3, 2, ["No.", "分類群", "和名", "学名", *extra, "確認時期"])
    for i, (group, name, s, rl) in enumerate(sorted(important, key=lambda x: (x[0], x[1])), 1):
        _put(ws3, i + 2, [i, group, name, s["学名"] or rl.get("学名", ""), *[rl.get(k, "") for k in extra],
                          "、".join(se for se in seasons if se in s["時期"])])
    if not redlist:
        ws3["A4"] = "重要種リスト（standards/environment/redlist.csv）が未登録のため、照合していません。"
    else:
        r = ws3.max_row + 2
        ws3.cell(row=r, column=1, value=REDLIST_NOTE)
        ws3["A4"].font = Font(name="游ゴシック", bold=True, color="C00000")

    ws4 = wb.create_sheet("整理の記録")
    _hdr(ws4, 1, ["No.", "内容"])
    for i, n in enumerate(notes or ["表記の修正はありません"], 2):
        _put(ws4, i, [i - 1, n])
    ws4.column_dimensions["B"].width = 80

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


def run(project_dir: str | Path, redlist_path: Path | None = None):
    project = Path(project_dir)
    records, notes = load_observations(project / "env" / "observations.csv")
    redlist = load_redlist(redlist_path or REDLIST_FILE)
    out = write_excel(records, notes, redlist, project / "output" / "確認種リスト.xlsx")
    _, species, important, _ = summarize(records, redlist)
    return out, len(species), len(important), bool(redlist)
