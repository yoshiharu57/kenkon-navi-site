"""橋梁点検の点検データ（bridge/*.yaml。1橋1ファイル）を、画面で書くための読み書き。

- 諸元・前回点検・特定事象・区分（案）・診断（技術者記入）は欄（key → 文字）、状態の記録（様式2）と履歴は表（行の一覧）で扱う。
- もとのデータに重ねて書くので、画面にない項目は落とさない。書き換えていない欄は、もとの値の型（数・日付など）も変えない。
- 点検データとして読めない内容（区分・評価の書き違い、日付として読めないなど）は保存しない。
- 「診断（技術者記入）」は技術者が書く欄。プログラムは値を入れない。
"""

from __future__ import annotations

import copy
import re
from datetime import date
from pathlib import Path

import yaml

from .. import bridge
from .tableedit import _one_line, digest, to_day

SPEC = tuple(bridge.BRIDGE_FIELDS[:17]) + ("上部構造形式", "下部構造形式", "基礎構造形式", "定期点検実施年月日", "定期点検者", "全景写真")
RECORD = ("径間", "部材番号", "部材種別", "変状の種類", "前回との比較", "想定する状況", "写真", "備考")
HISTORY = ("区分", "年度", "内容", "資料")
COMP_TEXT = ("評価の根拠（案）", "所見（案）", "その他の状況", "健全性の診断の区分の前提", "特記事項")
WHOLE_TEXT = ("健全性の診断の区分の前提", "特記事項", "健全性の診断の区分（案）", "区分の理由（案）", "措置の方針（案）")
LISTS = ("想定する状況", "写真")
SOUNDNESS = ("I", "II", "III", "IV")
FINAL = "診断（技術者記入）"
DAYS = {"橋梁/定期点検実施年月日", "前回点検/実施年月日", f"{FINAL}/確定日"}
NULLS = {"健全性の診断の区分（案）", f"{FINAL}/健全性の診断の区分"}     # 空欄は null で書く欄（技術的な評価（案）も）
MAX_ROWS = 500


class NeedText(ValueError):
    """画面では扱えない点検データ（文字のまま直す）。"""


def _load(path: Path) -> dict:
    try:
        doc = yaml.safe_load(path.read_text(encoding="utf-8-sig")) or {}
    except (UnicodeDecodeError, yaml.YAMLError):
        raise NeedText(f"{path.name} の書き方に誤りがあり、画面の表で開けません。文字のまま直してください") from None
    parts = doc.get("構成要素") or [] if isinstance(doc, dict) else None
    if parts is None or not isinstance(parts, list) or not all(isinstance(c, dict) and c.get("構成要素") in bridge.COMPONENTS for c in parts) \
            or len({c["構成要素"] for c in parts}) != len(parts):
        raise NeedText(f"{path.name} の「構成要素」を画面の表で開けません。文字のまま直してください")
    return doc


def _keys(doc: dict | None = None) -> list[tuple[str, tuple]]:
    """欄の key と、点検データの中の場所。"""
    out = [(f"橋梁/{k}", ("橋梁", k)) for k in SPEC]
    out += [(f"前回点検/{k}", ("前回点検", k)) for k in ("実施年月日", "健全性の診断の区分")]
    out += [(f"特定事象（案）/{k}", ("特定事象（案）", k)) for k in bridge.SPECIFIC_EVENTS]
    out += [(k, (k,)) for k in WHOLE_TEXT]
    out += [(f"{FINAL}/{k}", (FINAL, k)) for k in ("健全性の診断の区分", "確定者", "確定日")]
    out += [(f"{FINAL}/技術的な評価/{k}", (FINAL, "技術的な評価", k)) for k in ("橋（全体として）", *bridge.COMPONENTS)]
    for c in bridge.COMPONENTS:
        out += [(f"{c}/技術的な評価（案）/{s}", (c, "技術的な評価（案）", s)) for s in bridge.SITUATIONS]
        out += [(f"{c}/特定事象（案）/{e}", (c, "特定事象（案）", e)) for e in bridge.SPECIFIC_EVENTS]
        out += [(f"{c}/{k}", (c, k)) for k in COMP_TEXT]
    return out


def _parts(doc: dict) -> dict[str, dict]:
    return {c["構成要素"]: c for c in doc.get("構成要素") or []}


def _get(doc: dict, where: tuple):
    node = _parts(doc).get(where[0], {}) if where[0] in bridge.COMPONENTS else doc.get(where[0])
    for k in where[1:]:
        node = node.get(k) if isinstance(node, dict) else None
    return node


def _show(v) -> str:
    return "" if v is None else str(v).strip()


def _cell(v) -> str:
    return "、".join(_one_line(x) for x in v) if isinstance(v, list) else _one_line(v)


def read(path: Path) -> dict:
    """{"fields": key → 文字, "locked": 画面では直せない欄, "sheets": 名前 → 行, "used": データにある構成要素}"""
    doc = _load(path)
    fields, locked = {}, []
    for key, where in _keys():
        v = _get(doc, where)
        if isinstance(v, (dict, list)) and v:
            locked.append(key)          # 定期点検者を [所属, 氏名] で書いたものなど
            v = yaml.safe_dump(v, allow_unicode=True, default_flow_style=True, width=10 ** 6).strip()
        fields[key] = _show(v) if not isinstance(v, (dict, list)) else ""
    sheets = {"履歴": _rows(doc.get("履歴"), HISTORY, path)}
    for c in bridge.COMPONENTS:
        sheets[c] = _rows(_parts(doc).get(c, {}).get("状態の記録"), RECORD, path)
    return {"fields": fields, "locked": locked, "sheets": sheets, "used": list(_parts(doc))}


def _rows(raw, cols: tuple[str, ...], path: Path) -> list[list[str]]:
    raw = raw or []
    if not isinstance(raw, list) or not all(isinstance(r, dict) and not set(r) - set(cols)
                                            and not any(isinstance(v, dict) or isinstance(v, list) and k not in LISTS for k, v in r.items()) for r in raw):
        raise NeedText(f"{path.name} の状態の記録・履歴に、画面の表にない項目があります。文字のまま直してください")
    return [r for r in ([_cell(x.get(c)) for c in cols] for x in raw) if any(r)]


def clean(data) -> dict:
    """画面から受け取った内容。形が違えば ValueError。"""
    want = {k for k, _ in _keys()}
    fields, sheets = (data.get("@"), {k: v for k, v in data.items() if k != "@"}) if isinstance(data, dict) else (None, None)
    if not isinstance(fields, dict) or set(fields) - want or not all(isinstance(v, str) for v in fields.values()) \
            or set(sheets) != {"履歴", *bridge.COMPONENTS}:
        raise ValueError("画面の内容を受け取れませんでした")
    for name, rows in sheets.items():
        n = len(HISTORY if name == "履歴" else RECORD)
        if not isinstance(rows, list) or len(rows) > MAX_ROWS or not all(
                isinstance(r, list) and len(r) == n and all(isinstance(c, str) for c in r) for r in rows):
            raise ValueError("画面の内容を受け取れませんでした")
    fields = {k: v.replace("\r\n", "\n").strip() for k, v in fields.items()}
    fields = {k: to_day(v) if k in DAYS and v else v for k, v in fields.items()}
    return {"fields": fields, "sheets": {n: [[_one_line(c) for c in r] for r in rows if any(c.strip() for c in r)] for n, rows in sheets.items()}}


def _split(text: str) -> list[str]:
    return [x.strip() for x in re.split(r"[、,，]", text) if x.strip()]


def _merge(old: dict, got: dict, now: dict) -> dict:
    """もとの点検データ old に、画面で変わったところだけを重ねる。"""
    doc = copy.deepcopy(old)
    parts = _parts(doc)

    def part(name: str) -> dict:
        if name not in parts:
            parts[name] = {"構成要素": name, "技術的な評価（案）": {}, "評価の根拠（案）": "", "所見（案）": "", "状態の記録": []}
            doc["構成要素"] = [parts[c] for c in bridge.COMPONENTS if c in parts]
        return parts[name]

    for key, where in _keys():
        if key not in got["fields"] or key in now["locked"] or got["fields"][key] == now["fields"][key].replace("\r\n", "\n"):
            continue
        v = got["fields"][key]
        node = part(where[0]) if where[0] in bridge.COMPONENTS else doc
        for k in where[1:-1] if where[0] in bridge.COMPONENTS else where[:-1]:
            if not isinstance(node.get(k), dict):
                node[k] = {}
            node = node[k]
        if v:
            node[where[-1]] = v
        elif where[0] in bridge.COMPONENTS and len(where) == 3 and where[1] == "特定事象（案）" or len(where) == 3 and where[0] == FINAL:
            node.pop(where[-1], None)
        else:
            node[where[-1]] = None if key in NULLS or "技術的な評価（案）" in where else ""
    for name, rows in got["sheets"].items():
        if rows == now["sheets"][name]:
            continue
        cols = HISTORY if name == "履歴" else RECORD
        made = [{c: _split(v) if c in LISTS else v for c, v in zip(cols, r)} for r in rows]
        if name == "履歴":
            doc["履歴"] = made
        else:
            part(name)["状態の記録"] = made
    return doc


class _Dumper(yaml.SafeDumper):
    """短い一覧（写真・想定する状況・評価）は1行で書き、あとで文字のまま直すときも読みやすくする。"""

    def represent_sequence(self, tag, seq, flow_style=None):
        return super().represent_sequence(tag, seq, flow_style=all(not isinstance(x, (dict, list)) for x in seq))

    def increase_indent(self, flow=False, indentless=False):
        return super().increase_indent(flow, False)


def _text(doc: dict, old: str) -> str:
    head = []
    for ln in old.splitlines():       # はじめの説明の行は残す
        if not ln.startswith("#"):
            break
        head.append(ln)
    return "\n".join(head) + ("\n\n" if head else "") + yaml.dump(doc, Dumper=_Dumper, allow_unicode=True, sort_keys=False, width=10 ** 6)


def save(path: Path, got: dict, seen: str, photos: set[str] = frozenset()) -> list[str]:
    """点検データを書き、確認事項を返す。誤りがあれば書かずに BridgeError。"""
    if digest(path) != seen:
        raise bridge.BridgeError("この点検データは、画面を開いたあとに書き換えられています（保存していません）。"
                                 "書いた内容を控えてから、画面を開き直してください")
    for key in DAYS:
        v = got["fields"].get(key, "")
        if v and not v.startswith("[要確認"):
            try:
                date.fromisoformat(v)
            except ValueError:
                raise bridge.BridgeError(f"{key.split('/')[-1]}「{v}」は日付として読めません。2026-10-05 のように書いてください（保存していません）") from None
    text = _text(_merge(_load(path), got, read(path)), path.read_text(encoding="utf-8-sig"))
    tmp = path.with_name(f".{path.name}.tmp")
    tmp.write_text(text, encoding="utf-8")
    try:
        insp = bridge.load(tmp)
        for v in (insp.final.get("健全性の診断の区分"), insp.previous.get("健全性の診断の区分")):
            bridge.normalize_soundness(v)
    except (bridge.BridgeError, ValueError) as e:
        tmp.unlink()
        raise bridge.BridgeError(f"{e}（保存していません）") from None
    tmp.replace(path)
    notes = list(insp.warnings)
    lost = sorted({x for c in insp.components for r in c.records for x in r.photos if x not in photos})
    if lost:
        notes.append(f"photos/ にない写真：{'、'.join(lost[:5])}{' ほか' if len(lost) > 5 else ''}")
    if insp.final.get("健全性の診断の区分") and not insp.final.get("確定者"):
        notes.append("診断（技術者記入）の確定者が書いていません（書くまで確定した区分として扱わない）")
    return notes
