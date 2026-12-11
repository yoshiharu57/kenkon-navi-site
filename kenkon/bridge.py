"""橋梁定期点検（国土交通省 道路橋定期点検要領に準拠）の記録整理と調書の下書き。

重要な線引き:
- 健全性の診断（I〜IV）は、知識と技能を有する者（技術者）が行う。
- このモジュールは損傷の程度から健全性を機械的に決めない。AI・技術者が記入した
  「健全性案」と「判定理由」を集計し、確定欄は技術者が記入するまで空欄のままにする。
- 道路橋単位の欄は、参考として「部材の最も厳しい区分」を示すだけで、確定はしない。

入力の形式は templates/project/bridge_inspection.yaml を参照。
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

# 判定区分（道路橋の健全性の診断）。定義の文言は原本（告示・点検要領）で確認すること。
SOUNDNESS = {
    "I": "健全",
    "II": "予防保全段階",
    "III": "早期措置段階",
    "IV": "緊急措置段階",
}
_ORDER = {"I": 1, "II": 2, "III": 3, "IV": 4}
_ALIASES = {"Ⅰ": "I", "Ⅱ": "II", "Ⅲ": "III", "Ⅳ": "IV", "1": "I", "2": "II", "3": "III", "4": "IV"}

# 損傷程度の区分（a が最も軽い）。採用する区分は発注者・要領の指定に従う。
GRADES = ("a", "b", "c", "d", "e")

# 部材区分（記録様式の部材単位の区分を想定。要領の版により確認すること）
MEMBER_GROUPS = ("上部構造（主桁）", "上部構造（横桁）", "上部構造（床版）", "下部構造", "支承部", "その他")


class BridgeError(ValueError):
    pass


def normalize_soundness(value) -> str | None:
    if value in (None, ""):
        return None
    v = str(value).strip().upper()
    v = _ALIASES.get(v, v)
    if v not in SOUNDNESS:
        raise BridgeError(f"健全性の区分は I / II / III / IV のいずれかです: {value}")
    return v


def worst(values) -> str | None:
    vals = [v for v in values if v]
    return max(vals, key=_ORDER.__getitem__) if vals else None


@dataclass
class Damage:
    kind: str
    grade: str
    previous: str | None
    photos: list[str]
    finding: str

    @property
    def progressed(self) -> bool | None:
        if not self.previous:
            return None
        return GRADES.index(self.grade) > GRADES.index(self.previous)


@dataclass
class Member:
    group: str
    name: str
    element: str
    damages: list[Damage] = field(default_factory=list)
    soundness_draft: str | None = None
    reason: str = ""
    measures: str = ""


@dataclass
class Inspection:
    bridge: dict
    members: list[Member]
    final: dict  # 技術者が記入する確定欄
    warnings: list[str] = field(default_factory=list)

    def group_draft(self) -> dict[str, str | None]:
        out: dict[str, str | None] = {}
        for g in MEMBER_GROUPS:
            ms = [m for m in self.members if m.group == g]
            if ms:
                out[g] = worst(m.soundness_draft for m in ms)
        return out

    def bridge_reference(self) -> str | None:
        return worst(self.group_draft().values())


def load(path: str | Path) -> Inspection:
    with open(path, encoding="utf-8") as f:
        doc = yaml.safe_load(f) or {}
    bridge = doc.get("橋梁") or {}
    if not bridge.get("橋梁名"):
        raise BridgeError("「橋梁.橋梁名」は必須です")
    members: list[Member] = []
    warnings: list[str] = []
    for i, raw in enumerate(doc.get("部材") or [], 1):
        where = f"部材{i}（{raw.get('部材名', '')} {raw.get('要素番号', '')}）"
        group = raw.get("部材区分")
        if group not in MEMBER_GROUPS:
            raise BridgeError(f"{where}: 部材区分は {' / '.join(MEMBER_GROUPS)} のいずれかです: {group}")
        m = Member(group=group, name=str(raw.get("部材名", "")), element=str(raw.get("要素番号", "")),
                   soundness_draft=normalize_soundness(raw.get("健全性案")),
                   reason=str(raw.get("判定理由") or ""), measures=str(raw.get("措置方針案") or ""))
        for j, d in enumerate(raw.get("損傷") or [], 1):
            grade = str(d.get("程度", "")).lower()
            prev = str(d.get("前回程度")).lower() if d.get("前回程度") else None
            if grade not in GRADES:
                raise BridgeError(f"{where} 損傷{j}: 程度は {'/'.join(GRADES)} のいずれかです: {d.get('程度')}")
            if prev and prev not in GRADES:
                raise BridgeError(f"{where} 損傷{j}: 前回程度は {'/'.join(GRADES)} のいずれかです: {d.get('前回程度')}")
            if not d.get("種類"):
                raise BridgeError(f"{where} 損傷{j}: 損傷の種類がありません")
            photos = d.get("写真") or []
            if isinstance(photos, str):
                photos = [photos]
            dmg = Damage(kind=d["種類"], grade=grade, previous=prev, photos=list(photos), finding=str(d.get("所見") or ""))
            if not dmg.photos:
                warnings.append(f"{where} {dmg.kind}: 損傷写真が紐付いていません")
            if dmg.progressed:
                warnings.append(f"{where} {dmg.kind}: 前回 {prev} → 今回 {grade} に進行しています。所見に進行の状況を記載してください")
            m.damages.append(dmg)
        if m.soundness_draft and not m.reason:
            warnings.append(f"{where}: 健全性案（{m.soundness_draft}）の判定理由が未記入です")
        if m.soundness_draft in ("III", "IV") and not m.measures:
            warnings.append(f"{where}: 健全性案が {m.soundness_draft} ですが、措置方針案が未記入です")
        if m.damages and not m.soundness_draft:
            warnings.append(f"{where}: 損傷がありますが健全性案が未記入です")
        members.append(m)

    final = doc.get("診断（技術者記入）") or {}
    insp = Inspection(bridge=bridge, members=members, final=final, warnings=warnings)
    if any(m.soundness_draft == "IV" for m in members):
        warnings.insert(0, "健全性案に IV（緊急措置段階）があります。直ちに管理技術者・発注者へ報告する必要があるか確認してください")
    if not final.get("診断者"):
        warnings.append("健全性の診断の確定（診断者・道路橋単位の区分）が未記入です。技術者が記入してください")
    return insp


_THIN = Side(style="thin", color="7F8C9D")
_B = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HF = PatternFill("solid", fgColor="14305A")
_HFONT = Font(name="游ゴシック", bold=True, color="FFFFFF")
_F = Font(name="游ゴシック")
_WRAP = Alignment(wrap_text=True, vertical="top")
_WARN = Font(name="游ゴシック", bold=True, color="C00000")


def _hdr(ws, row, labels):
    for c, v in enumerate(labels, 1):
        cell = ws.cell(row=row, column=c, value=v)
        cell.font, cell.fill, cell.border = _HFONT, _HF, _B
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _put(ws, row, values):
    for c, v in enumerate(values, 1):
        cell = ws.cell(row=row, column=c, value=v)
        cell.font, cell.border, cell.alignment = _F, _B, _WRAP


def write_excel(insp: Inspection, out_path: str | Path) -> Path:
    wb = Workbook()
    ws = wb.active
    ws.title = "総括（諸元・健全性）"
    ws["A1"] = "橋梁定期点検　点検調書（下書き）"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = "【下書き】健全性の診断の確定は技術者が行う。AIの記入は「案」であり、確定欄は技術者が記入する。"
    ws["A2"].font = _WARN
    r = 4
    _hdr(ws, r, ["項目", "内容"])
    for k, v in insp.bridge.items():
        r += 1
        _put(ws, r, [k, v if not isinstance(v, (list, dict)) else str(v)])

    r += 2
    _hdr(ws, r, ["部材区分", "健全性（案・部材の最も厳しい区分）", "区分の名称", "確定（技術者記入）"])
    confirmed = insp.final.get("部材区分") or {}
    for g, v in insp.group_draft().items():
        r += 1
        _put(ws, r, [g, v or "未記入", SOUNDNESS.get(v, ""), normalize_soundness(confirmed.get(g)) or ""])
    r += 1
    ref = insp.bridge_reference()
    _put(ws, r, ["道路橋単位", f"参考：{ref}（部材の最も厳しい区分）" if ref else "未記入", SOUNDNESS.get(ref, ""),
                 normalize_soundness(insp.final.get("道路橋単位")) or ""])
    for c in range(1, 5):
        ws.cell(row=r, column=c).font = Font(name="游ゴシック", bold=True)
    r += 2
    _put(ws, r, ["診断者（技術者記入）", insp.final.get("診断者") or ""])
    r += 1
    _put(ws, r, ["診断日", insp.final.get("診断日") or ""])
    for col, w in zip("ABCD", (24, 40, 18, 22)):
        ws.column_dimensions[col].width = w

    ws2 = wb.create_sheet("部材別の判定")
    _hdr(ws2, 1, ["部材区分", "部材名", "要素番号", "主な損傷", "健全性（案）", "判定理由（案）", "措置方針（案）"])
    for i, m in enumerate(insp.members, 2):
        dmg = "、".join(f"{d.kind}({d.grade})" for d in m.damages) or "なし"
        _put(ws2, i, [m.group, m.name, m.element, dmg, m.soundness_draft or "未記入", m.reason, m.measures])
    for col, w in zip("ABCDEFG", (18, 14, 10, 30, 12, 40, 32)):
        ws2.column_dimensions[col].width = w

    ws3 = wb.create_sheet("損傷記録")
    _hdr(ws3, 1, ["部材区分", "部材名", "要素番号", "損傷の種類", "今回程度", "前回程度", "進行", "写真番号", "所見"])
    r = 1
    for m in insp.members:
        for d in m.damages:
            r += 1
            prog = {True: "進行あり", False: "進行なし", None: "前回なし"}[d.progressed]
            _put(ws3, r, [m.group, m.name, m.element, d.kind, d.grade, d.previous or "", prog, "、".join(d.photos), d.finding])
            if d.progressed:
                ws3.cell(row=r, column=7).font = _WARN
    for col, w in zip("ABCDEFGHI", (18, 14, 10, 16, 9, 9, 10, 18, 44)):
        ws3.column_dimensions[col].width = w

    ws4 = wb.create_sheet("確認事項")
    _hdr(ws4, 1, ["No.", "確認事項（技術者が確認・対応）"])
    for i, w in enumerate(insp.warnings or ["なし"], 2):
        _put(ws4, i, [i - 1, w])
    ws4.column_dimensions["A"].width = 6
    ws4.column_dimensions["B"].width = 100

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


def run(project_dir: str | Path) -> tuple[Path, Inspection]:
    project = Path(project_dir)
    insp = load(project / "bridge" / "inspection.yaml")
    name = insp.bridge.get("橋梁名", "橋梁")
    out = write_excel(insp, project / "output" / f"点検調書_{name}.xlsx")
    return out, insp
