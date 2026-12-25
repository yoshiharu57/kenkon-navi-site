"""橋梁定期点検の記録整理と調書の下書き。

準拠：道路橋定期点検要領（技術的助言の解説・運用標準）令和6年3月 国土交通省道路局
（原本：standards/bridge/原本/yobo7_6.pdf）

要領の考え方（令和6年版）:
- 健全性の診断の区分（I〜IV）は、施設単位（道路橋ごと）に決定する。
- 上部構造・下部構造・上下部接続部・その他（伸縮装置、フェールセーフ等）の構成要素ごとに、
  想定する状況（活荷重・地震・豪雨・出水・その他）に対する状態を A/B/C で概略評価し、
  区分の決定の参考とする（様式1・様式2）。
- 特定事象（疲労・塩害・アルカリ骨材反応・防食機能の低下・洗掘・その他）の有無、
  健全性の診断の区分の前提、所見を記録する（様式3）。

重要な線引き:
- 技術的な評価（A/B/C）と健全性の診断の区分は、知識と技能を有する者が決定する。
- このモジュールは区分を機械的に決めない。AI・担当者が記入した「案」を様式に整理し、
  案どうしの食い違いや記録漏れを指摘する。確定欄は技術者が記入するまで空欄のままにする。

入力の形式は templates/project/bridge_inspection.yaml を参照。
複数の橋を点検する業務では、bridge/ に橋ごとの点検データ（例 bridge/01_○○橋.yaml）を置く。
橋ごとの点検調書・国交省様式と、全橋の点検結果総括表（output/点検結果総括表.xlsx）を作る。
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

import yaml
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

GUIDELINE = "道路橋定期点検要領（技術的助言の解説・運用標準）令和6年3月 国土交通省道路局"

# 表-5.1 健全性の診断の区分（告示の定義）
SOUNDNESS = {
    "I": ("健全", "道路橋の機能に支障が生じていない状態。"),
    "II": ("予防保全段階", "道路橋の機能に支障が生じていないが、予防保全の観点から措置を講ずることが望ましい状態。"),
    "III": ("早期措置段階", "道路橋の機能に支障が生じる可能性があり、早期に措置を講ずべき状態。"),
    "IV": ("緊急措置段階", "道路橋の機能に支障が生じている、又は生じる可能性が著しく高く、緊急に措置を講ずべき状態。"),
}
_ALIASES = {"Ⅰ": "I", "Ⅱ": "II", "Ⅲ": "III", "Ⅳ": "IV", "1": "I", "2": "II", "3": "III", "4": "IV"}

# 技術的な評価（想定する状況に対してどのような状態となる可能性があるか）
EVAL = {
    "A": "何らかの変状が生じる可能性は低い",
    "B": "致命的な状態となる可能性は低いものの何らかの変状が生じる可能性がある",
    "C": "致命的な状態となる可能性がある",
}
_EVAL_ALIASES = {"Ａ": "A", "Ｂ": "B", "Ｃ": "C"}

# 構成要素（様式1の行）
COMPONENTS = ("上部構造", "下部構造", "上下部接続部", "その他（伸縮装置）", "その他（フェールセーフ）", "その他")
# 想定する状況（様式1の列）
SITUATIONS = ("活荷重", "地震", "豪雨・出水", "その他")
# 特定事象（様式3）
SPECIFIC_EVENTS = ("疲労", "塩害", "アルカリ骨材反応", "防食機能の低下", "洗掘", "その他")

# 様式1の諸元（要領 6.記録(1) の項目）
BRIDGE_FIELDS = ("橋梁名", "フリガナ", "路線名", "所在地", "緯度", "経度", "施設ID", "管理者名", "路下条件",
                 "代替路の有無", "自専道or一般道", "緊急輸送道路", "占用物件", "架設年度", "橋長", "幅員",
                 "橋梁形式", "定期点検実施年月日", "定期点検者")


class BridgeError(ValueError):
    pass


def normalize_soundness(value) -> str | None:
    if value in (None, ""):
        return None
    v = str(value).strip().upper()
    v = _ALIASES.get(v, v)
    if v not in SOUNDNESS:
        raise BridgeError(f"健全性の診断の区分は I / II / III / IV のいずれかです: {value}")
    return v


def _try_soundness(value) -> str | None:
    try:
        return normalize_soundness(value)
    except BridgeError:
        return None


def normalize_eval(value, where: str = "") -> str | None:
    if value in (None, "", "-", "－", "対象外"):
        return None
    v = _EVAL_ALIASES.get(str(value).strip(), str(value).strip().upper())
    if v not in EVAL:
        raise BridgeError(f"{where}: 技術的な評価は A / B / C のいずれかです: {value}")
    return v


@dataclass
class StateRecord:
    """様式2：状況写真（構成要素の状態の記録）の1行。"""
    span: str
    member_no: str
    member_type: str
    deformation: str
    photos: list[str]
    note: str
    change: str  # 前回との比較（進行／変化なし／新規 など）
    situations: list[str] = field(default_factory=list)  # この写真が根拠となる想定する状況（国交省様式の写真番号欄に使う）


@dataclass
class Component:
    name: str
    evaluation: dict[str, str | None]   # 想定する状況 → A/B/C（案）
    basis: str                          # 評価の根拠（案）
    records: list[StateRecord] = field(default_factory=list)
    finding: str = ""                   # 様式3の所見（案）
    other_situation: str = ""           # 想定する状況「その他」の内容（暴風など）
    events: dict[str, str] = field(default_factory=dict)  # 構成要素ごとの特定事象の有無（様式3。任意）
    premise: str = ""                   # 構成要素ごとの健全性の診断の区分の前提（様式3。任意）
    special_notes: str = ""             # 構成要素ごとの特記事項（様式3。任意）


@dataclass
class Inspection:
    bridge: dict
    components: list[Component]
    specific_events: dict[str, str]
    premise: str
    special_notes: str
    soundness_draft: str | None
    reason: str
    measures: str
    final: dict
    warnings: list[str] = field(default_factory=list)
    mlit: object = None  # 国交省様式の出力結果（bridge_mlit.MlitResult）
    previous: dict = field(default_factory=dict)  # 前回点検（実施年月日・健全性の診断の区分）
    history: list[dict] = field(default_factory=list)  # 点検・調査、補修・補強の履歴（区分・年度・内容。任意）

    def bridge_evaluation_draft(self) -> dict[str, str | None]:
        """橋（全体として）の評価案。記入がなければ、参考として構成要素の最も厳しい評価を示す。"""
        out = {}
        for s in SITUATIONS:
            vals = [c.evaluation.get(s) for c in self.components if c.evaluation.get(s)]
            out[s] = max(vals) if vals else None  # "C" > "B" > "A"
        return out


HISTORY_KINDS = ("点検", "調査", "補修", "補強")


def _history(raw) -> list[dict]:
    """「履歴」（点検・調査、補修・補強の記録）。各行は 区分・年度・内容（・資料）。"""
    if raw in (None, ""):
        return []
    if not isinstance(raw, list):
        raise BridgeError("「履歴」は 区分・年度・内容 を書いた行の並びにします")
    out = []
    for i, r in enumerate(raw, 1):
        if not isinstance(r, dict):
            raise BridgeError(f"履歴{i}: 区分・年度・内容 を書きます")
        row = {k: str(r.get(k) if r.get(k) is not None else "").strip() for k in ("区分", "年度", "内容", "資料")}
        if not any(row.values()):
            continue
        if row["区分"] and not any(k in row["区分"] for k in HISTORY_KINDS):
            raise BridgeError(f"履歴{i}: 区分は {' / '.join(HISTORY_KINDS)} のいずれかです（{row['区分']}）")
        out.append(row)
    return out


def load(path: str | Path) -> Inspection:
    with open(path, encoding="utf-8") as f:
        doc = yaml.safe_load(f) or {}
    bridge = doc.get("橋梁") or {}
    if not bridge.get("橋梁名"):
        raise BridgeError("「橋梁.橋梁名」は必須です")
    warnings: list[str] = []
    missing = [k for k in ("路線名", "所在地", "定期点検実施年月日", "定期点検者") if not bridge.get(k)]
    if missing:
        warnings.append(f"様式1の諸元が未記入です: {'、'.join(missing)}")
    if not bridge.get("架設年度"):
        warnings.append("架設年度が未記入です（不明の場合は「不明」と記入）")

    components: list[Component] = []
    seen = set()
    for i, raw in enumerate(doc.get("構成要素") or [], 1):
        name = raw.get("構成要素")
        where = f"構成要素{i}（{name}）"
        if name not in COMPONENTS:
            raise BridgeError(f"{where}: 構成要素は {' / '.join(COMPONENTS)} のいずれかです")
        if name in seen:
            raise BridgeError(f"{where}: 同じ構成要素が2回あります")
        seen.add(name)
        ev_raw = raw.get("技術的な評価（案）") or {}
        unknown = set(ev_raw) - set(SITUATIONS)
        if unknown:
            raise BridgeError(f"{where}: 想定する状況は {' / '.join(SITUATIONS)} のいずれかです: {', '.join(unknown)}")
        ev = {s: normalize_eval(ev_raw.get(s), f"{where} {s}") for s in SITUATIONS}
        comp = Component(name=name, evaluation=ev, basis=str(raw.get("評価の根拠（案）") or ""),
                         finding=str(raw.get("所見（案）") or ""), other_situation=str(raw.get("その他の状況") or ""),
                         premise=str(raw.get("健全性の診断の区分の前提") or ""), special_notes=str(raw.get("特記事項") or ""))
        ce = raw.get("特定事象（案）") or {}
        if not isinstance(ce, dict) or set(ce) - set(SPECIFIC_EVENTS):
            raise BridgeError(f"{where}: 特定事象（案）は {' / '.join(SPECIFIC_EVENTS)} を項目名にして書きます")
        comp.events = {k: str(v or "").strip() for k, v in ce.items()}
        for j, r in enumerate(raw.get("状態の記録") or [], 1):
            photos = r.get("写真") or []
            if isinstance(photos, str):
                photos = [photos]
            sits = r.get("想定する状況") or []
            if isinstance(sits, str):
                sits = [x for x in sits.replace("、", " ").replace(",", " ").split() if x]
            bad = [x for x in sits if x not in SITUATIONS]
            if bad:
                raise BridgeError(f"{where} 記録{j}: 想定する状況は {' / '.join(SITUATIONS)} のいずれかです: {', '.join(bad)}")
            rec = StateRecord(span=str(r.get("径間") or ""), member_no=str(r.get("部材番号") or ""),
                              member_type=str(r.get("部材種別") or ""), deformation=str(r.get("変状の種類") or ""),
                              photos=[str(x) for x in photos], note=str(r.get("備考") or ""),
                              change=str(r.get("前回との比較") or ""), situations=list(sits))
            if not rec.photos:
                warnings.append(f"{where} 記録{j}（{rec.member_no or rec.member_type}）: 根拠となる写真が紐付いていません")
            if "進行" in rec.change:
                warnings.append(f"{where} 記録{j}（{rec.member_no or rec.member_type} {rec.deformation}）: 前回から進行しています。所見に進行の状況を記載してください")
            comp.records.append(rec)

        if any(ev.values()) and not comp.basis:
            warnings.append(f"{where}: 技術的な評価（案）の根拠が未記入です")
        if any(ev.values()) and not comp.records:
            warnings.append(f"{where}: 評価の根拠となる状態の記録（様式2）がありません")
        if name == "その他（伸縮装置）" and any(ev.get(s) for s in SITUATIONS if s != "活荷重"):
            warnings.append(f"{where}: 伸縮装置は「活荷重」に対する走行性の確保の観点で評価します（要領 様式1の記録の手引き）")
        if name == "その他（フェールセーフ）" and any(ev.get(s) for s in SITUATIONS if s != "地震"):
            warnings.append(f"{where}: フェールセーフは「地震」の影響に対して評価します（要領 様式1の記録の手引き）")
        if ev.get("その他") and not comp.other_situation:
            warnings.append(f"{where}: 想定する状況「その他」の内容（暴風など）が未記入です")
        components.append(comp)

    for required in ("上部構造", "下部構造", "上下部接続部"):
        if required not in seen:
            warnings.append(f"構成要素「{required}」の記録がありません")

    events_raw = doc.get("特定事象（案）") or {}
    events = {}
    for e in SPECIFIC_EVENTS:
        v = str(events_raw.get(e) or "").strip()
        if e != "その他" and v not in ("有", "無"):
            warnings.append(f"特定事象「{e}」の有無が未記入です（有／無）")
        events[e] = v

    soundness = normalize_soundness(doc.get("健全性の診断の区分（案）"))
    insp = Inspection(
        bridge=bridge, components=components, specific_events=events,
        premise=str(doc.get("健全性の診断の区分の前提") or ""), special_notes=str(doc.get("特記事項") or ""),
        soundness_draft=soundness, reason=str(doc.get("区分の理由（案）") or ""),
        measures=str(doc.get("措置の方針（案）") or ""), final=doc.get("診断（技術者記入）") or {}, warnings=warnings,
        previous=doc.get("前回点検") if isinstance(doc.get("前回点検"), dict) else {},
        history=_history(doc.get("履歴")),
    )
    prev = insp.previous.get("健全性の診断の区分")
    if prev not in (None, "") and _try_soundness(prev) is None:
        warnings.append(f"前回点検の健全性の診断の区分「{prev}」は I / II / III / IV のいずれかで書いてください")

    any_c = [c.name for c in components if "C" in c.evaluation.values()]
    if soundness is None:
        warnings.append("健全性の診断の区分（案）が未記入です")
    else:
        if not insp.reason:
            warnings.append(f"健全性の診断の区分（案）{soundness} の理由が未記入です")
        if soundness in ("III", "IV") and not insp.measures:
            warnings.append(f"健全性の診断の区分（案）が {soundness} ですが、措置の方針（案）が未記入です")
        if any_c and soundness in ("I", "II"):
            warnings.append(f"技術的な評価（案）に C（{'、'.join(any_c)}）がありますが、区分（案）が {soundness} です。"
                            "整合を技術者が確認してください")
    if not insp.premise:
        warnings.append("健全性の診断の区分の前提（近接目視で把握できない部位・部材の有無）が未記入です")
    if soundness == "IV":
        warnings.insert(0, "健全性の診断の区分（案）が IV（緊急措置段階）です。直ちに主任技術者・道路管理者へ報告する必要があるか確認してください")
    if not insp.final.get("健全性の診断の区分") or not insp.final.get("確定者"):
        warnings.append("健全性の診断の区分の確定（区分・確定者）が未記入です。知識と技能を有する技術者が記入してください")
    return insp


_THIN = Side(style="thin", color="7F8C9D")
_B = Border(left=_THIN, right=_THIN, top=_THIN, bottom=_THIN)
_HF = PatternFill("solid", fgColor="14305A")
_SF = PatternFill("solid", fgColor="EAF1F9")
_HFONT = Font(name="游ゴシック", bold=True, color="FFFFFF")
_F = Font(name="游ゴシック")
_BF = Font(name="游ゴシック", bold=True)
_WRAP = Alignment(wrap_text=True, vertical="top")
_WARN = Font(name="游ゴシック", bold=True, color="C00000")


def _hdr(ws, row, labels, col=1):
    for c, v in enumerate(labels, col):
        cell = ws.cell(row=row, column=c, value=v)
        cell.font, cell.fill, cell.border = _HFONT, _HF, _B
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def _put(ws, row, values, col=1, font=_F):
    for c, v in enumerate(values, col):
        cell = ws.cell(row=row, column=c, value=v)
        cell.font, cell.border, cell.alignment = font, _B, _WRAP


def _title(ws, text):
    ws["A1"] = text
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = "【下書き】技術的な評価・健全性の診断の区分の「案」はAI・担当者の記入。確定は知識と技能を有する技術者が行う。"
    ws["A2"].font = _WARN
    ws["A3"] = f"準拠：{GUIDELINE} 付録 様式1〜3に準じた構成（提出様式は発注者の指定に従う）"
    ws["A3"].font = _F


def write_excel(insp: Inspection, out_path: str | Path, mlit=None) -> Path:
    wb = Workbook()

    # 様式1：諸元、技術的な評価結果、健全性の診断の区分
    ws = wb.active
    ws.title = "様式1"
    _title(ws, "様式1　橋梁諸元・技術的な評価結果・健全性の診断の区分（下書き）")
    r = 5
    _hdr(ws, r, ["項目", "内容"])
    for k in BRIDGE_FIELDS:
        r += 1
        v = insp.bridge.get(k, "")
        _put(ws, r, [k, "" if v is None else ("、".join(map(str, v)) if isinstance(v, list) else v)])
    for k, v in insp.bridge.items():
        if k not in BRIDGE_FIELDS:
            r += 1
            _put(ws, r, [k, "、".join(map(str, v)) if isinstance(v, list) else v])

    r += 2
    ws.cell(row=r, column=1, value="技術的な評価結果（A/B/C）").font = _BF
    r += 1
    _hdr(ws, r, ["構成要素", *[f"{s}（案）" for s in SITUATIONS], "評価の根拠（案）", "確定（技術者記入）"])
    confirmed = insp.final.get("技術的な評価") or {}
    for c in insp.components:
        r += 1
        _put(ws, r, [c.name, *[c.evaluation.get(s) or "" for s in SITUATIONS], c.basis, str(confirmed.get(c.name) or "")])
    r += 1
    ref = insp.bridge_evaluation_draft()
    _put(ws, r, ["橋（全体として）", *[(f"参考：{ref[s]}" if ref[s] else "") for s in SITUATIONS],
                 "参考値は構成要素の最も厳しい評価。橋全体の評価は技術者が決める", str(confirmed.get("橋（全体として）") or "")],
         font=_BF)
    for col in range(1, 8):
        ws.cell(row=r, column=col).fill = _SF
    r += 1
    others = [f"{c.name}：{c.other_situation}" for c in insp.components if c.other_situation]
    _put(ws, r, ["想定する状況「その他」", "、".join(others) or "なし"])
    r += 1
    _put(ws, r, ["評価の凡例", " ／ ".join(f"{k}：{v}" for k, v in EVAL.items())])

    r += 2
    ws.cell(row=r, column=1, value="告示に基づく健全性の診断の区分").font = _BF
    r += 1
    _hdr(ws, r, ["", "区分", "名称", "理由・措置の方針"])
    d = insp.soundness_draft
    r += 1
    _put(ws, r, ["案（AI・担当者）", d or "未記入", SOUNDNESS[d][0] if d else "",
                 f"{insp.reason}\n措置の方針（案）：{insp.measures}" if insp.measures else insp.reason])
    fin = normalize_soundness(insp.final.get("健全性の診断の区分"))
    r += 1
    _put(ws, r, ["確定（技術者記入）", fin or "", SOUNDNESS[fin][0] if fin else "",
                 f"確定者：{insp.final.get('確定者') or ''}　確定日：{insp.final.get('確定日') or ''}"], font=_BF)
    for col, w in zip("ABCDEFG", (24, 16, 16, 16, 16, 44, 20)):
        ws.column_dimensions[col].width = w

    # 様式2：状況写真（構成要素の状態の記録）
    ws2 = wb.create_sheet("様式2")
    _title(ws2, "様式2　状況写真（様式1に対応する状態の記録）（下書き）")
    _hdr(ws2, 5, ["構成要素", "径間", "部材番号", "部材種別", "変状の種類", "前回との比較", "写真番号", "備考（技術的な評価の補足）"])
    r = 5
    for c in insp.components:
        for rec in c.records:
            r += 1
            _put(ws2, r, [c.name, rec.span, rec.member_no, rec.member_type, rec.deformation, rec.change,
                          "、".join(rec.photos), rec.note])
            if "進行" in rec.change:
                ws2.cell(row=r, column=6).font = _WARN
    for col, w in zip("ABCDEFGH", (20, 8, 12, 12, 16, 12, 18, 50)):
        ws2.column_dimensions[col].width = w

    # 様式3：特定事象の有無、健全性の診断に関する所見
    ws3 = wb.create_sheet("様式3")
    _title(ws3, "様式3　特定事象の有無、健全性の診断に関する所見（下書き）")
    _hdr(ws3, 5, ["特定事象", "有無（案）"])
    r = 5
    for e in SPECIFIC_EVENTS:
        r += 1
        _put(ws3, r, [e, insp.specific_events.get(e) or ("" if e == "その他" else "未記入")])
    r += 2
    _put(ws3, r, ["健全性の診断の区分の前提", insp.premise or "未記入"], font=_BF)
    r += 2
    _hdr(ws3, r, ["該当部位", "所見（案）"])
    for c in insp.components:
        r += 1
        _put(ws3, r, [c.name, c.finding])
    r += 2
    _put(ws3, r, ["特記事項（第三者被害の可能性に対する応急措置の実施の有無等）", insp.special_notes or "なし"])
    ws3.column_dimensions["A"].width = 34
    ws3.column_dimensions["B"].width = 90

    ws4 = wb.create_sheet("確認事項")
    _hdr(ws4, 1, ["No.", "確認事項（技術者が確認・対応）"])
    for i, w in enumerate(insp.warnings or ["なし"], 2):
        _put(ws4, i, [i - 1, w])
    ws4.column_dimensions["A"].width = 6
    ws4.column_dimensions["B"].width = 110

    if mlit is not None:
        _write_mlit_sheet(wb, mlit)

    out = Path(out_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


def _write_mlit_sheet(wb, mlit) -> None:
    """国交省様式（様式1〜3）に差し込んだ結果と、写真番号の割り当て。"""
    ws = wb.create_sheet("国交省様式への差し込み")
    _title(ws, "国交省 点検記録様式（様式1〜3）への差し込み")
    ws.cell(row=3, column=1, value=f"出力：{mlit.path.name}" + ("" if mlit.final else "（下書き。印刷時のヘッダーに【下書き】と表示）")).font = _BF
    ws.cell(row=4, column=1, value="健全性の診断の区分と技術的な評価結果（A/B/C）は「診断（技術者記入）」の値だけを差し込んでいます。"
            f"写真は photos/ から {mlit.pictures} 枚を貼りました（オブジェクト名は下の表のとおり）。"
            "「未貼付」の写真は、様式の注意事項に従って手で貼り付けてください。")
    ws.cell(row=4, column=1).alignment = _WRAP
    ws.merge_cells("A4:G4")
    ws.row_dimensions[4].height = 36
    _hdr(ws, 6, ["写真番号", "オブジェクト名", "写真ファイル", "構成要素", "部材番号", "想定する状況", "貼り付け"])
    r = 6
    for p in mlit.photos:
        r += 1
        over = p["番号"] > 20
        done = p.get("貼付")
        _put(ws, r, [p["番号"], "（登録できない）" if over else f"写真{p['番号']:02d}", p["ファイル"], p["構成要素"],
                     p["部材番号"], p["想定する状況"], "貼付済" if done else "未貼付"], font=_WARN if over or not done else _F)
    if not mlit.photos:
        r += 1
        _put(ws, r, ["", "", "状態の記録に写真がありません"])
    r += 2
    _hdr(ws, r, ["No.", "確認事項（国交省様式）"])
    for i, w in enumerate(mlit.warnings or ["なし"], 1):
        r += 1
        _put(ws, r, [i, w])
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=7)
    for col, w in zip("ABCDEFG", (10, 16, 20, 22, 14, 30, 10)):
        ws.column_dimensions[col].width = w


def run(project_dir: str | Path, final: bool = False) -> tuple[Path, Inspection]:
    """点検調書（下書き）と国交省の点検記録様式（様式1〜3）を出力する。

    国交省様式の結果は insp.mlit（bridge_mlit.MlitResult）に入る。
    final は国交省様式の下書き表示を外す（健全性の診断の区分が確定しているときだけ）。
    """
    from . import bridge_mlit

    project = Path(project_dir)
    insp = load(project / "bridge" / "inspection.yaml")
    name = insp.bridge.get("橋梁名", "橋梁")
    insp.mlit = bridge_mlit.write_mlit(insp, project / "output" / f"点検記録様式_{name}.xlsx", final=final,
                                       photos_dir=project / "photos")
    out = write_excel(insp, project / "output" / f"点検調書_{name}.xlsx", mlit=insp.mlit)
    return out, insp


# ---- 複数の橋 ----

SUMMARY_NAME = "点検結果総括表.xlsx"
LIST_NAME = "橋梁一覧.csv"
LIST_COLUMNS = ("No.", "橋梁名", "フリガナ", "路線名", "所在地", "緯度", "経度", "施設ID", "管理者名",
                "架設年度", "橋長", "幅員", "橋梁形式", "前回点検年月日", "前回の区分", "点検予定日")
PLACEHOLDER = "[橋梁名]"
_BAD_FILE_CHARS = re.compile(r'[\\/:*?"<>|]')


def data_files(project: str | Path) -> list[Path]:
    """bridge/ の点検データ（橋ごとに1ファイル）。名前の順。"""
    d = Path(project) / "bridge"
    if not d.is_dir():
        return []
    return sorted(f for f in d.iterdir() if f.is_file() and f.suffix.lower() in (".yaml", ".yml")
                  and not f.name.startswith((".", "_", "~$")))


def filled_files(project: str | Path) -> list[Path]:
    """点検データのうち、記入前のひな形（橋梁名が [橋梁名] のまま）を除いたもの。"""
    return [f for f in data_files(project) if _bridge_name_of(f) != PLACEHOLDER]


@dataclass
class RunAll:
    results: list[tuple[Path, Inspection]]
    summary: Path
    notes: list[str] = field(default_factory=list)
    created: list[str] = field(default_factory=list)  # 橋梁一覧から作った点検データ


@dataclass
class ListSync:
    created: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    rows: int = 0


def read_list(path: Path) -> list[dict]:
    """橋梁一覧（CSV）。Excel で保存した Shift_JIS も読む。橋梁名のない行は飛ばす。"""
    import csv
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:
        text = raw.decode("cp932")
    rows = []
    for r in csv.DictReader(text.splitlines()):
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if k}
        if any(r.values()):
            rows.append(r)
    return rows


def _bridge_name_of(path: Path) -> str:
    try:
        with open(path, encoding="utf-8") as f:
            doc = yaml.safe_load(f) or {}
        return str(((doc.get("橋梁") or {}).get("橋梁名")) or "").strip()
    except Exception:  # 読めないファイルは run_all で誤りとして示す
        return ""


def _fill_template(row: dict) -> str:
    """点検データのひな形に、橋梁一覧の諸元と前回点検を差し込む（コメントは残す）。"""
    import json
    from .project import TEMPLATE_DIR
    text = (TEMPLATE_DIR / "bridge_inspection.yaml").read_text(encoding="utf-8")
    q = lambda v: json.dumps(v, ensure_ascii=False)  # JSON の文字列は YAML の二重引用符の文字列として読める
    values = {k: row.get(k, "") for k in BRIDGE_FIELDS if row.get(k)}
    lines, block = [], ""
    for line in text.splitlines():
        m = re.match(r"^(\S[^:#]*):", line)
        if m:
            block = m.group(1).strip()
        m = re.match(r"^(  )([^:#\s]+):\s*(\"[^\"]*\"|null)?(\s*#.*)?$", line)
        if m and block == "橋梁" and m.group(2) in values:
            line = f"{m.group(1)}{m.group(2)}: {q(values[m.group(2)])}{m.group(4) or ''}"
        elif m and block == "前回点検":
            key = {"実施年月日": "前回点検年月日", "健全性の診断の区分": "前回の区分"}.get(m.group(2))
            if key and row.get(key):
                line = f"{m.group(1)}{m.group(2)}: {q(row[key])}{m.group(4) or ''}"
        lines.append(line)
    return "\n".join(lines) + "\n"


def sync_list(project: str | Path) -> ListSync:
    """bridge/橋梁一覧.csv の橋ごとに点検データ（bridge/<No>_<橋梁名>.yaml）を作る。

    すでに同じ橋梁名の点検データがあれば何もしない（記入済みの点検データを上書きしない）。"""
    project = Path(project)
    path = project / "bridge" / LIST_NAME
    res = ListSync()
    if not path.is_file():
        return res
    rows = read_list(path)
    res.rows = len(rows)
    existing = {n: f.name for f in data_files(project) if (n := _bridge_name_of(f))}
    listed: set[str] = set()
    for i, row in enumerate(rows, 1):
        name = row.get("橋梁名", "")
        where = f"{LIST_NAME} {i}行目"
        if not name:
            res.warnings.append(f"{where}: 橋梁名がありません")
            continue
        if _BAD_FILE_CHARS.search(name):
            res.warnings.append(f"{where}: 橋梁名「{name}」にファイル名に使えない文字があります")
            continue
        if name in listed:
            res.warnings.append(f"{where}: 橋梁名「{name}」が一覧の中で重複しています")
            continue
        listed.add(name)
        prev = row.get("前回の区分", "")
        if prev and _try_soundness(prev) is None:
            res.warnings.append(f"{where}（{name}）: 前回の区分「{prev}」は I / II / III / IV のいずれかで書いてください")
        if name in existing:
            continue
        no = row.get("No.", "")
        no = f"{int(no):02d}" if no.isdigit() else (no or f"{i:02d}")
        out = path.parent / f"{no}_{name}.yaml"
        if _BAD_FILE_CHARS.search(no) or out.exists():
            out = path.parent / f"{i:02d}_{name}.yaml"
        if out.exists():
            res.warnings.append(f"{where}: bridge/{out.name} がすでにあるため作っていません")
            continue
        out.write_text(_fill_template(row), encoding="utf-8")
        existing[name] = out.name
        res.created.append(out.name)
    extra = sorted(f for n, f in existing.items() if n not in listed and n != PLACEHOLDER)
    if listed and extra:
        res.warnings.append(f"橋梁一覧にない点検データがあります: {'、'.join('bridge/' + f for f in extra)}")
    return res


def _bridge_count(led) -> int | None:
    """業務台帳の業務内容のうち単位が「橋」の数量の合計（なければ None）。"""
    total, found = 0, False
    for row in (led.get("業務内容") or []) if led else []:
        if isinstance(row, dict) and str(row.get("単位") or "").strip() == "橋" and isinstance(row.get("数量"), (int, float)):
            total += row["数量"]
            found = True
    return int(total) if found else None


def _wareki_text(text: str) -> str:
    from .forms import wareki
    try:
        return wareki(date.fromisoformat(str(text).strip()))
    except ValueError:
        return str(text or "")


def wareki_fiscal_year(value) -> str:
    """架設年度（西暦の4桁）を和暦の年度にする（4月始まり：1989年度＝平成元年度、2019年度＝令和元年度）。それ以外はそのまま。"""
    text = str(value or "").strip()
    m = re.fullmatch(r"(\d{4})(?:年度?)?", text)
    if not m:
        return text
    y = int(m.group(1))
    # 年度の始まり（4月1日）の元号による。2019年度は通例により令和元年度とする
    for first, era, base in ((2019, "令和", 2018), (1989, "平成", 1988), (1927, "昭和", 1925), (1913, "大正", 1911),
                             (1868, "明治", 1867)):
        if y >= first:
            n = y - base
            return f"{era}{'元' if n == 1 else n}年度"
    return text


_RANK = {"I": 1, "II": 2, "III": 3, "IV": 4}


def _change(prev: str | None, now: str | None) -> str:
    """前回の区分と今回の確定区分の比較（両方あるときだけ）。"""
    if not prev or not now:
        return ""
    if prev == now:
        return "変化なし"
    return f"{prev}→{now}（{'上がった' if _RANK[now] > _RANK[prev] else '下がった'}）"


def write_summary(items: list[tuple[str, Inspection]], led, out: Path, notes: list[str]) -> Path:
    """点検結果総括表。健全性の診断の区分は「診断（技術者記入）」の値だけを確定として示す。件数はプログラムで数える。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "点検結果総括表"
    confirmed = [normalize_soundness(i.final.get("健全性の診断の区分")) if i.final.get("確定者") else None for _, i in items]
    draft = not items or any(c is None for c in confirmed)
    ws["A1"] = f"{(led.get('業務名') if led else '') or ''}　点検結果総括表"
    ws["A1"].font = Font(name="游ゴシック", bold=True, size=14)
    ws["A2"] = (("【下書き】健全性の診断の区分が確定していない橋がある。" if draft else "")
                + f"準拠：{GUIDELINE}。区分は「診断（技術者記入）」の値（確定者のあるもの）だけを示す。")
    ws["A2"].font = _WARN if draft else _F
    heads = [("No.", 5), ("橋梁名", 18), ("路線名", 16), ("所在地", 18), ("橋長", 8), ("架設年度", 12),
             ("定期点検実施年月日", 17), ("健全性の診断の区分（確定）", 16), ("確定者・確定日", 22),
             ("区分（案）", 11), ("前回の区分", 11), ("前回点検年月日", 17), ("前回からの変化", 11), ("点検データ", 20)]
    for c, (h, w) in enumerate(heads, 1):
        cell = ws.cell(row=4, column=c, value=h)
        cell.font, cell.fill, cell.border = _HFONT, _HF, _B
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        ws.column_dimensions[cell.column_letter].width = w
    ws.row_dimensions[4].height = 42
    for n, ((src, insp), fin) in enumerate(zip(items, confirmed), 1):
        b = insp.bridge
        prev = _try_soundness(insp.previous.get("健全性の診断の区分"))
        vals = [n, b.get("橋梁名", ""), b.get("路線名", ""), b.get("所在地", ""), b.get("橋長", ""), wareki_fiscal_year(b.get("架設年度", "")),
                _wareki_text(b.get("定期点検実施年月日", "")), fin or "未確定",
                f"{insp.final.get('確定者') or ''}　{_wareki_text(insp.final.get('確定日') or '')}".strip() if fin else "",
                insp.soundness_draft or "", prev or "", _wareki_text(str(insp.previous.get("実施年月日") or "")),
                _change(prev, fin), src]
        for c, v in enumerate(vals, 1):
            cell = ws.cell(row=4 + n, column=c, value=v)
            cell.font, cell.border, cell.alignment = _F, _B, _WRAP
        if not fin:
            ws.cell(row=4 + n, column=8).font = _WARN
        if prev and fin and _RANK[fin] > _RANK[prev]:
            ws.cell(row=4 + n, column=13).font = _WARN
    r = 6 + len(items)
    ws.cell(row=r, column=2, value="健全性の診断の区分（確定）の内訳").font = _BF
    for k, key in enumerate(("I", "II", "III", "IV"), 1):
        ws.cell(row=r + k, column=2, value=f"{key}（{SOUNDNESS[key][0]}）")
        ws.cell(row=r + k, column=3, value=sum(1 for c in confirmed if c == key)).number_format = '0"橋"'
    ws.cell(row=r + 5, column=2, value="未確定")
    ws.cell(row=r + 5, column=3, value=sum(1 for c in confirmed if c is None)).number_format = '0"橋"'
    ws.cell(row=r + 6, column=2, value="合計").font = _BF
    ws.cell(row=r + 6, column=3, value=len(items)).number_format = '0"橋"'
    for k in range(1, 7):
        for c in (2, 3):
            ws.cell(row=r + k, column=c).border = _B
    for k, t in enumerate(notes, r + 8):
        ws.cell(row=k, column=2, value=f"確認：{t}").font = _WARN
    ws.freeze_panes = "A5"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(out))
    return out


def run_all(project_dir: str | Path, final: bool = False) -> RunAll:
    """bridge/ のすべての点検データから、橋ごとの点検調書・国交省様式と点検結果総括表を作る。"""
    from . import bridge_mlit, ledger
    project = Path(project_dir)
    synced = sync_list(project)
    notes = list(synced.warnings)
    files = data_files(project)
    if len(files) > 1:  # 記入前のひな形（橋梁名が [橋梁名] のまま）は、ほかに点検データがあれば除く
        blank = [f for f in files if _bridge_name_of(f) == PLACEHOLDER]
        if blank and len(blank) < len(files):
            files = [f for f in files if f not in blank]
            notes.append(f"記入前のひな形 {'、'.join('bridge/' + f.name for f in blank)} は除きました（不要なら消してください）")
    if not files:
        raise FileNotFoundError("bridge/ に点検データ（*.yaml）がありません（橋梁一覧.csv に橋を書くと点検データを作ります）")
    loaded: list[tuple[str, Inspection]] = []
    seen: dict[str, str] = {}
    for f in files:
        try:
            insp = load(f)
        except Exception as e:  # どのファイルの誤りかを示す
            raise BridgeError(f"bridge/{f.name}: {e}") from None
        name = str(insp.bridge.get("橋梁名") or "").strip() or f.stem
        if _BAD_FILE_CHARS.search(name):
            raise BridgeError(f"bridge/{f.name}: 橋梁名「{name}」にファイル名に使えない文字があります")
        if name in seen:
            raise BridgeError(f"橋梁名「{name}」が bridge/{seen[name]} と bridge/{f.name} で重複しています")
        seen[name] = f.name
        loaded.append((f.name, insp))
    results = []
    for src, insp in loaded:
        name = str(insp.bridge.get("橋梁名") or "").strip() or Path(src).stem
        insp.mlit = bridge_mlit.write_mlit(insp, project / "output" / f"点検記録様式_{name}.xlsx", final=final,
                                           photos_dir=project / "photos")
        results.append((write_excel(insp, project / "output" / f"点検調書_{name}.xlsx", mlit=insp.mlit), insp))
    led = ledger.load(project) if (project / ledger.LEDGER_FILE).exists() else None
    count = _bridge_count(led)
    if count is not None and count != len(loaded):
        notes.append(f"点検データは {len(loaded)}橋です（業務台帳の業務内容は {count}橋）")
    summary = write_summary(loaded, led, project / "output" / SUMMARY_NAME, notes)
    return RunAll(results, summary, notes, synced.created)
