"""国土交通省の道路橋定期点検 記録様式（様式1〜3、道路橋データベース登録用 Excel）への差し込み。

様式の原本：standards/bridge/様式/yobo7_6.xlsx
（国土交通省 道路局「道路橋定期点検要領（技術的助言の解説・運用標準）令和6年3月」の付録 様式集を
道路橋データベース登録用に加工した様式。2024.07.30 修正版）

この様式は、データベースが決まったセルの値を取り込む。シートの保護・入力規則（プルダウン）・画像を
壊さないように、openpyxl で保存し直すのではなく、シートのXMLの該当セルだけを書き換える。

重要な線引き（要領 / CLAUDE.md）:
- 「告示に基づく健全性の診断の区分」と「技術的な評価結果（A/B/C）」は、bridge/inspection.yaml の
  「診断（技術者記入）」に技術者が記入した値だけを差し込む。AI・担当者の（案）は差し込まない。
  未確定のときは空欄のまま出力し、確認事項に挙げる。
- 写真は bridge/inspection.yaml で状態の記録に紐付けたものを、photos/ から読んで様式2の枠に貼る
  （様式の注意事項どおり JPEG、オブジェクト名「写真01」…、全景写真は「全景写真」。最大20枚）。
  撮影時の回転を直し、長辺 1600 画素に縮める。写真番号の割り当ては点検調書の「国交省様式への差し込み」シートに示す。
"""

from __future__ import annotations

import re
import tempfile
import warnings
import zipfile
from datetime import date, datetime
from pathlib import Path
from xml.sax.saxutils import escape

from .bridge import COMPONENTS, SITUATIONS, SPECIFIC_EVENTS, BridgeError, Inspection, normalize_soundness

ROOT = Path(__file__).resolve().parent.parent
TEMPLATE = ROOT / "standards" / "bridge" / "様式" / "yobo7_6.xlsx"
FORM_NAME = "道路橋定期点検 記録様式（様式1〜3、道路橋データベース登録用 2024.07.30版）"

# シート名 → ブック内のXML（様式の版を変えたら確認する）
SHEET_XML = {"様式-1": "xl/worksheets/sheet2.xml", "様式-2": "xl/worksheets/sheet3.xml", "様式-3": "xl/worksheets/sheet4.xml"}
LIST_SHEET = "付表-1-1　構造造形式一覧表"

ROMAN = {"I": "Ⅰ", "II": "Ⅱ", "III": "Ⅲ", "IV": "Ⅳ"}

# 様式-1：諸元
S1_FIELDS = {
    "橋梁名": "A6", "フリガナ": "D7", "路線名": "O6", "所在地": "AA6", "緯度": "AM4", "経度": "AM5", "施設ID": "AS5",
    "管理者名": "A9", "路下条件": "V9", "代替路の有無": "AF9", "自専道or一般道": "AK9", "緊急輸送道路": "AQ9",
    "占用物件": "AV9", "架設年度": "O14", "橋長": "S14", "幅員": "W14",
}
S1_CHOICES = {"代替路の有無": ("有", "無"), "自専道or一般道": ("一般道", "自専道"),
              "緊急輸送道路": ("一次", "二次", "三次", "市町村指定", "指定無し")}
S1_TYPES = {"上部構造形式": ("AA15", 5, 94), "下部構造形式": ("AJ15", 98, 154), "基礎構造形式": ("AR15", 159, 171)}
# 様式-1：技術的な評価結果の行
S1_ROWS = {"橋（全体として）": 22, "上部構造": 24, "下部構造": 26, "上下部接続部": 28,
           "その他（フェールセーフ）": 30, "その他（伸縮装置）": 32}
S1_EVAL_COL = {"活荷重": "H", "地震": "S", "豪雨・出水": "AD", "その他": "AT"}
S1_PHOTO_COL = {"活荷重": "N", "地震": "Y", "豪雨・出水": "AJ", "その他": "AW"}
# 様式-2：状況写真（1ブロック19行・左右2枚、10ブロックで20枚）
S2_SITUATION_CODE = {"活荷重": "1-活荷重", "地震": "2-地震", "豪雨・出水": "3-豪雨･出水", "その他": "4-その他"}
S2_SIDE = (
    {"構成要素": "G", "想定する状況": "D", "その他の状況": "G", "状態": "M", "径間": "G", "部材番号": "K", "備考": "C"},
    {"構成要素": "V", "想定する状況": "S", "その他の状況": "V", "状態": "AB", "径間": "V", "部材番号": "Z", "備考": "R"},
)
S2_MAX_PHOTOS = 20
# 様式-3：該当部位の行と特定事象の列
S3_ROWS = {"上部構造": 10, "下部構造": 12, "上下部接続部": 14, "その他（フェールセーフ）": 16, "その他（伸縮装置）": 18}
S3_EVENT_COL = {"疲労": "K", "塩害": "O", "アルカリ骨材反応": "S", "防食機能の低下": "W", "洗掘": "AA", "その他": "AE"}

DRAFT_HEADER = "&amp;R&amp;\"-,Bold\"&amp;14【下書き】技術者の確認前"


class MlitResult:
    def __init__(self, path: Path, warnings_: list[str], photos: list[dict], final: bool, pictures: int = 0):
        self.path = path
        self.pictures = pictures  # 貼り付けた写真の数（全景写真を含む）
        self.warnings = warnings_
        self.photos = photos   # {"番号", "ファイル", "構成要素", "部材番号", "想定する状況"}
        self.final = final


# ---------------------------------------------------------------- 値の整え方

def parse_confirmed_eval(value) -> dict[str, str]:
    """「診断（技術者記入）.技術的な評価」の1構成要素分を {想定する状況: A/B/C/－} にする。

    書き方は "活荷重B 地震B 豪雨・出水A" のような文字列、または {活荷重: B, ...} の形。
    """
    if value in (None, ""):
        return {}
    out: dict[str, str] = {}
    if isinstance(value, dict):
        items = [(str(k).replace("･", "・"), str(v or "").strip()) for k, v in value.items()]
    else:
        text = str(value).replace("･", "・")
        items = [(m.group(1), m.group(2)) for m in
                 re.finditer(r"(活荷重|地震|豪雨・出水|その他)\s*[:：]?\s*([ABCＡＢＣ\-－ー―]|対象外)", text)]
        if not items:
            raise BridgeError(f"診断（技術者記入）の技術的な評価が読み取れません: {value}"
                              "（「活荷重B 地震B 豪雨・出水A」のように書きます）")
    for k, v in items:
        if k not in SITUATIONS:
            raise BridgeError(f"診断（技術者記入）の想定する状況は {' / '.join(SITUATIONS)} のいずれかです: {k}")
        v = {"Ａ": "A", "Ｂ": "B", "Ｃ": "C"}.get(v, v.upper())
        if v in ("-", "ー", "―", "対象外", ""):
            v = "－"
        if v not in ("A", "B", "C", "－"):
            raise BridgeError(f"診断（技術者記入）の技術的な評価は A / B / C / － のいずれかです: {k} {v}")
        out[k] = v
    return out


def _number(v):
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return v
    s = str(v or "").strip().translate(str.maketrans("０１２３４５６７８９．", "0123456789."))
    s = re.sub(r"\s*(m|ｍ|メートル)$", "", s)
    if re.fullmatch(r"-?\d+(\.\d+)?", s):
        return float(s) if "." in s else int(s)
    return None


def _wareki(v) -> str:
    if isinstance(v, datetime):
        v = v.date()
    if isinstance(v, str) and re.fullmatch(r"\d{4}-\d{1,2}-\d{1,2}", v.strip()):
        try:
            v = date(*map(int, v.strip().split("-")))
        except ValueError:
            return v
    if isinstance(v, date):
        n = v.year - 2018
        return f"令和{'元' if n == 1 else n}年{v.month}月{v.day}日" if n >= 1 else f"{v.year}年{v.month}月{v.day}日"
    return str(v or "")


def structure_types(template: Path = TEMPLATE) -> dict[str, list[str]]:
    """付表-1-1 の構造形式一覧（プルダウンの選択肢）を読む。"""
    from openpyxl import load_workbook
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        wb = load_workbook(template, read_only=True, data_only=True)
    try:
        ws = wb[LIST_SHEET]
        rows = {i: [x.value for x in r] for i, r in enumerate(ws.iter_rows(min_col=2, max_col=6), 1)}
        out = {}
        for key, (_, first, last) in S1_TYPES.items():
            vals = []
            for i in range(first, last + 1):
                b, c, d, _e, f = rows[i]
                vals.append(str(f) if f else f"{b}-{c}" + (f"_{d}" if d and key == "上部構造形式" else ""))
            out[key] = vals
        return out
    finally:
        wb.close()


def match_type(value, choices: list[str]) -> str | None:
    """「121」「Ｉ桁（非合成）」「121-①鋼橋…_Ｉ桁（非合成）」のどれでも、一覧の値にそろえる。"""
    v = "" if value is None else str(value).strip()
    if not v:
        return None
    if v in choices:
        return v
    by_code = [c for c in choices if c.split("-", 1)[0] == v]
    if len(by_code) == 1:
        return by_code[0]
    by_name = [c for c in choices if c.split("-", 1)[1] == v or c.rsplit("_", 1)[-1] == v]
    return by_name[0] if len(by_name) == 1 else None


# ---------------------------------------------------------------- XMLの書き換え

_CTRL = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _cell_xml(ref: str, style: str, value) -> str:
    s = f' s="{style}"' if style else ""
    if value is None:  # 空にする（写真を貼った枠の案内文など）
        return f'<c r="{ref}"{s}/>'
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f'<c r="{ref}"{s}><v>{value}</v></c>'
    text = _CTRL.sub("", str(value)).replace("\r\n", "\n").replace("\r", "\n")
    return f'<c r="{ref}"{s} t="inlineStr"><is><t xml:space="preserve">{escape(text)}</t></is></c>'


def _set_cells(xml: str, values: dict[str, object]) -> str:
    for ref, value in values.items():
        pat = re.compile(rf'<c r="{ref}"((?:\s+[\w:]+="[^"]*")*)\s*(?:/>|>.*?</c>)', re.S)
        m = pat.search(xml)
        if not m:
            raise BridgeError(f"様式のセル {ref} が見つかりません（様式の版が変わった可能性があります）")
        style = re.search(r'\ss="(\d+)"', m.group(1))
        xml = xml[:m.start()] + _cell_xml(ref, style.group(1) if style else "", value) + xml[m.end():]
    return xml


def _set_cached(xml: str, sheet1: dict[str, object]) -> str:
    """様式-1 を参照する式（='様式-1'!AS5 など）の計算結果を入れておく（再計算しないソフトでも表示されるように）。"""
    def repl(m):
        ref, attrs, src = m.group(1), m.group(2), m.group(3).replace("$", "")
        attrs = re.sub(r'\st="[^"]*"', "", attrs)
        v = sheet1.get(src)
        if v is None:
            return m.group(0)
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            return f'<c r="{ref}"{attrs}><f>\'様式-1\'!{m.group(3)}</f><v>{v}</v></c>'
        return f'<c r="{ref}"{attrs} t="str"><f>\'様式-1\'!{m.group(3)}</f><v>{escape(str(v))}</v></c>'
    return re.sub(r'<c r="([A-Z]+\d+)"((?:\s+[\w:]+="[^"]*")*)><f>\'様式-1\'!(\$?[A-Z]+\$?\d+)</f>(?:<v>[^<]*</v>)?</c>', repl, xml)


def _add_header(xml: str) -> str:
    hf = f"<headerFooter><oddHeader>{DRAFT_HEADER}</oddHeader></headerFooter>"
    m = re.search(r"<pageSetup[^>]*/>", xml)
    if not m:
        raise BridgeError("様式に印刷設定がありません")
    return xml[:m.end()] + hf + xml[m.end():]


# ---------------------------------------------------------------- 差し込み

def build_values(insp: Inspection, template: Path = TEMPLATE) -> tuple[dict[str, dict[str, object]], list[str], list[dict]]:
    """様式に差し込むセルの値、確認事項、写真番号の割り当てを返す。"""
    b = insp.bridge
    notes: list[str] = []
    s1: dict[str, object] = {}
    s2: dict[str, object] = {}
    s3: dict[str, object] = {}

    # 様式-1 諸元
    for key, ref in S1_FIELDS.items():
        v = b.get(key)
        if v in (None, ""):
            continue
        if key in ("緯度", "経度", "橋長", "幅員", "架設年度"):
            num = _number(v)
            if num is None and not (key == "架設年度" and str(v).strip() == "不明"):
                notes.append(f"様式1「{key}」は数値で記入する欄です: {v}（そのまま差し込みました）")
            v = num if num is not None else str(v)
        if key in S1_CHOICES and str(v) not in S1_CHOICES[key]:
            notes.append(f"様式1「{key}」は {' / '.join(S1_CHOICES[key])} から選ぶ欄です: {v}（そのまま差し込みました）")
        s1[ref] = v
    if b.get("定期点検実施年月日"):
        s1["Y18"] = _wareki(b["定期点検実施年月日"])
    inspectors = b.get("定期点検者") or []
    if isinstance(inspectors, str):
        inspectors = [inspectors]
    for ref, name in zip(("AN18", "AV18"), inspectors):
        s1[ref] = str(name)
    if len(inspectors) > 2:
        notes.append("様式1の定期点検者の欄は2つです。3人目以降は差し込んでいません")

    types = structure_types(template)
    for key, (ref, _, _) in S1_TYPES.items():
        raw = b.get(key)
        if raw in (None, "") and key == "上部構造形式" and b.get("橋梁形式"):
            notes.append(f"様式1「上部構造形式」は付表-1-1の一覧から選ぶ欄です。「橋梁形式：{b['橋梁形式']}」に当たる形式を"
                         "「上部構造形式」に記入してください（例：121 または Ｉ桁（非合成））")
            continue
        if raw in (None, ""):
            notes.append(f"様式1「{key}」が未記入です（付表-1-1の一覧から選びます）")
            continue
        hit = match_type(raw, types[key])
        if hit:
            s1[ref] = hit
        else:
            notes.append(f"様式1「{key}：{raw}」が付表-1-1の一覧にありません。コード（例：121）または一覧の名称で記入してください")

    # 健全性の診断の区分・技術的な評価：技術者の確定値だけ
    fin = normalize_soundness(insp.final.get("健全性の診断の区分"))
    if fin and insp.final.get("確定者"):
        s1["A14"] = ROMAN[fin]
    else:
        notes.insert(0, "健全性の診断の区分が未確定（区分・確定者が未記入）のため、様式1の区分は空欄です。"
                        "知識と技能を有する技術者が「診断（技術者記入）」に記入してから出力し直してください")
    confirmed_raw = insp.final.get("技術的な評価") or {}
    if not isinstance(confirmed_raw, dict):
        raise BridgeError("診断（技術者記入）の技術的な評価は「構成要素名: 活荷重B 地震B …」の形で書きます")
    unknown = set(confirmed_raw) - set(S1_ROWS) - set(COMPONENTS)
    if unknown:
        raise BridgeError(f"診断（技術者記入）の技術的な評価に不明な構成要素があります: {', '.join(unknown)}")
    confirmed = {k: parse_confirmed_eval(v) for k, v in confirmed_raw.items()}
    if not any(confirmed.values()):
        notes.insert(1 if "A14" not in s1 else 0,
                     "技術的な評価結果が未確定のため、様式1・様式2の A/B/C は空欄です（AIの案は差し込みません）")
    else:
        missing = [n for n in S1_ROWS if n in [c.name for c in insp.components] + ["橋（全体として）"] and not confirmed.get(n)]
        if missing:
            notes.append(f"技術的な評価結果（確定）が未記入の構成要素があります: {'、'.join(missing)}")
    others = {c.name: c.other_situation for c in insp.components}
    for name, row in S1_ROWS.items():
        ev = confirmed.get(name) or {}
        for sit, col in S1_EVAL_COL.items():
            if ev.get(sit):
                s1[f"{col}{row}"] = ev[sit]
        if ev.get("その他") and ev["その他"] != "－":
            other = others.get(name) or ("、".join(v for v in others.values() if v) if name == "橋（全体として）" else "")
            if other:
                s1[f"AP{row}"] = other
    if any(c.name == "その他" for c in insp.components):
        notes.append("構成要素「その他」は様式1に行がありません。様式2の状況写真と様式3の所見に記録してください")

    # 写真番号の割り当て（様式2の並び順）
    photos: list[dict] = []
    for c in insp.components:
        for rec in c.records:
            for f in rec.photos:
                photos.append({"番号": len(photos) + 1, "ファイル": f, "構成要素": c.name, "記録": rec,
                               "部材番号": rec.member_no, "想定する状況": "、".join(rec.situations)})
    if len(photos) > S2_MAX_PHOTOS:
        notes.append(f"状況写真が {len(photos)} 枚あります。様式2（道路橋データベース）に登録できるのは {S2_MAX_PHOTOS} 枚までのため、"
                     f"{S2_MAX_PHOTOS + 1}枚目以降は差し込んでいません。技術的な評価の根拠として必要な写真を選んでください")
    no_sit = sum(1 for p in photos if not p["記録"].situations)
    if no_sit:
        notes.append(f"「想定する状況」が書かれていない状態の記録の写真が {no_sit} 枚あります。"
                     "様式1の写真番号の欄と様式2の想定する状況は、書かれたものだけ差し込みました")

    # 様式-1 写真番号
    by_cell: dict[str, list[int]] = {}
    for p in photos[:S2_MAX_PHOTOS]:
        row = S1_ROWS.get(p["構成要素"])
        if not row or row == 22:
            continue
        for sit in p["記録"].situations:
            by_cell.setdefault(f"{S1_PHOTO_COL[sit]}{row + 1}", []).append(p["番号"])
    for ref, nums in by_cell.items():
        s1[ref] = ",".join(map(str, nums))

    # 様式-2 状況写真
    for p in photos[:S2_MAX_PHOTOS]:
        i = p["番号"] - 1
        r0 = 7 + 19 * (i // 2)
        col = S2_SIDE[i % 2]
        rec = p["記録"]
        s2[f"{col['構成要素']}{r0}"] = p["構成要素"]
        if rec.situations:
            sit = rec.situations[0]
            s2[f"{col['想定する状況']}{r0 + 1}"] = S2_SITUATION_CODE[sit]
            if sit == "その他" and others.get(p["構成要素"]):
                s2[f"{col['その他の状況']}{r0 + 1}"] = others[p["構成要素"]]
            state = (confirmed.get(p["構成要素"]) or {}).get(sit)
            if state in ("A", "B", "C"):
                s2[f"{col['状態']}{r0 + 1}"] = state
            if len(rec.situations) > 1:
                notes.append(f"写真{p['番号']:02d}（{p['ファイル']}）は想定する状況が複数あります。様式2には最初の「{sit}」を差し込みました")
        if rec.span:
            s2[f"{col['径間']}{r0 + 17}"] = rec.span
        if rec.member_no:
            s2[f"{col['部材番号']}{r0 + 17}"] = rec.member_no
        remark = " ".join(x for x in (rec.member_type, rec.deformation) if x)
        if rec.change:
            remark += f"（前回との比較：{rec.change}）"
        if rec.note:
            remark += ("。" if remark else "") + rec.note
        if remark:
            s2[f"{col['備考']}{r0 + 18}"] = remark

    # 様式-3 特定事象・前提・特記事項・所見
    comps = {c.name: c for c in insp.components}
    unplaced_events, assumed_none = [], []
    per_comp = {ev for c in insp.components for ev, v in c.events.items() if v}
    for name, row in S3_ROWS.items():
        c = comps.get(name)
        if c is None:
            continue  # 記録のない構成要素の行は空欄（該当しない場合は技術者が「－」を記入）
        for ev, col in S3_EVENT_COL.items():
            ref = f"{col}{row}"
            val = (c.events.get(ev) if c else "") or ""
            if not val:
                bridge_val = insp.specific_events.get(ev) or ""
                if bridge_val == "無":
                    val = "無"
                elif bridge_val == "有":
                    if ev in per_comp:
                        val = "無"
                        assumed_none.append(ev)
                    else:
                        unplaced_events.append(ev)
            if val:
                s3[ref] = val
        if c.premise:
            s3[f"AI{row}"] = c.premise
        if c.special_notes:
            s3[f"AW{row}"] = c.special_notes
    for ev in sorted(set(unplaced_events), key=SPECIFIC_EVENTS.index):
        notes.append(f"特定事象「{ev}」が有ですが、どの構成要素かが書かれていません。様式3の該当部位の欄は空欄です"
                     f"（構成要素ごとの「特定事象（案）: {{{ev}: 有}}」で指定できます）")
    for ev in sorted(set(assumed_none), key=SPECIFIC_EVENTS.index):
        notes.append(f"特定事象「{ev}」は、構成要素ごとに「有」と書かれていない部位を「無」として差し込みました。確認してください")
    if insp.special_notes and not any(c.special_notes for c in insp.components):
        notes.append(f"特記事項「{insp.special_notes}」は様式3では該当部位ごとの欄です。構成要素ごとの「特記事項」に書くと差し込みます")
    if insp.premise and not any(c.premise for c in insp.components):
        notes.append("健全性の診断の区分の前提は様式3では該当部位ごとの欄です。構成要素ごとの「健全性の診断の区分の前提」に書くと差し込みます"
                     "（今回は所見の欄に書きました）")
    findings = [f"【{c.name}】{c.finding}" for c in insp.components if c.finding]
    if insp.premise and not any(c.premise for c in insp.components):
        findings.append(f"【健全性の診断の区分の前提】{insp.premise}")
    if findings:
        s3["K21"] = "\n".join(findings)
    return {"様式-1": s1, "様式-2": s2, "様式-3": s3}, notes, photos


def _keep_preset(xml: str, values: dict[str, object]) -> dict[str, object]:
    """様式に最初から「－」（該当しない）が入っているセルは上書きしない。"""
    out = {}
    for ref, v in values.items():
        m = re.search(rf'<c r="{ref}"[^>]*?t="s"[^>]*><v>(\d+)</v>', xml)
        out[ref] = v
        if m:
            out[ref] = ("__preset__", int(m.group(1)), v)
    return out


# ---------------------------------------------------------------- 写真の貼り付け

EMU_PER_PX = 9525
PHOTO_MAX_PX = 1600       # 長辺をこの大きさまで縮める（様式のファイルを重くしない）
MDW = 7                   # 列幅（文字数）を画素にするときの最大数字幅（目安）
PHOTO_SLOTS = {           # 写真を置く枠（左上・右下のセル、1始まりの列番号・行番号）
    "全景写真": ("様式-1", (16, 37), (34, 48)),                                 # P37:AH48
}


def _s2_slot(i: int):
    r0 = 7 + 19 * (i // 2)
    return ("様式-2", (3, r0 + 3), (13, r0 + 15)) if i % 2 == 0 else ("様式-2", (18, r0 + 3), (28, r0 + 15))


def _sheet_geometry(xml: str):
    """列幅・行高を画素で返す関数（様式のXMLから。画面の表示と多少ずれるので、余白を見て配置する）。"""
    fmt = re.search(r"<sheetFormatPr[^>]*>", xml).group(0)
    m = re.search(r'defaultColWidth="([\d.]+)"', fmt)
    dcw = float(m.group(1)) if m else 9.0
    drh = float(re.search(r'defaultRowHeight="([\d.]+)"', fmt).group(1))
    cols = [(int(a), int(b), float(w)) for a, b, w in re.findall(r'<col min="(\d+)" max="(\d+)" width="([\d.]+)"', xml)]
    rows = {int(r): float(h) for r, h in re.findall(r'<row r="(\d+)"[^>]*?\sht="([\d.]+)"', xml)}

    def col_px(c):
        w = next((w for a, b, w in cols if a <= c <= b), dcw)
        return int(w * MDW + 5)

    def row_px(r):
        return rows.get(r, drh) * 96 / 72
    return col_px, row_px


def _anchor_xml(n: int, rid: str, name: str, descr: str, slot, size, geom) -> str:
    """枠の中央に、縦横比を保って収まるように置く（oneCellAnchor）。"""
    col_px, row_px = geom
    (c1, r1), (c2, r2) = slot
    box_w = sum(col_px(c) for c in range(c1, c2 + 1))
    box_h = sum(row_px(r) for r in range(r1, r2 + 1))
    w, h = size
    scale = min(box_w * 0.94 / w, box_h * 0.94 / h)
    pw, ph = w * scale, h * scale
    x, y = (box_w - pw) / 2, (box_h - ph) / 2
    c, r = c1, r1
    while x >= col_px(c) and c < c2:
        x -= col_px(c)
        c += 1
    while y >= row_px(r) and r < r2:
        y -= row_px(r)
        r += 1
    e = EMU_PER_PX
    return (f'<xdr:oneCellAnchor><xdr:from><xdr:col>{c - 1}</xdr:col><xdr:colOff>{int(x * e)}</xdr:colOff>'
            f'<xdr:row>{r - 1}</xdr:row><xdr:rowOff>{int(y * e)}</xdr:rowOff></xdr:from>'
            f'<xdr:ext cx="{int(pw * e)}" cy="{int(ph * e)}"/>'
            f'<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{n + 1}" name="{escape(name)}" descr="{escape(descr, {chr(34): "&quot;"})}"/>'
            '<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>'
            f'<xdr:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="{rid}"/>'
            '<a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
            f'<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{int(pw * e)}" cy="{int(ph * e)}"/></a:xfrm>'
            '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>')


def find_photo(photos_dir: Path, name: str) -> Path | None:
    """photos/ の中から写真を探す（直下になければ下のフォルダも探す）。photos/ の外は見ない。"""
    base = photos_dir.resolve()
    cand = (base / name).resolve()
    if base in cand.parents and cand.is_file():
        return cand
    if "/" in name or "\\" in name:
        return None
    hits = sorted(p for p in base.rglob(name) if p.is_file())
    return hits[0] if hits else None


def load_jpeg(path: Path) -> tuple[bytes, tuple[int, int]]:
    """写真の向き（撮影時の回転情報）を直し、長辺 PHOTO_MAX_PX 以下の JPEG にする。"""
    from io import BytesIO

    from PIL import Image, ImageOps
    with Image.open(path) as im:
        im = ImageOps.exif_transpose(im).convert("RGB")
        im.thumbnail((PHOTO_MAX_PX, PHOTO_MAX_PX))
        buf = BytesIO()
        im.save(buf, "JPEG", quality=85)
        return buf.getvalue(), im.size


def plan_pictures(insp: Inspection, photos: list[dict], photos_dir: Path | None, notes: list[str]) -> list[dict]:
    """貼り付ける写真の一覧（シート・オブジェクト名・JPEG・枠）を作る。見つからない写真は確認事項にする。"""
    if photos_dir is None:
        return []
    try:
        import PIL  # noqa: F401
    except ImportError:
        notes.append("写真を貼るための部品（Pillow）が入っていないため、写真は貼り付けていません（pip install Pillow）")
        return []
    wanted = []
    if insp.bridge.get("全景写真"):
        wanted.append(("全景写真", str(insp.bridge["全景写真"]), PHOTO_SLOTS["全景写真"], None))
    else:
        notes.append("全景写真が未指定です（「橋梁.全景写真」に写真ファイル名を書くと様式1に貼ります）")
    for p in photos[:S2_MAX_PHOTOS]:
        wanted.append((f"写真{p['番号']:02d}", p["ファイル"], _s2_slot(p["番号"] - 1), p))
    pics, missing = [], []
    for name, file, slot, p in wanted:
        path = find_photo(photos_dir, file)
        if path is None:
            missing.append(file)
            continue
        try:
            data, size = load_jpeg(path)
        except Exception as e:  # 壊れた画像・対応しない形式
            notes.append(f"写真 {file} を読み込めないため貼っていません（{type(e).__name__}）")
            continue
        pics.append({"sheet": slot[0], "name": name, "file": file, "data": data, "size": size, "slot": slot[1:]})
        if p is not None:
            p["貼付"] = True
    if missing:
        notes.append(f"photos/ に見つからない写真があり、貼っていません: {'、'.join(missing)}")
    return pics


def _drawing_parts(sheet: str, sheet_xml: str, pics: list[dict], seq: int):
    """シート1枚分の drawing と rels、画像ファイルを作る。"""
    geom = _sheet_geometry(sheet_xml)
    anchors, rels, media = [], [], {}
    for i, pic in enumerate(pics, 1):
        fname = f"kenkon_{seq}_{i:02d}.jpeg"
        media[f"xl/media/{fname}"] = pic["data"]
        rels.append(f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" '
                    f'Target="../media/{fname}"/>')
        anchors.append(_anchor_xml(i, f"rId{i}", pic["name"], pic["file"], pic["slot"], pic["size"], geom))
    drawing = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
               '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
               'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' + "".join(anchors) + "</xdr:wsDr>")
    drels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
             '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + "".join(rels) + "</Relationships>")
    return drawing, drels, media


def _add_drawing_ref(xml: str, rid: str) -> str:
    tag = f'<drawing r:id="{rid}"/>'
    i = xml.find("<extLst>")
    i = i if i >= 0 else xml.rfind("</worksheet>")
    return xml[:i] + tag + xml[i:]


def write_mlit(insp: Inspection, out_path: str | Path, final: bool = False, template: Path = TEMPLATE,
               photos_dir: Path | None = None) -> MlitResult:
    if not template.is_file():
        raise BridgeError(f"国交省の点検記録様式が見つかりません: {template}")
    if final and not (normalize_soundness(insp.final.get("健全性の診断の区分")) and insp.final.get("確定者")):
        raise BridgeError("健全性の診断の区分が確定していないため、下書き表示を外せません（--final は技術者の確定後のみ）")
    values, notes, photos = build_values(insp, template)
    pics = plan_pictures(insp, photos, photos_dir, notes)
    from openpyxl.utils import get_column_letter
    for pic in pics:  # 貼った枠の案内文（「概ねこのセル枠内に…」）は消してよい（様式の注意事項）
        (c, r), _ = pic["slot"]
        values[pic["sheet"]][f"{get_column_letter(c)}{r}"] = None
    by_sheet = {sh: [p for p in pics if p["sheet"] == sh] for sh in SHEET_XML}
    drawn = {sh: (f"xl/drawings/kenkon_drawing{n}.xml", f"rIdKenkon{n}")
             for n, sh in enumerate(SHEET_XML, 1) if by_sheet[sh]}
    extra: dict[str, bytes] = {}

    with zipfile.ZipFile(template) as zin:
        shared = re.findall(r"<si>(.*?)</si>", zin.read("xl/sharedStrings.xml").decode("utf-8"), re.S)
        out = Path(out_path)
        out.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp = tempfile.mkstemp(suffix=".xlsx", dir=out.parent)
        try:
            with open(fd, "wb") as fh, zipfile.ZipFile(fh, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    sheet = next((k for k, v in SHEET_XML.items() if v == item.filename), None)
                    if sheet:
                        xml = data.decode("utf-8")
                        vals = {}
                        for ref, v in _keep_preset(xml, values[sheet]).items():
                            if isinstance(v, tuple):
                                preset = re.sub(r"<[^>]+>", "", shared[v[1]])
                                if preset.strip() == "－":
                                    if v[2] not in ("－", "無"):
                                        notes.append(f"{sheet} {ref} は様式で「－」（該当しない）とされている欄のため、「{v[2]}」は差し込んでいません")
                                    continue
                                v = v[2]
                            vals[ref] = v
                        xml = _set_cells(xml, vals)
                        if sheet != "様式-1":
                            xml = _set_cached(xml, values["様式-1"])
                        if not final:
                            xml = _add_header(xml)
                        if sheet in drawn:
                            path, rid = drawn[sheet]
                            drawing, drels, media = _drawing_parts(sheet, xml, by_sheet[sheet], list(drawn).index(sheet) + 1)
                            extra[path] = drawing.encode("utf-8")
                            extra[path.replace("drawings/", "drawings/_rels/") + ".rels"] = drels.encode("utf-8")
                            extra.update(media)
                            xml = _add_drawing_ref(xml, rid)
                        data = xml.encode("utf-8")
                    elif any(item.filename == v.replace("worksheets/", "worksheets/_rels/") + ".rels"
                             for k, v in SHEET_XML.items() if k in drawn):
                        sh = next(k for k, v in SHEET_XML.items() if item.filename == v.replace("worksheets/", "worksheets/_rels/") + ".rels")
                        path, rid = drawn[sh]
                        rel = (f'<Relationship Id="{rid}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" '
                               f'Target="../drawings/{Path(path).name}"/>')
                        data = data.decode("utf-8").replace("</Relationships>", rel + "</Relationships>").encode("utf-8")
                    elif item.filename == "[Content_Types].xml" and drawn:
                        xml = data.decode("utf-8")
                        if 'Extension="jpeg"' not in xml:
                            xml = xml.replace("<Default ", '<Default Extension="jpeg" ContentType="image/jpeg"/><Default ', 1)
                        for path, _ in drawn.values():
                            xml = xml.replace("</Types>", f'<Override PartName="/{path}" '
                                              'ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>')
                        data = xml.encode("utf-8")
                    elif item.filename == "xl/workbook.xml":
                        xml = data.decode("utf-8")
                        xml = xml.replace('<calcPr calcId="191029"/>', '<calcPr calcId="191029" fullCalcOnLoad="1"/>')
                        n_blocks = max(3, (min(len(photos), S2_MAX_PHOTOS) + 1) // 2)
                        xml = xml.replace("'様式-2'!$A$1:$AD$63", f"'様式-2'!$A$1:$AD${6 + 19 * n_blocks}")
                        data = xml.encode("utf-8")
                    zout.writestr(item, data)
                for name, blob in extra.items():
                    zout.writestr(name, blob)
            Path(tmp).replace(out)
        except BaseException:
            Path(tmp).unlink(missing_ok=True)
            raise
    return MlitResult(out, notes, photos, final, pictures=len(pics))
