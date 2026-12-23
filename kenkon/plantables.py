"""業務計画書・報告書の 〔業務項目〕〔貸与資料〕 を表に置き換える。

- 〔業務概要〕：業務台帳の値の表。〔業務概要：履行期間〕 のように項目を1つ書くと値だけの文、「、」で区切るとその行だけの表。
- 〔業務項目〕：業務台帳の業務内容（項目・数量・単位・備考）。数量は台帳からそのまま写す（計算しない）。
- 〔使用する主な機器〕：行政情報の流出防止対策の機器の一覧（drafts/情報管理_機器.csv。パソコン・記録媒体）と、
  設計条件・調査条件の一覧の「計算プログラム」の行。現地作業の機器（点検車・測量機器など）は技術者が本文に書く。
- 〔貸与資料〕：貸与資料管理簿（drafts/貸与資料管理簿.csv）の資料名・形態・受領日、なければ業務台帳の貸与資料。
台帳・記録にないときは [要確認]。
"""

from __future__ import annotations

import re
from pathlib import Path

ITEMS = "〔業務項目〕"
LOANS = "〔貸与資料〕"
EQUIPMENT = "〔使用する主な機器〕"
OVERVIEW = "〔業務概要〕"
OVERVIEW_RE = re.compile(r"〔業務概要(?:[：:]([^〔〕\n]+))?〕")
OTHERS = "〔その他の事項〕"
CONTACT = "〔連絡体制〕"


def _cell(v) -> str:
    return str(v if v is not None else "").replace("|", "／").replace("\n", " ").strip()


def _qty(v) -> str:
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return _cell(v)


def items_markdown(project: Path, led=None) -> str:
    from . import ledger
    led = led if led is not None else ledger.load(Path(project))
    rows = [x for x in led.get("業務内容") or [] if isinstance(x, dict) and str(x.get("項目") or "").strip()]
    if not rows:
        return "[要確認：業務項目（業務台帳の業務内容が空。特記仕様書・設計書で確かめる）]"
    lines = ["| No. | 業務項目 | 数量 | 単位 | 備考 |", "|---|---|---|---|---|"]
    for n, x in enumerate(rows, 1):
        q = _qty(x.get("数量"))
        lines.append(f"| {n} | {_cell(x.get('項目'))} | {q or '[要確認：数量]'} | {_cell(x.get('単位')) or ('[要確認：単位]' if q else '')} "
                     f"| {_cell(x.get('備考'))} |")
    lines += ["", "（業務台帳の業務内容から写した。数量は設計書による）"]
    return "\n".join(lines) + "\n"


def loans_markdown(project: Path, led=None) -> str:
    from . import ledger, loans
    from .forms import wareki
    from datetime import date
    project = Path(project)
    path = project / "drafts" / loans.LIST_NAME
    rows: list[tuple[str, str, str, str]] = []
    src = f"貸与資料管理簿（drafts/{loans.LIST_NAME}）"
    if path.is_file():
        for x in loans.read_list(path):
            try:
                got = wareki(date.fromisoformat(x.received.strip().replace("/", "-"))) if x.received.strip() else ""
            except ValueError:
                got = x.received
            rows.append((x.name, x.form, got, x.note))
    if not rows:
        led = led if led is not None else ledger.load(project)
        rows = [(str(v).strip(), "", "", "") for v in led.get("貸与資料") or [] if str(v).strip()]
        src = "業務台帳の貸与資料"
    if not rows:
        return "[要確認：貸与資料（特記仕様書。貸与資料がなければ「なし」と書く）]"
    lines = ["| No. | 資料名 | 形態 | 受領日 | 備考 |", "|---|---|---|---|---|"]
    lines += [f"| {n} | {_cell(a)} | {_cell(b)} | {_cell(c)} | {_cell(d)} |" for n, (a, b, c, d) in enumerate(rows, 1)]
    lines += ["", f"（{src}から。貸与資料は管理簿で受領から返却まで管理する（共通仕様書 第1113条））"]
    return "\n".join(lines) + "\n"


def equipment_markdown(project: Path, led=None) -> str:
    from . import conditions, infosec, ledger
    project = Path(project)
    rows: list[tuple[str, str, str, str]] = []
    path = project / "drafts" / infosec.DEVICE_NAME
    if path.is_file():
        rows += [("パソコン・記録媒体", d.name, d.kind, d.measure) for d in infosec.load_devices(path)]
    led = led if led is not None else ledger.load(project)
    mode = conditions.mode_for(led)
    cpath = project / "drafts" / mode.list_name
    if cpath.is_file():
        rows += [("計算プログラム", x.value or x.item, x.item, x.note) for x in conditions.read_list(cpath, mode)
                 if x.kind == conditions.PROGRAM]
    if not rows:
        return (f"[要確認：業務で使うパソコン・記録媒体（「行政情報の流出防止対策の記録を作る」の機器の一覧 drafts/{infosec.DEVICE_NAME}）"
                "と計算プログラム（設計条件・調査条件の一覧）]")
    lines = ["| 区分 | 名称 | 種類・用途 | 備考 |", "|---|---|---|---|"]
    lines += [f"| {_cell(a)} | {_cell(b)} | {_cell(c)} | {_cell(d)} |" for a, b, c, d in rows]
    lines += ["", f"（行政情報の流出防止対策の機器の一覧（drafts/{infosec.DEVICE_NAME}）と、{mode.cond}の一覧の計算プログラムから）"]
    return "\n".join(lines) + "\n"


def _wareki_day(iso) -> str:
    from datetime import date
    from .forms import wareki
    try:
        return wareki(date.fromisoformat(str(iso)))
    except (TypeError, ValueError):
        return ""


def _real(v) -> str:
    """台帳の値（[要確認…] のままなら空）。"""
    t = str(v or "").strip()
    return "" if not t or t.startswith("[") else t


def overview_markdown(project: Path, led=None, only: str = "") -> str:
    from . import ledger
    from .docx_writer import company_info
    led = led if led is not None else ledger.load(Path(project))
    period = led.get("履行期間") or {}
    a, b = _wareki_day(period.get("着手")), _wareki_day(period.get("完了"))
    work = "、".join(f"{_cell(x.get('項目'))}" + (f" {_qty(x.get('数量'))}{_cell(x.get('単位'))}" if _qty(x.get("数量")) else "")
                    for x in led.get("業務内容") or [] if isinstance(x, dict) and _cell(x.get("項目")))
    rows = [("業務名", _real(led.get("業務名")) or "[要確認：業務名]"),
            ("業務番号", _real(led.get("業務番号")) or "[要確認：業務番号]"),
            ("業務箇所", _real(led.get("業務箇所")) or "[要確認：業務箇所]"),
            ("履行期間", f"{a} から {b} まで" if a and b else "[要確認：契約書の履行期間]"),
            ("業務内容", work or "[要確認：業務内容]"),
            ("発注者", _real(led.get("発注者")) or "[要確認：発注者]"),
            ("受注者", _real(company_info().get("会社名")) or "[要確認：会社名]")]
    names = [w for w in re.split(r"[、,]", re.sub(r"[\s　]+", "", only)) if w]
    if names:
        lost = [w for w in names if w not in dict(rows)]
        if lost:
            return f"[要確認：業務概要の項目「{'、'.join(lost)}」はない。{'・'.join(x for x, _ in rows)}から選ぶ]"
        if len(names) == 1:
            return dict(rows)[names[0]] + "\n"
        rows = [(x, y) for x, y in rows if x in names]
    return "\n".join(["| 項目 | 内容 |", "|---|---|"] + [f"| {x} | {_cell(y)} |" for x, y in rows] + ["", "（業務台帳から）"]) + "\n"


def contact_markdown(project: Path, led=None) -> str:
    from . import ledger
    from .docx_writer import company_info
    led = led if led is not None else ledger.load(Path(project))
    info = company_info()
    sup = led.get("監督職員") or {}
    team = led.get("体制") or {}
    rows = [("発注者", _real(led.get("発注者")) or "[要確認：発注者]", "監督職員 " + (_real(sup.get("氏名")) or "[要確認：氏名]"),
             _real(sup.get("電話")) or "[要確認]"),
            ("受注者", _real(info.get("会社名")) or "[要確認：会社名]", "主任技術者 " + (_real(team.get("主任技術者")) or "[要確認：主任技術者]"),
             _real(info.get("電話")) or "[要確認]")]
    if _real(team.get("照査技術者")):
        rows.append(("受注者", _real(info.get("会社名")) or "[要確認：会社名]", "照査技術者 " + _real(team.get("照査技術者")), _real(info.get("電話")) or "[要確認]"))
    lines = ["| 区分 | 連絡先 | 担当 | 電話 |", "|---|---|---|---|"] + [f"| {' | '.join(_cell(c) for c in r)} |" for r in rows]
    return "\n".join(lines + ["", "（業務台帳の発注者・監督職員・体制と会社情報から）"]) + "\n"


def others_markdown(project: Path, led=None) -> str:
    """業務計画書の「その他」：個人情報の取扱い・安全等の確保・行政情報流出防止対策・再委託（共通仕様書）を記録から。"""
    from . import ledger, privacy, subcontract
    project = Path(project)
    led = led if led is not None else ledger.load(project)
    team = led.get("体制") or {}
    pm = _real(privacy.manager_of(led))
    has_pv = privacy.has_records(project)
    im = _real(team.get("情報管理責任者"))
    lines = ["栃木県業務委託共通仕様書（令和2年度版、令和3年4月一部改訂）により、次の事項を守る。", ""]
    if pm:
        lines.append(f"- 個人情報の取扱い（第1131条）：管理の責任者は {pm} とし、個人情報を含む資料は個人情報管理台帳で入手から返却等まで管理する。")
    elif has_pv:
        lines.append("- 個人情報の取扱い（第1131条）：[要確認：個人情報管理台帳があるが、業務台帳の体制に管理の責任者がない]")
    else:
        lines.append("- 個人情報の取扱い（第1131条）：[要確認：個人情報を含む資料の有無と管理の責任者]")
    lines.append("- 安全等の確保（第1132条）：屋外で行う作業は、安全管理に書いたとおり安全を確保する。")
    lines.append("- 行政情報流出防止対策（第1136条）：" + (f"情報管理責任者は {im} とし、業務で使うパソコン・記録媒体は使用する主な機器に書いたものとする。"
                                                       if im else "[要確認：情報管理責任者（業務台帳の体制）と業務で使うパソコン・記録媒体の管理]"))
    spath = project / "drafts" / subcontract.LIST_NAME
    subs = subcontract.load(spath, []) if spath.is_file() else []
    if subs:
        lines.append("- 再委託（第1128条）：" + "、".join(f"{_cell(x.what) or '[要確認：再委託の内容]'}（{_cell(x.partner) or '[要確認：協力者]'}）" for x in subs)
                     + "。軽微な部分以外は発注者の承諾を得てから行う。")
    else:
        lines.append("- 再委託（第1128条）：[要確認：再委託の有無。ないときは「再委託は行わない」と書く]")
    lines += ["", "（業務台帳の体制・個人情報管理台帳・再委託の管理表から）"]
    return "\n".join(lines) + "\n"


def expand(text: str, project: Path, led=None) -> str:
    if ITEMS in text:
        text = text.replace(ITEMS, items_markdown(Path(project), led).rstrip("\n"))
    if OTHERS in text:
        text = text.replace(OTHERS, others_markdown(Path(project), led).rstrip("\n"))
    text = OVERVIEW_RE.sub(lambda m: overview_markdown(Path(project), led, m.group(1) or "").rstrip("\n"), text)
    if CONTACT in text:
        text = text.replace(CONTACT, contact_markdown(Path(project), led).rstrip("\n"))
    if EQUIPMENT in text:
        text = text.replace(EQUIPMENT, equipment_markdown(Path(project), led).rstrip("\n"))
    if LOANS in text:
        text = text.replace(LOANS, loans_markdown(Path(project), led).rstrip("\n"))
    return text
