"""緊急時の連絡体制（事故・災害のときの連絡の順番の図と、連絡先の表）。業務計画書の 〔緊急連絡体制〕。

- 連絡先は drafts/緊急連絡先.csv（区分・機関名・担当・電話・夜間・休日・住所・備考）。最寄りの消防署・警察署・救急病院・
  労働基準監督署などの名称と電話は、技術者が確かめて書く（プログラムも AI も調べて埋めない）。
- 発注者（監督職員）・受注者（主任技術者）の氏名・電話は、欄が空なら業務台帳と会社情報から入れる。
- 連絡の順番は、共通仕様書 第1132条第8項（事故等が発生したら直ちに監督職員に報告し、監督職員が指示する様式で
  事故報告書を速やかに提出する）と、これまでの報告書の図（事故発生 → 119・110 → 主任技術者 → 監督職員）による。
- output/緊急連絡体制.docx は、現地に持って行くための1枚。
"""

from __future__ import annotations

import csv
import io
from dataclasses import dataclass, field
from pathlib import Path

LIST_NAME = "緊急連絡先.csv"          # drafts/ に置く
OUT_NAME = "緊急連絡体制.docx"
COLUMNS = ("区分", "機関名", "担当", "電話", "夜間・休日", "住所・備考")
TOKEN = "〔緊急連絡体制〕"
OWNER, SELF = "発注者（監督職員）", "受注者（主任技術者）"
FIRE, POLICE, HOSPITAL, LABOR = "消防・救急", "警察", "救急病院", "労働基準監督署"
KINDS = (OWNER, SELF, FIRE, POLICE, HOSPITAL, LABOR, "埋設物等の管理者", "その他")
_NEAR = {FIRE: "最寄りの消防署", POLICE: "最寄りの警察署", HOSPITAL: "最寄りの救急病院", LABOR: "管轄の労働基準監督署"}
BASIS = "栃木県 業務委託共通仕様書（令和2年度版）第1132条第8項"


class EmergencyError(ValueError):
    pass


@dataclass
class Contact:
    kind: str
    name: str = ""
    person: str = ""
    phone: str = ""
    night: str = ""
    note: str = ""

    def row(self) -> list[str]:
        return [self.kind, self.name, self.person, self.phone, self.night, self.note]


@dataclass
class Result:
    path: Path
    contacts: list[Contact]
    made: bool
    pending: int = 0
    notes: list[str] = field(default_factory=list)


def default() -> list[Contact]:
    return [Contact(OWNER), Contact(SELF), Contact(FIRE, phone="119"), Contact(POLICE, phone="110"), Contact(HOSPITAL), Contact(LABOR)]


def read_list(path: Path) -> list[Contact]:
    raw = Path(path).read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:      # Excel で「CSV」保存したもの（Shift_JIS）
        try:
            text = raw.decode("cp932")
        except UnicodeDecodeError:
            raise EmergencyError(f"{Path(path).name} の文字コードを読めません（UTF-8 か Shift_JIS で保存してください）") from None
    rows = csv.DictReader(io.StringIO(text))
    if COLUMNS[0] not in [(c or "").strip() for c in rows.fieldnames or []]:
        raise EmergencyError(f"{Path(path).name} の1行目に「{COLUMNS[0]}」の列がありません")
    out = []
    for r in rows:
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if isinstance(v, str)}
        if any(r.get(c) for c in COLUMNS):
            out.append(Contact(*(r.get(c, "") for c in COLUMNS)))
    return out


def write_list(path: Path, contacts: list[Contact]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(COLUMNS)
        w.writerows(c.row() for c in contacts)


def contacts_of(project: Path, led=None) -> list[Contact]:
    """一覧（なければ標準の区分）に、空欄の発注者・受注者を業務台帳と会社情報から入れたもの。"""
    from . import ledger
    from .docx_writer import company_info
    from .plantables import _real
    project = Path(project)
    led = led if led is not None else ledger.load(project)
    f = project / "drafts" / LIST_NAME
    out = (read_list(f) if f.is_file() else []) or default()
    info, sup, team = company_info(), led.get("監督職員") or {}, led.get("体制") or {}
    for c in out:
        if c.kind == OWNER:
            c.name, c.person = c.name or _real(led.get("発注者")), c.person or _real(sup.get("氏名"))
            c.phone = c.phone or _real(sup.get("電話"))
        elif c.kind == SELF:
            c.name, c.person = c.name or _real(info.get("会社名")), c.person or _real(team.get("主任技術者"))
            c.phone = c.phone or _real(info.get("電話"))
    return out


def _need(v: str, what: str) -> str:
    return v or f"[要確認：{what}]"


def markdown(project: Path, led=None) -> str:
    from .flow import mark
    from .plantables import _cell
    try:
        items = contacts_of(project, led)
    except EmergencyError as e:
        return f"[要確認：緊急時の連絡先（{e}）]"
    lines = ["| " + " | ".join(COLUMNS) + " |", "|" + "---|" * len(COLUMNS)]
    for c in items:
        duty = c.kind in (OWNER, SELF)
        person = "監督職員" if c.kind == OWNER else "主任技術者"
        lines.append("| " + " | ".join(_cell(v) for v in (
            c.kind, _need(c.name, "発注者" if c.kind == OWNER else "会社名" if duty else _NEAR.get(c.kind, "機関名")),
            _need(c.person, f"{person}の氏名") if duty else c.person, _need(c.phone, "電話"),
            _need(c.night, "夜間・休日の連絡先") if duty else c.night, c.note)) + " |")
    first = {c.kind: c for c in reversed(items)}
    who = lambda c: "　".join(x.replace("、", "・") for x in (c.name, c.person, c.phone) if x) if c else ""  # noqa: E731
    call = "、".join(f"{k} {first[k].phone}".strip() if k in (FIRE, POLICE) else (first[k].name or k).replace("、", "・")
                    for k in (FIRE, POLICE, HOSPITAL) if k in first)
    steps = [("負傷者の救護・応急措置", "二次災害の防止", call), ("主任技術者への連絡", who(first.get(SELF)), "社内の関係者"),
             ("監督職員への報告（直ちに）", who(first.get(OWNER)), f"労働災害のとき：{LABOR}" if LABOR in first else ""),
             ("監督職員の指示による対応", "", ""), ("事故報告書の提出（速やかに）", "監督職員が指示する様式", "")]
    lines += ["", f"事故・災害が発生したときは、次の順に連絡する。監督職員には直ちに報告し、事故報告書を速やかに提出する（{BASIS}）。", "",
              mark("事故・災害の発生"), "", "| 照査・資料 | 作業 | 内訳 | 打合せ・協議 |", "|---|---|---|---|"]
    lines += [f"|  | {_cell(a)} | {_cell(b)} | {_cell(c)} |" for a, b, c in steps]
    return "\n".join(lines) + "\n"


def expand(text: str, project: Path, led=None) -> str:
    return text.replace(TOKEN, markdown(Path(project), led).rstrip("\n")) if TOKEN in text else text


def run(project_dir: str | Path, draft: bool = True) -> Result:
    """連絡先の一覧がなければ標準の区分で作り、現地に持って行く1枚（output/緊急連絡体制.docx）を作る。"""
    from . import ledger, review_plan
    from .docx_writer import markdown_to_docx
    project = Path(project_dir)
    led = ledger.load(project)
    f = project / "drafts" / LIST_NAME
    made = not f.is_file() or not read_list(f)
    if made:
        write_list(f, default())
    items = contacts_of(project, led)
    text = markdown(project, led)
    left = review_plan.pending(text)
    if not draft and left:
        raise EmergencyError(f"[要確認] が {left}件 残っているため、下書き表示を外せません（drafts/{LIST_NAME} と業務台帳に書く）")
    notes = [f"区分「{k}」の行がありません" for k in (OWNER, SELF, FIRE, POLICE) if k not in {c.kind for c in items}]
    out = markdown_to_docx(f"# 緊急時の連絡体制\n\n業務名：{led.get('業務名') or ''}\n\n{text}", project / "output" / OUT_NAME, draft=draft)
    return Result(out, items, made, left, notes)
