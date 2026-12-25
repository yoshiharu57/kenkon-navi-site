"""前の業務から写す：業務ごとにほぼ同じこと（体制・使う機器・技術基準・緊急時の連絡先・発注者の様式）を、技術者が選んで新しい業務に入れる。

- 写すのは技術者が選んだものだけ。いまの業務に書いてある値・同じ行・同じ名前の様式は書き換えない（足すだけ）。
- 承諾日・認めた日・消去日・承諾の記録・備考は写さない（今回の業務で書く）。
- 業務名・数量・設計条件・監督職員など、前の業務だけのことは候補に出さない。前の業務の名前や番号が残っているものは注意をつける。
"""

from __future__ import annotations

import hashlib
import json
import shutil
from dataclasses import dataclass, field
from pathlib import Path

from . import basis, emergency, forms, infosec, ledger

NEW, SAME, WRITTEN = "写せる", "同じものがある", "別の値が書いてある"
TEAM, DEVICES, STANDARDS, CONTACTS, FORMS = "体制", "業務で使う機器・媒体", "使用する技術基準", "緊急時の連絡先", "発注者の様式と差し込み定義"
ROLES = ("主任技術者", "照査技術者", "担当技術者", "個人情報管理責任者", "情報管理責任者")
NOTES = {
    TEAM: "業務台帳の体制に入る。ほかの業務との重なりと資格は「技術者の配置」で確かめる。",
    DEVICES: "使用を認めた日・消去日・備考は写さない。情報管理責任者が今回の業務での使用を認めた日を書く。",
    STANDARDS: "承諾の申請日・承諾日・承諾の記録・備考は写さない。特記仕様書にある基準か、版が新しくなっていないかを確かめる。",
    CONTACTS: "発注者・受注者の行は業務台帳から入るので写さない。現場が変われば、最寄りの消防署・病院なども変わる。電話番号は確かめ直す。",
    FORMS: "様式（.xlsx）と差し込み定義を組で写す。発注者・年度が違えば、様式が変わっていないかを確かめる。",
}


class CarryError(ValueError):
    pass


@dataclass
class Item:
    group: str
    title: str
    detail: str
    data: dict
    state: str = NEW
    note: str = ""

    @property
    def key(self) -> str:
        """中身が変われば変わる印（画面を開いたあとに前の業務が変わったものを、気づかずに写さないため）。"""
        return hashlib.sha256(json.dumps([self.group, self.title, self.data], ensure_ascii=False, sort_keys=True).encode()).hexdigest()[:16]


@dataclass
class Result:
    items: list[Item] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)      # 読めなかった記録など

    def groups(self) -> list[tuple[str, str, list[Item]]]:
        return [(g, NOTES[g], [x for x in self.items if x.group == g]) for g in NOTES if any(x.group == g for x in self.items)]

    @property
    def new(self) -> list[Item]:
        return [x for x in self.items if x.state == NEW]


@dataclass(frozen=True)
class _List:
    """行を選んで写す記録の表。"""
    group: str
    name: str
    columns: tuple[str, ...]
    key: tuple[str, ...]         # 同じ行とみる列
    drop: tuple[str, ...]        # 写さない列


_LISTS = (
    _List(DEVICES, infosec.DEVICE_NAME, infosec.DEVICE_COLUMNS, ("機器・媒体", "使用者"), ("使用を認めた日", "業務完了後の消去日", "備考")),
    _List(STANDARDS, basis.LIST_NAME, basis.COLUMNS, ("基準名・版",), ("承諾の申請日", "承諾日", "承諾の記録", "備考")),
    _List(CONTACTS, emergency.LIST_NAME, emergency.COLUMNS, ("区分", "機関名"), ()),
)


def _real(v) -> str:
    t = str(v or "").strip()
    return "" if not t or t.startswith("[") else t


def _flat(v) -> str:
    return "".join(str(v).split())


def _read(path: Path) -> tuple[list[str], list[dict]]:
    from .web import tableedit
    try:
        head, rows = tableedit.read(path)
    except tableedit.TableError as e:
        raise CarryError(str(e)) from None
    return head, [dict(zip(head, r)) for r in rows]


def _names(led) -> list[str]:
    """前の業務だけの言葉。"""
    return [w for k in ("業務名", "業務番号", "業務箇所") if len(w := _flat(_real(led.get(k)))) >= 3]


def _left(text: str, names: list[str]) -> str:
    hit = [w for w in names if w in _flat(text)]
    return f"前の業務の言葉（{'、'.join(hit)}）が入っている。写したら直す" if hit else ""


def _team(src, dst) -> list[Item]:
    a, b = src.get("体制") or {}, dst.get("体制") or {}
    out = []
    for role in ROLES:
        v = a.get(role)
        many = isinstance(v, list)
        got = [x for x in map(_real, v if many else [v]) if x]
        if not got:
            continue
        raw = b.get(role)
        now = [x for x in map(_real, raw if isinstance(raw, list) else [raw]) if x]
        state = NEW if not now else SAME if [_flat(x) for x in now] == [_flat(x) for x in got] else WRITTEN
        out.append(Item(TEAM, role, "、".join(got), {"role": role, "value": got if many else got[0]}, state,
                        f"いまの業務：{'、'.join(now)}" if state == WRITTEN else ""))
    return out


def _rows(spec: _List, src: Path, dst: Path, names: list[str]) -> list[Item]:
    if not (src / "drafts" / spec.name).is_file():
        return []
    _, rows = _read(src / "drafts" / spec.name)
    have = {tuple(_flat(r.get(k, "")) for k in spec.key) for r in (_read(dst / "drafts" / spec.name)[1] if (dst / "drafts" / spec.name).is_file() else [])}
    out, seen = [], set()
    for r in rows:
        d = {c: _real(r.get(c)) for c in spec.columns if c not in spec.drop and _real(r.get(c))}
        if spec.group == CONTACTS and (r.get("区分") in (emergency.OWNER, emergency.SELF) or not d.get("機関名")):
            continue
        key = tuple(_flat(d.get(k, "")) for k in spec.key)
        if not d.get(spec.key[0]) or key in seen:
            continue
        seen.add(key)
        title = "　".join(d[k] for k in spec.key if d.get(k))
        detail = "｜".join(f"{c}：{v}" for c, v in d.items() if c not in spec.key)
        out.append(Item(spec.group, title, detail, d, SAME if key in have else NEW, _left("".join(d.values()), names)))
    return out


def _sheet_text(path: Path) -> str:
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        return "".join(str(c) for ws in wb.worksheets for row in ws.iter_rows(max_row=300, max_col=80, values_only=True) for c in row if c is not None)
    finally:
        wb.close()


def _forms(src: Path, dst: Path, names: list[str], res: Result) -> list[Item]:
    out = []
    for f in sorted((src / forms.PROJECT_DIR).glob("*.yaml")):
        try:
            d = forms.load_def(f)
            if not d.template.is_file():
                raise CarryError(f"様式「{d.template.name}」がありません")
            text = _sheet_text(d.template)
        except (forms.FormError, CarryError) as e:
            res.notes.append(f"{f.name} は写せません：{e}")
            continue
        except Exception as e:  # noqa: BLE001 - 壊れた Excel
            res.notes.append(f"{f.name} の様式を読めないので写せません（{type(e).__name__}）")
            continue
        fixed = [f"{c}「{s['値']}」" for c, s in d.cells.items() if _real(s.get("値"))]
        files = [f.name, d.template.name]
        there = [n for n in files if (dst / forms.PROJECT_DIR / n).exists()]
        same = [n for n in there if (dst / forms.PROJECT_DIR / n).read_bytes() == (src / forms.PROJECT_DIR / n).read_bytes()]
        state = SAME if len(same) == 2 else WRITTEN if len(there) > len(same) else NEW
        note = f"同じ名前で中身の違うファイルがある（{'、'.join(n for n in there if n not in same)}）" if state == WRITTEN else _left(text + "".join(fixed), names)
        sha = [hashlib.sha256((src / forms.PROJECT_DIR / n).read_bytes()).hexdigest() for n in files]
        out.append(Item(FORMS, d.name, f"様式：{d.template.name}｜差し込むセル {len(d.cells)}" + (f"｜決まった文字：{'、'.join(fixed[:8])}" if fixed else ""),
                        {"files": files, "sha": sha}, state, note))
    return out


def run(dst: str | Path, src: str | Path) -> Result:
    """前の業務（src）から、いまの業務（dst）に写せるもの。何も書き換えない。"""
    dst, src = Path(dst), Path(src)
    if dst.resolve() == src.resolve():
        raise CarryError("同じ業務からは写せません")
    a, b = ledger.load(src), ledger.load(dst)
    names, res = _names(a), Result()
    res.items += _team(a, b)
    for spec in _LISTS:
        try:
            res.items += _rows(spec, src, dst, names)
        except CarryError as e:
            res.notes.append(f"{spec.group}は写せません：{e}")
    res.items += _forms(src, dst, names, res)
    return res


# ---- 写す ----

def _save_ledger(dst: Path, items: list[Item]) -> None:
    path = dst / ledger.LEDGER_FILE
    d = json.loads(path.read_text(encoding="utf-8-sig"))
    team = dict(d.get("体制") or {})
    team.update({x.data["role"]: x.data["value"] for x in items})
    d["体制"] = team
    tmp = path.with_name(f".{path.name}.tmp")
    tmp.write_text(json.dumps(d, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    tmp.replace(path)


def _save_rows(dst: Path, spec: _List, items: list[Item]) -> None:
    from .web import tableedit
    path = dst / "drafts" / spec.name
    if spec.group == CONTACTS and not path.is_file():
        emergency.write_list(path, emergency.default())      # 119・110 などの標準の行を残す
    seen = tableedit.digest(path)
    head, rows = _read(path) if path.is_file() else (list(spec.columns), [])
    if missing := [c for c in spec.columns if c not in head]:
        raise CarryError(f"{spec.name} に「{'」「'.join(missing)}」の列がないので写せません")
    for x in items:
        blank = next((r for r in rows if spec.group == CONTACTS and r["区分"] == x.data["区分"] and not _real(r["機関名"])), None)
        if blank is not None:       # まだ書いていない「救急病院」などの行に入れる。書いてある欄は残す
            blank.update({c: v for c, v in x.data.items() if not _real(blank.get(c))})
        else:
            rows.append({c: x.data.get(c, "") for c in head})
    try:
        tableedit.save(path, [[r.get(c, "") for c in head] for r in rows], seen)
    except tableedit.TableError as e:
        raise CarryError(str(e)) from None


def apply(dst: str | Path, src: str | Path, keys) -> list[Item]:
    """選んだもの（Item.key）を写す。写せる状態でないものが1つでもあれば、何も書かずに CarryError。"""
    dst, src, keys = Path(dst), Path(src), set(keys)
    if not keys:
        raise CarryError("写すものを選んでください")
    picked = [x for x in run(dst, src).new if x.key in keys]
    if len(picked) != len(keys):
        raise CarryError("画面を開いたあとに、どちらかの業務の内容が変わっています（何も写していません）。もう一度選んでください")
    for spec in _LISTS:       # 書き始める前に、足せない表がないかを見る
        path = dst / "drafts" / spec.name
        if any(x.group == spec.group for x in picked) and path.is_file():
            head, _ = _read(path)
            if missing := [c for c in spec.columns if c not in head]:
                raise CarryError(f"{spec.name} に「{'」「'.join(missing)}」の列がないので写せません（何も写していません）")
    if team := [x for x in picked if x.group == TEAM]:
        _save_ledger(dst, team)
    for spec in _LISTS:
        if rows := [x for x in picked if x.group == spec.group]:
            _save_rows(dst, spec, rows)
    for x in picked:
        if x.group == FORMS:
            (dst / forms.PROJECT_DIR).mkdir(exist_ok=True)
            for n in x.data["files"]:
                if not (dst / forms.PROJECT_DIR / n).exists():
                    shutil.copyfile(src / forms.PROJECT_DIR / n, dst / forms.PROJECT_DIR / n)
    return picked
