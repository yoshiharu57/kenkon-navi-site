"""業務のフローチャート（START → 作業 → … → 納品。左に照査・貸与資料、右に打合せ）。業務計画書・報告書の 〔業務フロー〕。

- 作業の並びは drafts/業務フロー.csv（1行に1つの作業。画面の「記録の表に書く」→「業務のフローチャート」で並べ替え・書き換え）。
  まだなければ、特記仕様書の業務内容の項目（なければ共通仕様書の設計種別の条の業務内容、業務台帳の業務内容）から案を作る。
- 案の順番は、設計計画 → 現地踏査 → 測量・地質 → 設計条件 → 各設計 → 協議資料 → 設計図 → 数量 → 報告書 → 納品（これまでの報告書の形）。
  照査は 設計条件・最後の設計・報告書作成 の3回、打合せは業務台帳の回数を、着手時・中間（均等に）・納品時に置く。
  どちらも置き場所の案で、作業の順番・照査と打合せの時期は技術者が決める。
- Word では罫線の表で描くので、Word の中でも文字を直せる。
"""

from __future__ import annotations

import csv
import io
import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

LIST_NAME = "業務フロー.csv"          # drafts/ に置く
OUT_NAME = "業務フロー.docx"
COLUMNS = ("作業", "内訳", "照査・資料", "打合せ・協議")
TOKEN = "〔業務フロー〕"
MARK = "<!-- 業務フロー -->"          # 次の表をフローチャートとして描く（docx_writer）
START, END = "ＳＴＡＲＴ", "納品"
_MARK = re.compile(r"^<!-- 業務フロー(?:：(.+?))? -->$")
_CIRCLED = "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳"


class FlowError(ValueError):
    pass


@dataclass
class Step:
    name: str
    parts: list[str] = field(default_factory=list)
    left: list[str] = field(default_factory=list)
    right: list[str] = field(default_factory=list)

    def row(self) -> list[str]:
        return [self.name, "、".join(self.parts), "、".join(self.left), "、".join(self.right)]


@dataclass
class Result:
    path: Path
    steps: list[Step]
    made: bool                       # 今回、案から一覧を作った
    source: str = ""
    notes: list[str] = field(default_factory=list)


def mark(start: str) -> str:
    """初めの枠の言葉を START から変えた印（緊急時の連絡の「事故・災害の発生」など）。"""
    return f"<!-- 業務フロー：{start} -->"


def start_of(line: str) -> str:
    """フローチャートの印なら、初めの枠の言葉。印でなければ空。"""
    m = _MARK.match(line)
    return (m.group(1) or START) if m else ""


def split(text: str) -> list[str]:
    """「、」で区切った言葉。かっこの中の「、」では分けない。"""
    out, depth = [""], 0
    for c in str(text or ""):
        depth = max(0, depth + (c in "（(") - (c in "）)"))
        if c in "、，" and not depth:
            out.append("")
        else:
            out[-1] += c
    return [x.strip() for x in out if x.strip()]


def numbered(parts: list[str]) -> list[str]:
    """内訳に ①② をつける（1つだけのとき・もう番号があるときはそのまま）。"""
    if len(parts) < 2 or any(p[0] in _CIRCLED for p in parts):
        return parts
    return [f"{_CIRCLED[i]} {p}" if i < len(_CIRCLED) else p for i, p in enumerate(parts)]


# ---- 案を作る ----

_DROP = re.compile(r"打合せ|打ち合わせ|時期|回数|方法$|^照査$|^納品$")
_PLAN = re.compile(r"^設計計画|計画準備|^業務計画")
_SLOTS = (("踏査", re.compile(r"現地踏査|^資料収集")), ("測量", re.compile(r"測量|地質|ボーリング|試験")),
          ("条件", re.compile(r"条件|基本事項")), ("協議", re.compile(r"関係機関")),
          ("図", re.compile(r"設計図$|図面作成$")), ("数量", re.compile(r"数量計算|工事費|事業費")), ("報告", re.compile(r"報告書")))
_HEADER = re.compile(r"(?:概略|予備|基本|詳細)設計(?:[（(].{1,3}[）)])?(?:業務)?$")


def _n(t: str) -> str:
    return re.sub(r"\s", "", unicodedata.normalize("NFKC", str(t or "")))


def _works(led) -> list[str]:
    return list(dict.fromkeys(w for x in led.get("業務内容") or [] if isinstance(x, dict) and (w := str(x.get("項目") or "").strip())))


def _source(project: Path, led) -> tuple[list[str], str]:
    """案のもとにする項目と、その出どころ。"""
    from . import outline, roadwork
    works = _works(led)
    items, name = outline.work_items(project)
    design = led.get("業務区分") == "設計"
    if design or len(works) < 5:
        plain = [x for x in items if not _DROP.search(x)]
        if len(plain) >= 3:
            return plain, f"特記仕様書（{Path(name).stem}）の業務内容の項目"
        matched = roadwork.matched_kinds(led)
        if matched:
            out, by_work = [], {w: k for w, k, _ in matched}
            for w in works:
                k = by_work.get(w)
                out += [w] + ([x for x in k.works if x not in k.conditional] if k else [])
            return [x for x in out if not _DROP.search(x)], "業務台帳の業務内容と、共通仕様書の" + "・".join(dict.fromkeys(k.article for _, k, _ in matched)) + "の業務内容"
    return [x for x in works if not _DROP.search(x)], "業務台帳の業務内容"


def _design(items: list[str], works: list[str]) -> list[Step]:
    slot: dict[str, list[str]] = {}
    plan, groups, now = "", [], None
    known = [_n(w) for w in works]

    def head(x: str) -> bool:
        return bool(_HEADER.search(_n(x))) or any(_n(x) == w for w in known)
    for x in items:
        if _PLAN.search(x):
            plan = plan or x
            continue
        key = next((k for k, p in _SLOTS if p.search(x)), "")
        if key:
            if x not in slot.setdefault(key, []):
                slot[key].append(x)
        elif head(x):
            now = Step(x)
            groups.append(now)
        elif now is None:
            now = Step("")
            groups.append(now)
            now.parts.append(x)
        elif x not in now.parts:
            now.parts.append(x)
    for g in groups:
        if not g.name:        # 項目の前に設計の名前がない：内訳のない設計の名前か、業務台帳の業務内容を題にする
            main = [w for w in works if not any(p.search(w) for _, p in _SLOTS)]
            same = next((h for h in groups if h.name and (not h.parts or main and _n(h.name) == _n(main[0]))), None)
            g.name = same.name if same else main[0] if main else "設計"
            if same:
                g.parts += [x for x in same.parts if x not in g.parts]
                groups = [h for h in groups if h is not same]
            break
    join = lambda key, default="": [Step("・".join(slot[key]))] if slot.get(key) else [Step(default)] if default else []  # noqa: E731
    return ([Step(plan or "設計計画")] + [Step(x) for x in slot.get("踏査", [])] + ([Step("測量・地質調査", slot["測量"])] if len(slot.get("測量", [])) > 1 else join("測量"))
            + join("条件", "設計条件の確認") + groups + join("協議") + join("図") + join("数量") + [Step("報告書作成")])


def _survey(items: list[str]) -> list[Step]:
    out: list[Step] = []
    for x in items:
        if "報告書" in x:
            continue
        head, _, rest = x.replace("　", " ").partition(" ")
        if rest.strip():      # 「オオタカ調査 繁殖兆候調査」のように、同じ言葉で始まるものは1つの枠にまとめる
            same = next((s for s in out if s.name == head), None)
            if same is None:
                out.append(same := Step(head))
            same.parts.append(rest.strip())
        elif not any(s.name == x for s in out):
            out.append(Step(x))
    if not any("計画" in s.name for s in out[:1]):
        out.insert(0, Step("計画準備"))
    return out + [Step("報告書作成")]


def draft(project: Path, led=None) -> tuple[list[Step], str, list[str]]:
    """作業の並びの案・もとにした資料・知らせること。"""
    from . import ledger
    project = Path(project)
    led = led if led is not None else ledger.load(project)
    items, source = _source(project, led)
    notes = []
    if not items:
        return [], source, ["業務台帳の業務内容が空です。業務台帳を書くか、特記仕様書の文字を取り出してから作ってください"]
    steps = _design(items, _works(led)) if led.get("業務区分") == "設計" else _survey(items)
    steps.append(Step(END))
    last = len(steps) - 2                  # 報告書作成
    cond = next((i for i, s in enumerate(steps) if _SLOTS[2][1].search(s.name)), 0)
    tail = [i for i in range(cond + 1, last) if not any(p.search(steps[i].name) for _, p in _SLOTS[3:])]
    steps[0].left.append("貸与資料")
    for no, at in zip("①②③", (cond, tail[-1] if tail else last - 1, last)):
        steps[max(at, 0)].left.append(f"照査{no}")
    times = (led.get("打合せ") or {}).get("回数")
    if not isinstance(times, (int, float)) or times < 1:
        notes.append("業務台帳に打合せの回数がないので、初回・中間・最終の3回を置きました")
        times = 3
    steps[0].right.append("初回打合せ")
    middle = max(0, int(times) - 2)
    span = list(range(cond, last)) if cond else list(range(1, last)) or [last]
    for k in range(middle):
        at = (span[0] if cond else (tail or span)[-1]) if middle == 1 else span[round(k * (len(span) - 1) / (middle - 1))]
        steps[at].right.append(f"中間打合せ{_CIRCLED[k]}" if middle > 1 and k < len(_CIRCLED) else "中間打合せ")
    if times >= 2:
        steps[-1].right.append("最終打合せ")
    return steps, source, notes


# ---- 一覧（drafts/業務フロー.csv） ----

def read_list(path: Path) -> list[Step]:
    raw = Path(path).read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:      # Excel で「CSV」保存したもの（Shift_JIS）
        try:
            text = raw.decode("cp932")
        except UnicodeDecodeError:
            raise FlowError(f"{Path(path).name} の文字コードを読めません（UTF-8 か Shift_JIS で保存してください）") from None
    rows = csv.DictReader(io.StringIO(text))
    if COLUMNS[0] not in [(c or "").strip() for c in rows.fieldnames or []]:
        raise FlowError(f"{Path(path).name} の1行目に「{COLUMNS[0]}」の列がありません")
    out = []
    for r in rows:
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if isinstance(v, str)}
        if r.get(COLUMNS[0]):
            out.append(Step(r[COLUMNS[0]], *(split(r.get(c, "")) for c in COLUMNS[1:])))
    return out


def write_list(path: Path, steps: list[Step]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(COLUMNS)
        w.writerows(s.row() for s in steps)


def steps_of(project: Path, led=None) -> tuple[list[Step], str, list[str]]:
    f = Path(project) / "drafts" / LIST_NAME
    if f.is_file() and (got := read_list(f)):
        return got, f"drafts/{LIST_NAME}", []
    return draft(project, led)


def missing(project: Path, led, steps: list[Step]) -> list[str]:
    """案のもとの項目のうち、フローに見当たらないもの。"""
    words = _n("／".join("／".join([s.name, *s.parts]) for s in steps))
    return [x for x in _source(Path(project), led)[0] if _n(x).replace(" ", "") not in words
            and not all(_n(p) in words for p in x.replace("　", " ").split(" ") if p)]


def markdown(project: Path, led=None) -> str:
    try:
        steps, _, _ = steps_of(project, led)
    except FlowError as e:
        return f"[要確認：業務のフローチャート（{e}）]"
    if not steps:
        return "[要確認：業務のフローチャート（業務台帳の業務内容が空。特記仕様書・設計書で確かめる）]"
    clean = lambda t: t.replace("|", "／")  # noqa: E731
    return "\n".join([MARK, "", f"| {COLUMNS[2]} | {COLUMNS[0]} | {COLUMNS[1]} | {COLUMNS[3]} |", "|---|---|---|---|"]
                     + [f"| {clean('、'.join(s.left))} | {clean(s.name)} | {clean('、'.join(s.parts))} | {clean('、'.join(s.right))} |" for s in steps]) + "\n"


def expand(text: str, project: Path, led=None) -> str:
    return text.replace(TOKEN, markdown(Path(project), led).rstrip("\n")) if TOKEN in text else text


def run(project_dir: str | Path, draft_mark: bool = True) -> Result:
    """一覧がなければ案から作り、フローチャートだけの Word（output/業務フロー.docx）を作る。"""
    from . import ledger
    from .docx_writer import markdown_to_docx
    project = Path(project_dir)
    led = ledger.load(project)
    f = project / "drafts" / LIST_NAME
    made = not f.is_file() or not read_list(f)
    steps, source, notes = steps_of(project, led)
    if not steps:
        raise FlowError(notes[0])
    if made:
        write_list(f, steps)
    elif gone := missing(project, led, steps):
        notes.append(f"業務内容の項目でフローに見当たらないもの：{'、'.join(gone[:8])}{' ほか' if len(gone) > 8 else ''}（言葉だけの目安）")
    out = markdown_to_docx(f"# 業務のフローチャート\n\n{markdown(project, led)}", project / "output" / OUT_NAME, draft=draft_mark)
    return Result(out, steps, made, source, notes)
