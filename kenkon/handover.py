"""申し送り事項（次の設計・施工・維持管理などに向けた課題・留意事項）の一覧。報告書の 〔申し送り事項〕。

- drafts/申し送り事項.csv に1件1行で書く（技術者が書く）。設計概要書の「今後の課題」「その他留意事項」のもとになる。
- `python -m kenkon handover <フォルダ>` は、業務の記録のうち終わっていないもの（打合せの未処理の協議・指示事項、回答のない質疑、
  協議の記録のない貸与資料との相違）を候補の行として足す。載せるか、どう書くかは技術者が決める（「載せる」の列）。
- 候補のうち「載せる」を書いていないものは、報告書に出さず [要確認] にする。
"""

from __future__ import annotations

import csv
import io
import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

LIST_NAME = "申し送り事項.csv"          # drafts/ に置く
OUT_NAME = "申し送り事項.docx"
COLUMNS = ("申し送り先", "項目", "申し送る内容", "理由・経緯", "対応の案", "相手・関係機関", "もとの記録", "載せる")
STAGES = ("次の設計", "測量・地質調査", "用地・補償", "関係機関協議", "施工", "維持管理", "次回の点検・調査", "その他")
YES, NO = "載せる", "載せない"
HINT = "候補："                         # プログラムが足した行の「もとの記録」の頭
NONE = ("なし", "無し", "特になし")
TOKEN = "〔申し送り事項〕"
TOKEN_RE = re.compile(r"〔申し送り事項(?:[：:]([^〔〕\n]+))?〕")
TITLES = re.compile(r".*申し?送り?事項(?:リスト|一覧表?)?|(?:今後の|残された|.+に向け[たて]の?)(?:検討)?(?:課題|調査事項)(?:等?の?整理)?")


class HandoverError(ValueError):
    pass


@dataclass
class Item:
    stage: str = ""
    topic: str = ""
    text: str = ""
    why: str = ""
    plan: str = ""
    party: str = ""
    source: str = ""
    use: str = ""

    def row(self) -> list[str]:
        return [self.stage, self.topic, self.text, self.why, self.plan, self.party, self.source, self.use]

    @property
    def undecided(self) -> bool:
        """プログラムが足した候補で、載せるかをまだ決めていない。"""
        return self.source.startswith(HINT) and self.use not in (YES, NO)

    @property
    def none(self) -> bool:
        """申し送ることがない、と書いた行。"""
        return self.text in NONE

    @property
    def shown(self) -> bool:
        return self.use != NO and not self.undecided and not self.none


@dataclass
class Result:
    path: Path | None              # できた Word（載せる行も「なし」の行もなければ None）
    items: list[Item]
    added: int = 0
    pending: int = 0
    notes: list[str] = field(default_factory=list)


def read_list(path: Path) -> list[Item]:
    raw = Path(path).read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:      # Excel で「CSV」保存したもの（Shift_JIS）
        try:
            text = raw.decode("cp932")
        except UnicodeDecodeError:
            raise HandoverError(f"{Path(path).name} の文字コードを読めません（UTF-8 か Shift_JIS で保存してください）") from None
    rows = csv.DictReader(io.StringIO(text))
    if "申し送る内容" not in [(c or "").strip() for c in rows.fieldnames or []]:
        raise HandoverError(f"{Path(path).name} の1行目に「申し送る内容」の列がありません")
    out = []
    for r in rows:
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if isinstance(v, str)}
        if any(r.get(c) for c in COLUMNS):
            out.append(Item(*(r.get(c, "") for c in COLUMNS)))
    return out


def write_list(path: Path, items: list[Item]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(COLUMNS)
        w.writerows(x.row() for x in items)


def load(project: Path) -> list[Item]:
    f = Path(project) / "drafts" / LIST_NAME
    return read_list(f) if f.is_file() else []


def recorded(project: Path) -> bool:
    try:
        return bool(load(project))
    except (HandoverError, OSError, csv.Error):
        return False


def candidates(project: Path, led, notes: list[str] | None = None) -> list[Item]:
    """業務の記録のうち、終わっていないもの。文は記録から写すだけ。"""
    from . import conditions, inquiries, meeting_items, survey
    d = Path(project) / "drafts"
    notes = notes if notes is not None else []
    out: list[Item] = []

    def rows(name: str, read) -> list:
        f = d / name
        if not f.is_file():
            return []
        try:
            return read(f)
        except (ValueError, OSError, csv.Error) as e:      # 読めない記録は候補にしない（どれかを知らせる）
            notes.append(f"drafts/{name} を読めないので、候補を拾えませんでした（{e}）")
            return []

    for x in rows(meeting_items.LIST_NAME, meeting_items.read_list):
        if x.status in meeting_items.OPEN and x.text:
            out.append(Item(text=x.text, why=f"対応状況：{x.status}" + (f"。{x.answer}" if x.answer else ""),
                            source=f"{HINT}協議・指示事項 {x.meeting} No.{x.no}"))
    for x in rows(inquiries.LIST_NAME, inquiries.read_list):
        if not x.closed and x.text:
            out.append(Item(text=x.text, why="回答の記録がない", party=x.who, source=f"{HINT}{x.kind or '質疑応答'} {x.label}"))
    mode = conditions.mode_for(led)
    diffs = [x for x in rows(mode.list_name, lambda f: conditions.read_list(f, mode)) if x.kind == conditions.DIFF]
    for x in diffs:
        if x.open and (x.item or x.value):
            out.append(Item(topic=x.item, text=x.value or x.item, why="貸与資料との相違。協議の記録がない",
                            source=f"{HINT}{mode.cond}の一覧 貸与資料との相違 {(x.item or x.value)[:20]}"))
    if not diffs:       # 相違を設計条件の一覧に書いていれば、そちらの協議の記録で見る
        for x in rows(survey.LIST_NAME, survey.read_list):
            if x.differs:
                out.append(Item(topic=x.place, text=x.diff, why=f"現地踏査で確認した貸与資料との相違（{x.seen}）" if x.seen else "現地踏査で確認した貸与資料との相違",
                                source=f"{HINT}現地踏査の記録 {x.place} {x.diff[:20]}".replace("  ", " ")))
    return list({x.source: x for x in out}.values())


def _flat(text: str) -> str:
    return re.sub(r"[\s　・]", "", unicodedata.normalize("NFKC", text or ""))


def _table(items: list[Item]) -> list[str]:
    from .plantables import _cell
    cols = [("申し送り先", lambda x: x.stage or "[要確認：申し送り先（施工・維持管理など）]"), ("項目", lambda x: x.topic),
            ("申し送る内容", lambda x: x.text or "[要確認：申し送る内容]"), ("理由・経緯", lambda x: x.why),
            ("対応の案", lambda x: x.plan), ("相手・関係機関", lambda x: x.party)]
    cols = [(h, get) for h, get in cols if any(get(x) for x in items)]      # どの行にも書いていない列は出さない
    out = ["| No. | " + " | ".join(h for h, _ in cols) + " |", "|" + "---|" * (len(cols) + 1)]
    return out + [f"| {n} | " + " | ".join(_cell(get(x)) for _, get in cols) + " |" for n, x in enumerate(items, 1)]


def markdown(project: Path, stage: str = "") -> str:
    try:
        items = load(project)
    except (HandoverError, OSError, csv.Error) as e:
        return f"[要確認：申し送り事項（{e}）]"
    ask = "[要確認：申し送り事項（画面の「記録の表に書く」の「申し送り事項」に技術者が書く。ないときは、申し送る内容に「なし」と書く）]"
    if not items:
        return ask
    shown = [x for x in items if x.shown]
    order = {s: n for n, s in enumerate(STAGES)}
    shown.sort(key=lambda x: order.get(x.stage, len(STAGES)))
    mine = [x for x in shown if _flat(stage) in _flat(x.stage)] if stage else shown
    wait = [x for x in items if x.undecided]
    out = []
    if mine:
        out = _table(mine)
    elif stage and (shown or any(x.none for x in items)):
        out = [f"{stage}に向けて申し送る事項はない。"] if not wait else []
    elif any(x.none for x in items) and not wait:
        out = ["申し送る事項はない。"]
    elif not wait:
        return ask
    if wait:
        out += ["", f"[要確認：申し送り事項の候補 {len(wait)}件 を載せるか（「申し送り事項」の表の「載せる」の列に技術者が書く）]"]
    return "\n".join(out).strip() + "\n"


def expand(text: str, project: Path) -> str:
    return TOKEN_RE.sub(lambda m: markdown(Path(project), (m.group(1) or "").strip()).rstrip("\n"), text) if "〔申し送り事項" in text else text


def check(items: list[Item], now: list[Item]) -> list[str]:
    """一覧の抜け。now はいま拾える候補（もとの記録が終わったものを知らせる）。"""
    notes = []
    live = {x.source for x in now}
    wait = [x for x in items if x.undecided]
    if wait:
        notes.append(f"候補 {len(wait)}件 を載せるか決まっていません（「載せる」の列に {YES}／{NO}。技術者が決める）")
    done = [x for x in items if x.source.startswith(HINT) and x.source not in live and x.use != NO]
    if done:
        notes.append("もとの記録では終わっている（または書き換わった）候補があります。まだ申し送るか確かめてください：" + "、".join(x.source.removeprefix(HINT) for x in done[:5])
                     + (f" ほか{len(done) - 5}件" if len(done) > 5 else ""))
    shown = [x for x in items if x.shown]
    if shown and any(x.none for x in items):
        notes.append("「なし」の行と、申し送る事項の行の両方があります。「なし」の行を消してください")
    for n, x in enumerate(items, 1):
        if not x.shown:
            continue
        label = f"{n}行目（{(x.topic or x.text)[:15]}）"
        if not x.text:
            notes.append(f"{label}：申し送る内容が空欄です")
        if not x.stage:
            notes.append(f"{label}：申し送り先が空欄です")
        elif x.stage not in STAGES:
            notes.append(f"{label}：申し送り先は {'／'.join(STAGES)} のいずれかにしてください（{x.stage}）")
    odd = [x.use for x in items if x.use and x.use not in (YES, NO)]
    if odd:
        notes.append(f"「載せる」の列は {YES}／{NO} のどちらかにしてください（{'、'.join(dict.fromkeys(odd))}）")
    return notes


def run(project_dir: str | Path, draft: bool = True) -> Result:
    """候補の行を足し（前に足したものは足さない）、載せるものを1枚の Word にする。"""
    from . import ledger, review_plan
    from .docx_writer import markdown_to_docx
    project = Path(project_dir)
    led = ledger.load(project)
    f = project / "drafts" / LIST_NAME
    items, notes = load(project), []
    now = candidates(project, led, notes)
    have = {x.source for x in items}
    new = [x for x in now if x.source not in have]
    if new or not f.is_file():
        items += new
        write_list(f, items)
    notes += check(items, now)
    if not any(x.shown or x.none for x in items):
        return Result(None, items, len(new), 0, notes)
    text = f"# 申し送り事項\n\n業務名：{led.get('業務名') or ''}\n\n{markdown(project)}"
    left = review_plan.pending(text)
    if not draft and left:
        raise HandoverError(f"[要確認] が {left}件 残っているため、下書き表示を外せません（drafts/{LIST_NAME} に書く）")
    out = markdown_to_docx(text, project / "output" / OUT_NAME, draft=draft)
    return Result(out, items, len(new), left, notes)
