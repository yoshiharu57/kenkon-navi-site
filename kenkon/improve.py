"""コスト縮減・新技術・生産性向上の検討（共通仕様書 第1209条第11項・第12項）と 〔コスト縮減〕〔新技術〕〔生産性向上〕。

- drafts/改善の検討.csv に、検討したことを1件1行で書く（技術者が書く）。
- 第11項：概略設計・予備設計では、最適案の1ケースについて、後設計時に検討すべき生産性向上の提案を行う（新たな計算は要らない）。
- 第12項：比較案の検討・工法等の選定では、NETIS 等を利用して新技術・新工法の活用を検討し、詳細設計では監督職員と協議のうえ決定する。
- 費用の縮減率だけプログラムが計算する。採否・理由・効果は技術者が書く。
"""

from __future__ import annotations

import csv
import io
import re
import unicodedata
from dataclasses import dataclass, field
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

from .estimate import _more, number
from .survey import _date

LIST_NAME = "改善の検討.csv"            # drafts/ に置く
OUT_NAME = "コスト縮減・新技術の検討.docx"
COLUMNS = ("区分", "項目", "検討の内容", "従来の方法", "効果", "登録番号", "費用の単位", "従来の費用", "検討した案の費用", "費用の根拠",
           "採否", "理由", "協議日", "備考")
COST, NEW, WORK = "コスト縮減", "新技術・新工法", "生産性向上"
KINDS = (COST, NEW, WORK)
TAKE, DROP, LATER, OPEN = "採用", "不採用", "後の設計で検討", "検討中"
CHOICES = (TAKE, DROP, LATER, OPEN)
NONE = ("なし", "無し", "特になし")
TOKENS = {"〔コスト縮減〕": COST, "〔新技術〕": NEW, "〔生産性向上〕": WORK}
SPEC = "共通仕様書 第1209条"
NETIS = re.compile(r"[A-Z]{2,3}-\d{6}(?:-[A-Z]{1,2})?")


class ImproveError(ValueError):
    pass


@dataclass
class Item:
    kind: str = ""
    name: str = ""
    text: str = ""
    before: str = ""
    effect: str = ""
    code: str = ""
    unit: str = ""
    old: str = ""
    new: str = ""
    basis: str = ""
    choice: str = ""
    reason: str = ""
    talked: str = ""
    note: str = ""

    def row(self) -> list[str]:
        return [self.kind, self.name, self.text, self.before, self.effect, self.code, self.unit, self.old, self.new, self.basis,
                self.choice, self.reason, self.talked, self.note]

    @property
    def none(self) -> bool:
        """検討した結果、当たるものがなかったことを書いた行。"""
        return self.name in NONE

    @property
    def written(self) -> bool:
        return bool(self.name or self.text)

    @property
    def undecided(self) -> bool:
        return self.choice not in CHOICES[:-1]

    @property
    def costs(self) -> tuple[Decimal, Decimal] | None:
        a, b = number(self.old), number(self.new)
        return (a, b) if a is not None and b is not None and a > 0 and b >= 0 else None

    @property
    def rate(self) -> Decimal | None:
        """縮減率（%）。増えるときは負。"""
        c = self.costs
        return ((c[0] - c[1]) * 100 / c[0]).quantize(Decimal("0.1"), ROUND_HALF_UP) if c else None


@dataclass
class Result:
    path: Path | None              # できた Word（何も書いていなければ None）
    items: list[Item]
    created: bool = False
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
            raise ImproveError(f"{Path(path).name} の文字コードを読めません（UTF-8 か Shift_JIS で保存してください）") from None
    rows = csv.DictReader(io.StringIO(text))
    if "検討の内容" not in [(c or "").strip() for c in rows.fieldnames or []]:
        raise ImproveError(f"{Path(path).name} の1行目に「検討の内容」の列がありません")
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


def recorded(project: Path, kind: str = "") -> bool:
    """検討を書いた行があるか（区分だけの行は数えない）。"""
    try:
        return any(x.written and (not kind or x.kind == kind) for x in load(project))
    except (ImproveError, OSError, csv.Error):
        return False


def _table(kind: str, items: list[Item]) -> str:
    from .plantables import _cell
    mine = [x for x in items if x.kind == kind and x.written]
    if not mine:
        return f"[要確認：{kind}の検討（画面の「記録の表に書く」の「コスト縮減・新技術・生産性向上」に技術者が書く。検討して当たるものがなかったときは、項目に「なし」と書く）]"
    real = [x for x in mine if not x.none]
    if not real:
        why = next((x.reason or x.text for x in mine if x.reason or x.text), "")
        return f"{kind}について検討した結果、該当するものはなかった。" + (f"理由：{_cell(why)}" if why else "[要確認：該当するものがないとした理由]")

    def money(text: str, x: Item) -> str:
        v = number(text)
        return f"{v:,}{_cell(x.unit) or '円'}" if v is not None else f"[要確認：費用「{_cell(text)}」]" if text else ""

    def rate(x: Item) -> str:
        r = x.rate
        return "" if r is None else f"{r}" if r >= 0 else f"{-r}（増）"
    heads = [("項目", lambda x: _cell(x.name) or "[要確認：項目]"), ("検討の内容", lambda x: _cell(x.text)), ("登録番号", lambda x: _cell(x.code)),
             ("従来の方法", lambda x: _cell(x.before)), ("効果", lambda x: _cell(x.effect)),
             ("従来の費用", lambda x: money(x.old, x)), ("検討した案の費用", lambda x: money(x.new, x)), ("縮減率（%）", rate),
             ("採否", lambda x: "[要確認：採否]" if x.undecided else x.choice), ("理由", lambda x: _cell(x.reason)), ("備考", lambda x: _cell(x.note))]
    heads = [(h, get) for h, get in heads if any(get(x) for x in real)]      # どの行にも書いていない列は出さない
    out = ["| No. | " + " | ".join(h for h, _ in heads) + " |", "|" + "---|" * (len(heads) + 1)]
    return "\n".join(out + [f"| {n} | " + " | ".join(get(x) for _, get in heads) + " |" for n, x in enumerate(real, 1)])


def markdown(project: Path, kind: str) -> str:
    try:
        return _table(kind, load(project)) + "\n"
    except (ImproveError, OSError, csv.Error) as e:
        return f"[要確認：{kind}の検討（{e}）]"


def expand(text: str, project: Path) -> str:
    for token, kind in TOKENS.items():
        if token in text:
            text = text.replace(token, markdown(Path(project), kind).rstrip("\n"))
    return text


def token(title: str) -> str:
    """報告書の節の題名 → 入れる印（当たらなければ空文字列）。"""
    t = re.sub(r"[\s　]+", "", title)
    if re.fullmatch(r".{0,15}コスト縮減(?:計画|対策)?(?:の?(?:検討|提案))?", t):
        return "〔コスト縮減〕"
    if re.fullmatch(r"新技術(?:・新工法|等)?(?:の?活用)?(?:の?検討)?", t):
        return "〔新技術〕"
    return "〔生産性向上〕" if re.fullmatch(r"生産性向上(?:の?(?:検討|提案))?", t) else ""


def _agreed(project: Path) -> str:
    """設計条件の一覧で承諾・協議の記録がある新技術の行の文字（こちらに協議日がなくても、記録があることにする）。"""
    from . import conditions
    f = Path(project) / "drafts" / conditions.LIST_NAME
    try:
        rows = conditions.read_list(f, conditions.DESIGN) if f.is_file() else []
    except (conditions.ConditionsError, OSError, csv.Error):
        return ""
    return "\n".join(f"{x.item} {x.value}" for x in rows if x.kind == NEW and not x.open)


def check(project: Path, items: list[Item], led) -> list[str]:
    from .conditions import is_rough
    notes = []
    rough = is_rough(led)
    have = {x.kind for x in items if x.written}
    if rough and WORK not in have:
        notes.append(f"{WORK}の行がありません（概略・予備設計では、後段階の設計で検討の余地があるとき、最適案の1ケースについて後設計時に検討すべき提案を行う。{SPEC}第11項）")
    if NEW not in have:
        notes.append(f"{NEW}の行がありません（NETIS・栃木県の新技術活用制度等を利用して活用を検討する。{SPEC}第12項）")
    real = [x for x in items if x.written and not x.none]
    name = lambda x: x.name or x.text[:12]  # noqa: E731

    def tell(text: str, rows: list[Item]) -> None:
        if rows:
            notes.append(f"{text}：{_more([name(x) for x in rows])}")
    odd = [x for x in items if x.written and x.kind not in KINDS]
    if odd:
        notes.append(f"区分は {'／'.join(KINDS)} のいずれかにしてください（{'、'.join(dict.fromkeys(x.kind or '空欄' for x in odd))}）。このままでは表に出ません")
    tell(f"採否が決まっていません（{'／'.join(CHOICES[:-1])}。技術者が決める）", [x for x in real if x.undecided])
    tell("採用・不採用の理由が空欄です", [x for x in real if x.choice in (TAKE, DROP) and not x.reason])
    done = _agreed(project)
    if not rough:
        tell(f"採用する新技術に、監督職員と協議した日の記録がありません（詳細設計では協議のうえ決定する。{SPEC}第12項）",
             [x for x in real if x.kind == NEW and x.choice == TAKE and _date(x.talked) is None and not (x.name and x.name in done)])
    tell("協議日は YYYY-MM-DD で書いてください", [x for x in real if x.talked and _date(x.talked) is None])
    tell("登録番号の形が NETIS の番号（例：KT-000000-A）と違います（県の制度などの番号なら、そのままでよい）",
         [x for x in real if x.code and not NETIS.fullmatch(unicodedata.normalize("NFKC", x.code).strip())])
    tell("費用が数字ではないか、従来と検討した案の片方だけです（単位は「費用の単位」に書く）", [x for x in real if (x.old or x.new) and x.costs is None])
    tell("費用の根拠が空欄です", [x for x in real if (x.old or x.new) and not x.basis])
    tell("コスト縮減の行ですが、費用が減っていません", [x for x in real if x.kind == COST and x.rate is not None and x.rate <= 0])
    return notes


def first_rows(led) -> list[Item]:
    from .conditions import is_rough
    return [Item(k) for k in (COST, NEW, *([WORK] if is_rough(led) else []))]


def run(project_dir: str | Path, draft: bool = True) -> Result:
    """記録の表がなければ、区分の行を入れて作る。書いてあれば、書いてある区分の表を1つの Word にする。"""
    from . import ledger, review_plan
    from .docx_writer import markdown_to_docx
    project = Path(project_dir)
    led = ledger.load(project)
    f = project / "drafts" / LIST_NAME
    created = not f.is_file()
    if created:
        write_list(f, first_rows(led))
    items = read_list(f)
    if not any(x.written for x in items):
        return Result(None, items, created)
    notes = check(project, items, led)
    shown = [k for k in KINDS if any(x.kind == k and x.written for x in items)]
    if not shown:
        return Result(None, items, created, notes=notes)
    text = f"# {'・'.join(shown)}の検討\n\n業務名：{led.get('業務名') or '[要確認：業務名]'}\n\n" + "\n".join(
        f"## {n} {k}\n\n{_table(k, items)}\n" for n, k in enumerate(shown, 1))
    left = review_plan.pending(text)
    if not draft and left:
        raise ImproveError(f"[要確認] が {left}件 残っているため、下書き表示を外せません（drafts/{LIST_NAME} に書く）")
    return Result(markdown_to_docx(text, project / "output" / OUT_NAME, draft=draft), items, created, left, notes)
