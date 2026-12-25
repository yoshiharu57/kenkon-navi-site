"""照査の補助：業務台帳と各書類の整合チェック。

照査技術者の判断を置き換えるものではない。転記ミス・記載漏れ・表記ゆれなど、機械的に
見つけられる食い違いを洗い出し、照査の手間を減らすためのもの。
"""

from __future__ import annotations

import csv
import re
from dataclasses import dataclass
from datetime import date
from pathlib import Path

from . import ledger as ledger_mod
from .docx_writer import docx_text

ROOT = Path(__file__).resolve().parent.parent
TERMS_FILE = ROOT / "standards" / "company" / "terms.csv"

_DATE_PATTERNS = [
    re.compile(r"(?P<era>令和|R)\s*(?P<y>\d+|元)\s*年\s*(?P<m>\d{1,2})\s*月\s*(?P<d>\d{1,2})\s*日"),
    re.compile(r"(?P<y>\d{4})\s*年\s*(?P<m>\d{1,2})\s*月\s*(?P<d>\d{1,2})\s*日"),
    re.compile(r"(?P<y>\d{4})[-/](?P<m>\d{1,2})[-/](?P<d>\d{1,2})"),
]
_PLACEHOLDER = re.compile(r"\[要確認[^\]]*\]|\[__\]|TODO|ＴＯＤＯ|〇〇〇")
_UNIT_PAIRS = [("m3", "m³"), ("m2", "m²")]
_LABELS = {"業務名": "業務名", "業務番号": "業務番号", "発注者": "発注者"}


@dataclass
class Finding:
    file: str
    line: int
    kind: str
    message: str


def find_dates(text: str) -> list[date]:
    out = []
    for pat in _DATE_PATTERNS:
        for m in pat.finditer(text):
            y = m.group("y")
            year = 2019 if y == "元" else int(y)
            if m.groupdict().get("era"):
                year = 2018 + (1 if y == "元" else int(y))
            try:
                out.append(date(year, int(m.group("m")), int(m.group("d"))))
            except ValueError:
                pass
    return out


def load_terms(path: Path = TERMS_FILE) -> list[tuple[str, str]]:
    if not path.exists():
        return []
    with path.open(encoding="utf-8-sig", newline="") as f:
        return [(r["誤"], r["正"]) for r in csv.DictReader(f) if r.get("誤") and r.get("正")]


def _documents(project: Path, led: ledger_mod.Ledger):
    from .hikari import fill_tokens
    for p in sorted((project / "drafts").glob("*.md")):
        yield p, fill_tokens(p.read_text(encoding="utf-8"), led)
    for p in sorted((project / "output").glob("*.docx")):
        yield p, docx_text(p)


def check_text(name: str, text: str, led: ledger_mod.Ledger, terms) -> list[Finding]:
    findings: list[Finding] = []
    start, end = led.period
    lines = text.splitlines()
    for no, line in enumerate(lines, 1):
        for m in _PLACEHOLDER.finditer(line):
            findings.append(Finding(name, no, "確認待ち", f"未確定の箇所が残っています: {m.group(0)}"))

        for label, key in _LABELS.items():
            # 「業務名：…」や表の「| 業務名 | … |」のように、項目名として書かれた行だけを見る
            m = re.match(rf"^[\s\-*・|（(\d.)）]*{label}\s*[:：|]\s*(.+)$", line)
            expected = str(led.get(key) or "")
            if m and expected and not expected.startswith("[要確認"):   # 台帳も確認待ちなら比べない
                value = m.group(1).split("|")[0].strip()
                if value and expected not in value and value not in expected:
                    findings.append(Finding(name, no, "台帳との不一致", f"{label}が業務台帳と異なります（書類: {value} ／ 台帳: {expected}）"))

        if re.search(r"履行期間|工期|着手|完了", line) and (start or end):
            for d in find_dates(line):
                if (start and d < start) or (end and d > end):
                    findings.append(Finding(name, no, "台帳との不一致", f"{d.isoformat()} が履行期間（{start}〜{end}）の外です"))

        for wrong, right in terms:
            if wrong in line:
                findings.append(Finding(name, no, "用語", f"「{wrong}」→「{right}」に統一してください"))

        for row in led.get("業務内容") or []:
            item, qty, unit = str(row.get("項目", "")), row.get("数量"), str(row.get("単位", ""))
            if item and item in line and isinstance(qty, (int, float)) and unit:
                nums = re.findall(rf"([\d,]+(?:\.\d+)?)\s*{re.escape(unit)}", line)
                vals = {float(n.replace(",", "")) for n in nums}
                if vals and float(qty) not in vals:
                    findings.append(Finding(name, no, "台帳との不一致",
                                            f"「{item}」の数量が業務台帳と異なります（書類: {', '.join(nums)}{unit} ／ 台帳: {qty}{unit}）"))

    for a, b in _UNIT_PAIRS:
        if re.search(rf"\d\s*{a}\b", text) and b in text:
            findings.append(Finding(name, 0, "表記ゆれ", f"単位の表記「{a}」と「{b}」が混在しています"))
    return findings


def run(project_dir: str | Path) -> tuple[Path, list[ledger_mod.Issue], list[Finding]]:
    project = Path(project_dir)
    led = ledger_mod.load(project)
    terms = load_terms()
    findings: list[Finding] = []
    documents: list[tuple[str, str]] = []
    for path, text in _documents(project, led):
        rel = path.relative_to(project).as_posix()
        documents.append((rel, text))
        findings += check_text(rel, text, led, terms)

    from . import references, review_plan
    for rel, text in documents:   # Word にしても置き換わらない 〔…〕（印の名前の書き違い・台帳にない値）
        if rel.startswith("drafts/") and rel.endswith(".md") and "〔" in text:
            try:
                left = review_plan.leftover(review_plan.render(text, project, led))
            except Exception:  # 記録の誤りは各コマンドで知らせる
                continue
            for t in left:
                line = next((i for i, ln in enumerate(text.splitlines(), 1) if t in ln), 0)
                findings.append(Finding(rel, line, "置き換わらない印",
                                        f"{t} は Word にしても置き換わりません（印の名前の書き違いか、業務台帳にない値。"
                                        "「表の差し込みを確かめる」で使える印を確かめてください）"))
    from . import captions
    try:
        for name, line, message in captions.problems(project):      # 本文に直接書いた図・表・写真の番号
            findings.append(Finding(f"drafts/{name}", line, "図・表の番号", message))
    except ValueError:  # 読めない下書き・記録は各コマンドで知らせる
        pass
    if led.get("業務区分") == "設計":
        from . import crosscheck
        for w in crosscheck.find(project, documents):               # 設計条件・設計諸元・比較検討の記録と本文の値
            findings.append(Finding(w.file, w.line, crosscheck.KIND, f"{w.message}。どちらが正しいか、図面・計算書で確かめてください"))
    for x in references.leftovers(project, led, documents):  # 参考報告書の業務名・地名・氏名などの写し残し
        findings.append(Finding(x.file, x.line, "参考報告書の言葉",
                                f"参考報告書（{x.ref}）の「{x.word}」が残っています。今回の業務の台帳・資料から書いてください"))
    for c in references.copies(project, led, [(n, t) for n, t in documents if n.startswith("drafts/")]):
        findings.append(Finding(c.file, c.line, "参考報告書の写し",
                                f"参考報告書（{c.ref}「{c.source}」p.{c.page}）と同じ文が {c.length}文字続いています（「{c.excerpt}」）。"
                                "章立て・書き方だけを参考にし、今回の業務の内容で書いてください"))

    out = project / "output" / "照査チェック結果.md"
    out.parent.mkdir(parents=True, exist_ok=True)
    lines = [
        f"# 照査チェック結果（自動）：{led.name}",
        "",
        "機械的に検出できる食い違いの一覧です。照査技術者による照査の代わりにはなりません。",
        "",
        f"## 1. 業務台帳の確認（{len(led.issues)}件）",
        "",
    ]
    lines += [f"- [{i.level}] {i.item}：{i.message}" for i in led.issues] or ["- 指摘なし"]
    lines += ["", f"## 2. 書類の確認（{len(findings)}件）", ""]
    if findings:
        lines += ["| No. | ファイル | 行 | 種類 | 内容 |", "|---|---|---|---|---|"]
        for n, f in enumerate(findings, 1):
            lines.append(f"| {n} | {f.file} | {f.line or '-'} | {f.kind} | {f.message} |")
    else:
        lines.append("- 指摘なし")
    lines += ["", "## 3. 照査技術者の確認欄", "", "- 確認者：", "- 確認日：", "- 所見：", ""]
    lines[3:3] = ["", "照査項目ごとの確認は output/照査チェックリスト.xlsx で行う。"]
    out.write_text("\n".join(lines), encoding="utf-8")

    from . import checklist
    version, entries = checklist.build(project, led, documents, findings)
    src = checklist.filled_source(project)
    filled = checklist.read_filled(src) if src else None  # 照査技術者の記入を引き継ぐ
    checklist.write_excel(led, version, entries, project / "output" / checklist.CHECKLIST_NAME, filled)
    return out, led.issues, findings
