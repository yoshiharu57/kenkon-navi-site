"""照査計画（業務計画書の 〔照査計画〕 を表に置き換える）。

栃木県 業務委託共通仕様書 第1108条：照査技術者の配置の定めがある場合、照査技術者は照査計画を作成し
業務計画書に記載する。業務の節目ごとに成果を確認し、照査報告書をとりまとめる。

- 段階と照査項目は、照査チェックリスト（standards/company/checklist.yaml と drafts/照査項目_追加.yaml）から取る。
- 照査の時期は、工程データ（schedule/工程表.yaml）の「照査」に書いた日を使う。なければ [要確認]。
- 照査の時期・方法を決めるのは照査技術者である。ここでは表に整理するだけ。
"""

from __future__ import annotations

import re
from datetime import date
from pathlib import Path

TOKEN = "〔照査計画〕"


def version_label(version: str) -> str:
    """照査チェックリストの版（「2026年12月 社内整理（第2版：…）」）を書類向けの和暦の短い表記にする。"""
    from .docx_writer import wareki_month
    m = re.match(r"\s*(\d{4})年(\d{1,2})月\s*([^（(]*)(?:[（(]([^：:）)]*))?", version or "")
    if not m:
        return version
    label = f"{wareki_month(date(int(m.group(1)), int(m.group(2)), 1))} {m.group(3).strip()}".strip()
    return f"{label} {m.group(4).strip()}".strip() if m.group(4) else label


def markdown(project: Path, led) -> str:
    from . import checklist, schedule
    from .forms import wareki
    project = Path(project)
    team = led.get("体制") or {}
    name = str(team.get("照査技術者") or "").strip()
    if not name:
        return "[要確認：照査技術者の配置（特記仕様書）。配置の定めがあれば業務台帳の体制に照査技術者を入れる]\n"
    version, entries = checklist.entries_for(project, led)
    stages: dict[str, list[str]] = {}
    for e in sorted(entries, key=lambda e: e.stage):
        stages.setdefault(e.stage, []).append(e.item)
    days: dict[str, str] = {}
    if (project / schedule.FILE).exists():
        try:
            sch = schedule.load(project, led.data)
            for rv in sch.reviews:
                if rv.day:
                    days[rv.name] = wareki(rv.day)
        except (ValueError, OSError):
            pass

    def when(stage: str) -> str:
        if stage in days:
            return days[stage]
        num = stage.split()[0]
        hit = next((v for k, v in days.items() if k.split()[0] == num), "")
        return hit or "[要確認：照査の時期]"

    kind = str(led.get("業務区分") or "")
    lines = [f"照査技術者：{name}", "",
             "| 段階 | 照査の時期 | 主な照査項目 |", "|---|---|---|"]
    for st, items in stages.items():
        lines.append(f"| {st} | {when(st)} | {'、'.join(items)} |")
    lines.append("")
    lines.append(f"照査の方法：段階ごとに照査チェックリスト（社内標準 {version_label(version)}）の各項目を確認し、"
                 "照査結果・指摘事項・対応を記録する。")
    if kind == "設計":
        lines.append("")
        lines.append("詳細設計では、設計図・設計計算書・数量計算書等について、それぞれ及び相互の整合を確認し、"
                     "確認マーク等でわかりやすく示す照査（赤黄チェック）を行う（栃木県 業務委託共通仕様書 第1108条）。")
    lines.append("")
    lines.append("照査技術者は段階ごとに照査報告書をとりまとめ、業務完了時に全体の照査報告書を作成し、署名のうえ主任技術者に提出する"
                 "（栃木県 業務委託共通仕様書 第1108条）。主任技術者は照査結果を確認する（同 第1107条）。")
    return "\n".join(lines) + "\n"


def expand(text: str, project: Path) -> str:
    """下書きの 〔照査計画〕 を照査計画の表に置き換える。"""
    if TOKEN not in text:
        return text
    from . import ledger
    return text.replace(TOKEN, markdown(project, ledger.load(project)).rstrip("\n"))


def expand_all(text: str, project: Path) -> str:
    """Word にするときの差し込み（〔業務工程表〕〔照査計画〕、橋梁点検の表、〔設計条件〕〔調査条件〕）。"""
    from . import basis, bridgetables, calcs, captions, compare, conditions, construction, delivery, emergency, envtables, estimate, flow, handover, improve, obstacles, photofig, plantables, quantity, recordtables, recycling, roadwork, schedule, siteinfo, specs, staff, survey
    project = Path(project)
    text = expand(schedule.expand_meetings(schedule.expand(text, project), project), project)
    for mod in (bridgetables, envtables, conditions, basis, delivery, staff, plantables, quantity, recordtables, roadwork, flow, emergency, survey, compare, handover, estimate, construction, obstacles, recycling, improve, calcs, siteinfo, specs, photofig, captions):
        text = mod.expand(text, project)
    return text


PENDING = re.compile(r"\[要確認[^\]]*\]")


# 下書き・表につく案内文（「（Word にするとき、…に置き換わる）」「（会社情報（standards/…）から写した）」など）。
# 1行が丸ごとかっこの中にあり、建コンナビの中の言葉（業務フォルダのパス・業務台帳・画面のボタン）が出てくるものだけを見る。
_NOTE_WORDS = re.compile(r"Word にするとき|(?:drafts|standards|schedule|bridge|quantities|env|delivery|photos)/|業務台帳|点検データ|"
                         r"技術者名簿|「[^「」]*を作る」|技術者が(?:決める|写す|書いたもの)")
_NOTE_HEAD = re.compile(r"^【下書き】参考(?:の業務計画書|報告書)（.*ひな形")
_INNER = re.compile(r"〔((?!(?:表|図|写真)番号)[^〔〕\n]*)〕")


def is_note(line: str) -> bool:
    """Word に入れない案内文の行か。[要確認] を含む行は案内文とみない。"""
    s = line.strip()
    if _NOTE_HEAD.match(s):
        return True
    if not (s.startswith("（") and s.endswith("）")) or "[要確認" in s or not _NOTE_WORDS.search(s):
        return False
    depth = 0
    for n, c in enumerate(s):      # 「（A）本文（B）」は案内文ではない
        depth += (c == "（") - (c == "）")
        if depth == 0:
            return n == len(s) - 1
    return False


def clean(text: str) -> str:
    """案内文の行を外し、[要確認…] の説明の中に例として書いた印（〔設計条件：樋管〕など）を「」にして、表に置き換わらないようにする。"""
    text = "\n".join(ln for ln in text.split("\n") if not is_note(ln))
    return PENDING.sub(lambda m: _INNER.sub(r"「\1」", m.group(0)), text)


def render(text: str, project: Path, led=None) -> str:
    """Word にする本文：台帳の値（〔業務名〕など）と表の差し込み（〔業務工程表〕〔設計条件〕など）を入れた下書き。案内文は入れない。"""
    from . import hikari, ledger
    led = led if led is not None else ledger.load(project)
    return clean(expand_all(hikari.fill_tokens(clean(text), led), Path(project)))


def pending(text: str) -> int:
    return len(PENDING.findall(text))


LEFTOVER = re.compile(r"〔(?:[^〔〕\n]{1,30}|表(?:題|番号)[：:][^〔〕\n]*)〕")


def leftover(text: str) -> list[str]:
    """Word にする本文に残った 〔…〕（印の名前の書き違い・台帳にない値。置き換わらずにそのまま出る）。"""
    return list(dict.fromkeys(LEFTOVER.findall(text)))


def final_guard(text: str, raw: str) -> None:
    """下書き表示を外すとき（--final）、[要確認] や置き換わらない印 〔…〕 が残っていれば止める（表の差し込みから出るものも数える）。"""
    left = leftover(text)
    if left:
        raise ValueError(f"置き換わらない印が残っているため、下書き表示を外せません：{'、'.join(left[:5])}"
                         "（印の名前の書き違いか、業務台帳にない値。「表の差し込みを確かめる」で使える印を確かめる）")
    from . import captions, photofig
    if photofig.ELSEWHERE in text or captions.ELSEWHERE in text:
        raise ValueError("ほかの下書きにある図・表の番号を引いているため、下書き表示を外せません（図・表をこの下書きに入れるか、章をつないだ報告書で作る）")
    n = pending(text)
    if n:
        extra = n - pending(raw)
        raise ValueError(f"[要確認] が {n}件 残っているため、下書き表示を外せません"
                         + (f"（うち表の差し込み（〔業務工程表〕〔設計条件〕〔橋梁点検結果一覧〕など）から {extra}件。もとの記録を書くと消えます）"
                            if extra > 0 else ""))


# 表の差し込みの印 → 表のもとになる記録（プロジェクトからの glob）
TABLE_SOURCES = {
    "〔業務工程表〕": ("schedule/*.yaml",),
    "〔照査計画〕": ("schedule/*.yaml", "review/*.xlsx", "drafts/照査項目_追加.yaml"),
    "〔橋梁点検結果一覧〕": ("bridge/*.yaml",),
    "〔橋梁諸元〕": ("bridge/*.yaml",),
    "〔点検・調査履歴〕": ("bridge/*.yaml",),
    "〔補修・補強履歴〕": ("bridge/*.yaml",),
    "〔損傷一覧〕": ("bridge/*.yaml",),
    "〔第三者被害の記録〕": ("drafts/第三者被害の記録.csv",),
    "〔設計条件": ("drafts/設計条件.csv",),
    "〔調査条件": ("drafts/調査条件.csv",),
    "〔使用する技術基準〕": ("drafts/使用する技術基準.csv", "ledger.json"),
    "〔成果品〕": ("delivery/成果品.yaml", "ledger.json"),
    "〔業務組織計画〕": ("ledger.json", "../技術者名簿.csv"),
    "〔打合せ計画〕": ("ledger.json", "schedule/*.yaml"),
    "〔業務項目〕": ("ledger.json",),
    "〔業務概要": ("ledger.json",),
    "〔連絡体制〕": ("ledger.json",),
    "〔コスト縮減〕": ("drafts/改善の検討.csv",),
    "〔新技術〕": ("drafts/改善の検討.csv",),
    "〔生産性向上〕": ("drafts/改善の検討.csv",),
    "〔リサイクル計画": ("drafts/リサイクル計画_*.csv",),
    "〔現況": ("drafts/現況の整理.csv",),
    "〔設計諸元": ("drafts/設計諸元.csv",),
    "〔計算結果": ("drafts/計算結果.csv",),
    "〔支障物件": ("drafts/支障物件一覧.csv",),
    "〔申し送り事項": ("drafts/申し送り事項.csv",),
    "〔概算工事費": ("drafts/概算工事費.csv", "quantities/*.yaml"),
    "〔施工計画": ("drafts/施工計画.csv",),
    "〔計画工程表〕": ("drafts/施工計画_工程.csv", "quantities/*.yaml"),
    "〔比較検討": ("drafts/比較検討.csv",),
    "〔現地踏査": ("drafts/現地踏査の記録.csv", "photos/写真台帳.csv"),
    "〔緊急連絡体制〕": ("drafts/緊急連絡先.csv", "ledger.json"),
    "〔点検対象橋梁一覧〕": ("bridge/橋梁一覧.csv", "bridge/*.yaml"),
    "〔その他の事項〕": ("ledger.json", "drafts/個人情報管理台帳.csv", "drafts/再委託.csv"),
    "〔貸与資料〕": ("ledger.json", "drafts/貸与資料管理簿.csv"),
    "〔使用する主な機器〕": ("drafts/情報管理_機器.csv", "drafts/設計条件.csv", "drafts/調査条件.csv"),
    "〔確認種一覧〕": ("env/observations.csv",),
    "〔確認種数〕": ("env/observations.csv",),
    "〔重要種一覧〕": ("env/observations.csv",),
    "〔調査計画": ("drafts/調査計画.csv",),
    "〔数量集計表〕": ("quantities/*.yaml",),
    "〔協議事項〕": ("drafts/協議事項一覧.csv",),
    "〔業務内容の条〕": ("ledger.json",),
    "〔業務フロー〕": ("drafts/業務フロー.csv", "ledger.json"),
    "〔関係機関協議〕": ("drafts/関係者との協議.csv",),
    "〔現地作業〕": ("drafts/現地作業.csv",),
    "〔写真": ("photos/写真台帳.csv",),
    "〔図": ("figures/**/*", "drafts/図表番号の付け方.txt"),
    "〔位置図〕": ("figures/位置図.*", "drafts/図表番号の付け方.txt"),
    "〔表題": ("drafts/図表番号の付け方.txt",),
}


def table_sources(project: Path, texts: list[str]) -> list[Path]:
    """下書きにある表の差し込みの、もとになる記録のファイル（記録が Word より新しければ作り直す目安）。"""
    project = Path(project)
    globs = {g for token, gs in TABLE_SOURCES.items() if any(token in t for t in texts) for g in gs}
    found = set()
    for g in globs:
        base, pat = (project.parent, g[3:]) if g.startswith("../") else (project, g)   # 業務フォルダの置き場所の技術者名簿
        found |= {f for f in base.glob(pat) if f.is_file() and not f.name.startswith(("~$", "."))}
    return sorted(found)


def table_pending(project: Path, text: str, led=None) -> int:
    """Word にするとき表の差し込み・台帳の値から出る [要確認] の件数（下書きの文にあるものは除く）。"""
    if "〔" not in text:
        return 0
    try:
        return max(0, pending(render(text, Path(project), led)) - pending(text))
    except Exception:  # 記録の誤りは各コマンドで知らせる
        return 0
