"""業務フォルダの作成。"""

from __future__ import annotations

import json
import re
import shutil
from pathlib import Path

from .ledger import BUSINESS_TYPES, LEDGER_FILE

ROOT = Path(__file__).resolve().parent.parent
TEMPLATE_DIR = ROOT / "templates" / "project"
PROJECTS_DIR = ROOT / "projects"

COMMON_DIRS = ("input", "drafts", "output", "photos")
TYPE_FILES = {
    "設計": {"quantities/sample.yaml": "quantity_sample.yaml"},
    "橋梁点検": {"bridge/inspection.yaml": "bridge_inspection.yaml", "bridge/橋梁一覧.csv": "bridge_list.csv"},
    "環境調査": {"env/observations.csv": "env_observations.csv"},
}

_SAFE = re.compile(r"[\\/:*?\"<>|\s]+")


def folder_name(number: str, name: str) -> str:
    return _SAFE.sub("_", f"{number}_{name}").strip("_")


def create(number: str, name: str, kind: str, base: Path | None = None) -> Path:
    if kind not in BUSINESS_TYPES:
        raise ValueError(f"業務区分は {' / '.join(BUSINESS_TYPES)} のいずれかです: {kind}")
    base = base or PROJECTS_DIR
    target = base / folder_name(number, name)
    if target.exists():
        raise FileExistsError(f"同じ業務フォルダがすでにあります: {target}")
    for d in COMMON_DIRS:
        (target / d).mkdir(parents=True)

    claude_md = (TEMPLATE_DIR / "CLAUDE.md").read_text(encoding="utf-8")
    claude_md = claude_md.replace("{{業務番号}}", number).replace("{{業務名}}", name).replace("{{業務区分}}", kind)
    (target / "CLAUDE.md").write_text(claude_md, encoding="utf-8")

    ledger = json.loads((TEMPLATE_DIR / "ledger.json").read_text(encoding="utf-8"))
    ledger.update({"業務番号": number, "業務名": name, "業務区分": kind})
    (target / LEDGER_FILE).write_text(json.dumps(ledger, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

    for dest, src in TYPE_FILES[kind].items():
        out = target / dest
        out.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(TEMPLATE_DIR / src, out)
    return target
