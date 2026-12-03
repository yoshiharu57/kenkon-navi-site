#!/usr/bin/env python3
"""prompts/prompts.json（唯一の原本）から
  - prompts/プロンプト50選.md（Claude Code・印刷用）
  - site/prompts.js（ポータルサイト用）
を生成する。プロンプトを追加・修正したら必ず実行する。
"""
import json
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "prompts" / "prompts.json"
MD = ROOT / "prompts" / "プロンプト50選.md"
JS = ROOT / "site" / "prompts.js"


def main():
    items = json.loads(SRC.read_text(encoding="utf-8"))
    ids = [p["id"] for p in items]
    assert len(ids) == len(set(ids)), "IDが重複しています"

    lines = [
        "# すぐ使えるプロンプト50選",
        "",
        "> このファイルは `tools/build_prompts.py` が `prompts/prompts.json` から生成する。直接編集しない。",
        "> `{業務番号}` などの波括弧は実際の値に置き換えて使う。",
        "",
    ]
    cats = []
    for p in items:
        if p["cat"] not in cats:
            cats.append(p["cat"])
    for c in cats:
        group = [p for p in items if p["cat"] == c]
        lines += [f"## {c}（{len(group)}）", ""]
        for p in group:
            lines += [f"### {p['id']} {p['title']}", "", "```text", p["body"], "```", ""]
    MD.write_text("\n".join(lines), encoding="utf-8")

    JS.parent.mkdir(exist_ok=True)
    JS.write_text(
        "// 自動生成: tools/build_prompts.py（直接編集しない）\nwindow.PROMPTS = "
        + json.dumps(items, ensure_ascii=False, indent=1)
        + ";\n",
        encoding="utf-8",
    )
    print(f"{len(items)}件 → {MD.relative_to(ROOT)}, {JS.relative_to(ROOT)}")


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):
        _s.reconfigure(encoding="utf-8")
    main()
