#!/usr/bin/env python3
"""PreToolUse フック：WebSearch / WebFetch に機密語が含まれていたらブロックする。

機密語の出典:
  - config/機密語_共通.txt（Git 管理外の実ファイル。ひな形は 機密語_共通.example.txt）
  - projects/*/機密語.txt（全業務分）
  - proposals/*/機密語.txt（あれば）
一致した場合は exit code 2 で Claude にブロック理由を返す（ツールは実行されない）。
"""
import json
import os
import sys
import unicodedata
from pathlib import Path
from urllib.parse import unquote

ROOT = Path(os.environ.get("CLAUDE_PROJECT_DIR") or Path(__file__).resolve().parents[2])


def normalize(s):
    return unicodedata.normalize("NFKC", s).lower().replace(" ", "").replace("　", "")


def load_terms(root=ROOT):
    files = [root / "config" / "機密語_共通.txt"]
    files += sorted((root / "projects").glob("*/機密語.txt"))
    files += sorted((root / "proposals").glob("*/機密語.txt"))
    terms = set()
    for f in files:
        if "_template" in f.parts:
            continue
        try:
            for line in f.read_text(encoding="utf-8").splitlines():
                t = line.strip()
                if t and not t.startswith("#") and len(normalize(t)) >= 2:
                    terms.add(t)
        except OSError:
            pass
    return terms


def find_hits(tool_input, terms):
    parts = []
    for key in ("query", "url", "prompt"):
        v = tool_input.get(key)
        if isinstance(v, str):
            parts.append(unquote(v))
    haystack = normalize(" ".join(parts))
    return sorted(t for t in terms if normalize(t) in haystack)


def main():
    try:
        data = json.loads(sys.stdin.buffer.read().decode("utf-8"))
    except (json.JSONDecodeError, UnicodeDecodeError):
        return 0
    if data.get("tool_name") not in ("WebSearch", "WebFetch"):
        return 0
    hits = find_hits(data.get("tool_input") or {}, load_terms())
    if hits:
        print(
            "【守秘ブロック】外部検索に機密語が含まれています: "
            + "、".join(hits)
            + "。発注者名・業務名・特定地名を除いた一般的な語（基準名・技術用語）で検索し直してください。",
            file=sys.stderr,
        )
        return 2
    return 0


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):
        _s.reconfigure(encoding="utf-8")
    sys.exit(main())
