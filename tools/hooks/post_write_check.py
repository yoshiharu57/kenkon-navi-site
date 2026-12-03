#!/usr/bin/env python3
"""PostToolUse フック：報告書・申請書・提案書の Markdown を書いた直後に表記チェックを走らせ、
指摘があれば Claude に追加コンテキストとして返す（ブロックはしない）。

対象: projects/*/05_報告書/, projects/*/06_申請書/, proposals/*/03_提案書原稿/ 配下の .md
"""
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import hyoki  # noqa: E402

TARGET_DIRS = ("05_報告書", "06_申請書", "03_提案書原稿")


def main():
    try:
        data = json.loads(sys.stdin.buffer.read().decode("utf-8"))
    except (json.JSONDecodeError, UnicodeDecodeError):
        return 0
    path = (data.get("tool_input") or {}).get("file_path") or ""
    p = Path(path)
    if p.suffix != ".md" or not any(d in p.parts for d in TARGET_DIRS) or not p.exists():
        return 0
    findings = [f for f in hyoki.check_text(p.read_text(encoding="utf-8"), hyoki.load_rules())
                if f[1] != "マーカー残り"]  # 執筆中のマーカーは正常なので除外
    if not findings:
        return 0
    lines = [f"{no}行目 [{kind}] {msg}" for no, kind, msg in findings[:30]]
    more = f"\n…ほか{len(findings) - 30}件" if len(findings) > 30 else ""
    print(json.dumps({
        "hookSpecificOutput": {
            "hookEventName": "PostToolUse",
            "additionalContext": f"表記チェック（{p.name}）で{len(findings)}件の指摘があります。修正してください:\n"
                                 + "\n".join(lines) + more,
        }
    }, ensure_ascii=False))
    return 0


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):
        _s.reconfigure(encoding="utf-8")
    sys.exit(main())
