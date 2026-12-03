"""建コンナビのツールの単体テスト。実行: python3 -m unittest discover -s tests"""
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "tools"))
sys.path.insert(0, str(ROOT / "tools" / "hooks"))
import guard_confidential  # noqa: E402
import hyoki  # noqa: E402
import jisu  # noqa: E402


class TestJisu(unittest.TestCase):
    def test_count_ignores_markdown_and_spaces(self):
        self.assertEqual(jisu.count("**歩道** を 整備する。\n- 延長800m"), len("歩道を整備する。延長800m"))

    def test_check_over_and_ok(self):
        md = "## A\n<!-- 字数上限: 5 -->\n123456\n## B\n<!-- 字数上限: 5 -->\n12345\n"
        rows = {r[0]: r[4] for r in jisu.check(md)}
        self.assertTrue(rows["A"].startswith("超過"))
        self.assertEqual(rows["B"], "OK")

    def test_lower_limit(self):
        md = "## A\n<!-- 字数上限: 10 -->\n<!-- 字数下限: 8 -->\n1234\n"
        self.assertTrue(jisu.check(md)[0][4].startswith("不足"))


class TestHyoki(unittest.TestCase):
    def setUp(self):
        self.rules = hyoki.load_rules()

    def kinds(self, text):
        return [f[1] for f in hyoki.check_text(text, self.rules)]

    def test_desu_with_citation(self):
        self.assertIn("文体", self.kinds("本業務は設計を行うものです（仕様書 第1条）。"))

    def test_dearu_ok(self):
        self.assertEqual(self.kinds("本業務は設計を行うものである（仕様書 第1条）。"), [])

    def test_rule_and_vague(self):
        k = self.kinds("尚、確定すると思われる。")
        self.assertIn("表記", k)
        self.assertIn("曖昧表現", k)

    def test_no_false_positive_on_koji(self):
        self.assertEqual(self.kinds("工事が完了した。変更に対応した。構造物である。"), [])

    def test_markers(self):
        self.assertIn("マーカー残り", self.kinds("【要データ】"))

    def test_code_block_skipped(self):
        self.assertEqual(self.kinds("```\n尚、です。\n```"), [])


class TestGuard(unittest.TestCase):
    def test_hits_normalized_and_urlencoded(self):
        terms = {"架空市", "ＡＢＣ建設"}
        self.assertEqual(guard_confidential.find_hits({"query": "架空 市 歩道"}, terms), ["架空市"])
        self.assertEqual(guard_confidential.find_hits({"url": "https://x/?q=%E6%9E%B6%E7%A9%BA%E5%B8%82"}, terms), ["架空市"])
        self.assertEqual(guard_confidential.find_hits({"query": "abc建設 実績"}, terms), ["ＡＢＣ建設"])
        self.assertEqual(guard_confidential.find_hits({"query": "道路構造令 歩道幅員"}, terms), [])

    def test_hook_exit_codes(self):
        script = ROOT / "tools" / "hooks" / "guard_confidential.py"
        with tempfile.TemporaryDirectory() as d:
            (Path(d) / "config").mkdir()
            (Path(d) / "config" / "機密語_共通.txt").write_text("秘密計画\n", encoding="utf-8")
            env = {"CLAUDE_PROJECT_DIR": d, "PATH": "/usr/bin:/bin"}
            def run(q):
                inp = json.dumps({"tool_name": "WebSearch", "tool_input": {"query": q}}, ensure_ascii=False)
                return subprocess.run([sys.executable, str(script)], input=inp.encode("utf-8"),
                                      capture_output=True, env=env).returncode
            self.assertEqual(run("秘密計画 道路"), 2)
            self.assertEqual(run("道路構造令"), 0)


class TestNewProject(unittest.TestCase):
    def test_relative_data_root_link_resolves(self):
        import os
        import shutil
        with tempfile.TemporaryDirectory() as d:
            d = Path(d)
            shutil.copytree(ROOT / "tools", d / "tools")
            shutil.copytree(ROOT / "domains", d / "domains")
            shutil.copytree(ROOT / "projects" / "_template", d / "projects" / "_template")
            env = dict(os.environ)
            env.pop("KENKON_PROJECTS_ROOT", None)
            r = subprocess.run([sys.executable, str(d / "tools" / "new_project.py"), "--no", "2026-999",
                                "--name", "相対テスト", "--domain", "道路", "--client", "X",
                                "--data-root", "data"], cwd=d, capture_output=True, env=env)
            self.assertEqual(r.returncode, 0, r.stderr.decode("utf-8", "replace"))
            link = d / "projects" / "2026-999_相対テスト"
            self.assertTrue(link.is_symlink())
            self.assertTrue((link / "CLAUDE.md").exists(), "リンク先が解決できない")


class TestPublicRepoSafety(unittest.TestCase):
    """公開リポジトリに実データが入らないことを検査する。"""

    def test_sensitive_files_are_ignored(self):
        paths = [
            "config/機密語_共通.txt",
            "knowledge/技術者・実績一覧.md",
            "projects/2026-012_実案件/CLAUDE.md",
            "proposals/R08-001_実案件/03_提案書原稿/原稿.md",
            "メモ.local.md",
            "05_報告書.docx",
        ]
        for p in paths:
            r = subprocess.run(["git", "check-ignore", "-q", "--no-index", p], cwd=ROOT)
            self.assertEqual(r.returncode, 0, f"{p} が .gitignore で除外されていない")

    def test_templates_are_tracked(self):
        for p in ["projects/_template/CLAUDE.md", "config/機密語_共通.example.txt",
                  "knowledge/技術者・実績一覧.example.md"]:
            r = subprocess.run(["git", "check-ignore", "-q", "--no-index", p], cwd=ROOT)
            self.assertNotEqual(r.returncode, 0, f"{p} が除外されている")


class TestPrompts(unittest.TestCase):
    def test_fifty_prompts_ten_per_category(self):
        items = json.loads((ROOT / "prompts" / "prompts.json").read_text(encoding="utf-8"))
        self.assertEqual(len(items), 50)
        cats = {}
        for p in items:
            cats[p["cat"]] = cats.get(p["cat"], 0) + 1
        self.assertTrue(all(v == 10 for v in cats.values()), cats)


if __name__ == "__main__":
    unittest.main()
