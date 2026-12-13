import shutil
import subprocess
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory


class LoadSkillTest(unittest.TestCase):
    def setUp(self):
        workspace = TemporaryDirectory()
        self.addCleanup(workspace.cleanup)
        self.root = Path(workspace.name)
        self.loader = self.root / "load_skill.py"
        shutil.copyfile(Path(__file__).resolve().parents[1] / "load_skill.py", self.loader)
        self.rules = self.root / "AGENTS.md"
        self.skill = self.root / ".agents/skills/local-cross-check/SKILL.md"
        self.skill.parent.mkdir(parents=True)

    def load(self, name="local-cross-check"):
        return subprocess.run(
            [sys.executable, "-I", str(self.loader), name],
            cwd=self.skill.parent,
            capture_output=True,
            encoding="utf-8",
        )

    def test_reloads_rules_before_skill_on_each_call(self):
        self.skill.write_text("核对流程", encoding="utf-8")
        receipts = []
        for policy in ("规则甲", "规则甲", "规则乙"):
            self.rules.write_text(policy, encoding="utf-8-sig")
            result = self.load()
            self.assertEqual(result.returncode, 0, result.stderr)
            self.assertLess(result.stdout.index(policy), result.stdout.index("核对流程"))
            receipt = result.stdout.splitlines()[-1]
            self.assertTrue(receipt.startswith("RULES_LOADED skill=local-cross-check "))
            receipts.append(dict(item.split("=") for item in receipt.split()[1:]))
        self.assertEqual(len({r["check_id"] for r in receipts}), 3)
        self.assertEqual(receipts[0]["rules"], receipts[1]["rules"])
        self.assertNotEqual(receipts[1]["rules"], receipts[2]["rules"])

    def test_invalid_rules_stop_before_even_a_missing_skill(self):
        for content in (None, b" \n", b"\xff"):
            with self.subTest(content=content):
                if content is not None:
                    self.rules.write_bytes(content)
                result = self.load()
                self.assertNotEqual(result.returncode, 0)
                self.assertEqual(result.stdout, "")
                self.assertIn("BLOCKED:", result.stderr)
                self.assertIn("AGENTS.md", result.stderr)

    def test_missing_skill_does_not_emit_a_partial_result(self):
        self.rules.write_text("规则甲", encoding="utf-8")
        result = self.load()
        self.assertNotEqual(result.returncode, 0)
        self.assertEqual(result.stdout, "")
        self.assertIn("SKILL.md", result.stderr)

    def test_rejects_paths_instead_of_skill_names(self):
        result = self.load("../other")
        self.assertNotEqual(result.returncode, 0)
        self.assertEqual(result.stdout, "")
        self.assertIn("不能传入路径", result.stderr)
