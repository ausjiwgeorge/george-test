"""Read the current project rules before the selected skill, without running it."""

import hashlib
import re
import sys
from pathlib import Path
from uuid import uuid4


ROOT = Path(__file__).resolve().parent


def read_required(relative_path):
    path = ROOT / relative_path
    try:
        if not path.is_file() or path.resolve(strict=True) != path:
            sys.exit(f"BLOCKED: {relative_path} 不存在或不是项目内的普通文件。")
        text = path.read_text(encoding="utf-8-sig")
    except (OSError, RuntimeError, UnicodeError):
        sys.exit(f"BLOCKED: 无法以 UTF-8 完整读取 {relative_path}。")
    if not text.strip() or "\x00" in text:
        sys.exit(f"BLOCKED: {relative_path} 为空或不是有效文本。")
    return text


def main():
    if len(sys.argv) != 2 or not re.fullmatch(r"[a-z0-9]+(?:-[a-z0-9]+)*", sys.argv[1]):
        sys.exit("BLOCKED: 请指定技能名，例如 local-cross-check，不能传入路径。")

    name = sys.argv[1]
    skill_path = f".agents/skills/{name}/SKILL.md"
    rules = read_required("AGENTS.md")
    skill = read_required(skill_path)

    # Publish neither document until both reads succeed.
    digest = hashlib.sha256(rules.encode("utf-8")).hexdigest()[:12]
    print(f"=== AGENTS.md ===\n{rules}\n=== {skill_path} ===\n{skill}")
    print(f"RULES_LOADED skill={name} check_id={uuid4().hex[:12]} rules={digest}")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    main()
