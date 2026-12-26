from pathlib import Path
import re
root = Path(__file__).resolve().parents[1]
required = ["SKILL.md", "README.md", "LICENSE", ".gitignore",
            "references/local-review-rules.template.md",
            "references/review-coverage-checklist.md",
            "tests/manual-test-cases.md", "scripts/validate_public_package.py",
            "scripts/review_checks.py", "tests/test_review_checks.py"]
missing = [x for x in required if not (root / x).is_file()]
if missing:
    raise SystemExit(f"Missing required files: {missing}")
skill = (root / "SKILL.md").read_text(encoding="utf-8")
if not skill.startswith("---" + chr(10)):
    raise SystemExit("SKILL.md must start with YAML frontmatter")
front = skill.split("---", 2)[1]
if not re.search(r"(?m)^name:\s*undergraduate-opening-report-review\s*$", front):
    raise SystemExit("Invalid or missing Skill name in frontmatter")
if not re.search(r"(?m)^description:\s*.+", front):
    raise SystemExit("Missing Skill description")
for section in ["每份报告必查", "研究内容与目录审查", "Word文件操作要求", "跨用户复用与本地配置", "定题强制核查与批注验收", "开题报告审查汇总.md"]:
    if section not in skill:
        raise SystemExit(f"Missing required section: {section}")
for path in root.rglob("*"):
    if not path.is_file() or path.name == "validate_public_package.py" or ".git" in path.parts:
        continue
    try:
        content = path.read_text(encoding="utf-8")
    except UnicodeDecodeError:
        continue
    if "BaiduSyncdisk" in content or "17849" in content or "武汉工商学院" in content:
        raise SystemExit(f"Private path or institution found in {path.relative_to(root)}")
    if re.search(r"\b\d{8}\b", content):
        raise SystemExit(f"Possible student ID found in {path.relative_to(root)}")
print("PASS: public package structure, Skill metadata, required sections, and privacy lint.")
