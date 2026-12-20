"""Public regression suite. Only synthetic rows and the bundled demo are used."""

import base64
import codecs
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook


SKILL = Path(__file__).resolve().parents[1]
ROOT = SKILL.parent
SCRIPTS = SKILL / "scripts"
PACKAGE = SKILL
if not (SKILL / "examples").is_dir() or not (SKILL / "README.md").is_file():
    PACKAGE = ROOT / "release" / SKILL.name
SAMPLE = PACKAGE / "examples/sample_monthly_2025_2026.csv"
BRIEF = PACKAGE / "examples/sample_brief.json"
ANALYZE = SCRIPTS / "analyze_customs.py"
REPORT = SCRIPTS / "write_report.py"
PAGES = ["先看这里", "国家排名", "各国明细", "趋势明细", "市场解读", "月度与来源"]
FIELDS = "商品编码,商品名称,贸易伙伴编码,贸易伙伴名称,第一数量,第一计量单位,美元\n"
ROW = "95071000,钓鱼竿,601,澳大利亚,2,副,10\n"
NODE = shutil.which("node")


class CrossPlatformTests(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory(prefix=".cross-", dir=Path.cwd())
        self.addCleanup(temp.cleanup)
        self.work = Path(temp.name).resolve()
        self.analysis = self.work / "结果/analysis.json"
        self.output = self.work / "示例报告.xlsx"

    def command(self, *args, status=0, **env):
        result = subprocess.run(
            list(map(str, args)), cwd=self.work, capture_output=True, encoding="utf-8",
            env={**os.environ, "PYTHONIOENCODING": "cp1252", **env},
        )
        self.assertNotIn("Traceback", result.stderr)
        self.assertNotIn("UnicodeEncodeError", result.stderr)
        self.assertEqual(result.returncode, status, result.stderr)
        return result.stderr if status else result.stdout

    def python(self, *args, **kwargs):
        return self.command(sys.executable, "-B", *args, **kwargs)

    def analyze(self, *args, **env):
        stdout = self.python(ANALYZE, *args, "-o", self.analysis, **env)
        self.assertEqual(stdout, "")
        raw = self.analysis.read_bytes()
        self.assertTrue(raw.startswith(b"{") and raw.endswith(b"}\n"))
        return json.loads(raw.decode("utf-8"))

    def book(self):
        book = load_workbook(self.output, data_only=True)
        self.addCleanup(book.close)
        self.assertEqual(book.sheetnames, PAGES)
        return book

    def test_demo_console_json_and_workbook(self):
        for encoding in ("cp1252", "cp936"):
            with self.subTest(encoding=encoding):
                env = {"PYTHONIOENCODING": encoding}
                data = self.analyze("--monthly", SAMPLE, **env)
                stdout = self.python(ANALYZE, "--monthly", SAMPLE, **env)
                self.assertEqual(stdout, self.analysis.read_text(encoding="utf-8"))
                self.assertIn("澳大利亚", stdout)
                self.assertEqual((data["currency"], data["latest_month"]), ("USD", "2026-09"))
                ranks = data["products"][0]["market_ranks"]
                aus = next(r for r in ranks if r["market"] == "澳大利亚")
                self.assertEqual((aus["size_rank"], aus["three_amount"]), (1, 21600))
                self.assertEqual(aus["quarter_yoy"], [10, 20, 30])
                printed = self.python(REPORT, self.analysis, BRIEF, self.output, **env)
                self.assertEqual(printed.strip(), str(self.output.resolve()))
                book = self.book()
                row = next(r for r in book["各国明细"].values if r[2] == "澳大利亚")
                self.assertEqual((row[6], *row[10:13]), (21600, .1, .2, .3))
                for sheet in book:
                    self.assertEqual({c.font.name for r in sheet for c in r if c.value is not None}, {"Arial"})
                    self.assertTrue(all((r.height or 0) <= 409 for r in sheet.row_dimensions.values()))
                book.close()

    def test_chinese_errors_and_output_protection(self):
        source = self.work / "原表–测试.csv"
        source.write_bytes(SAMPLE.read_bytes())
        for encoding in ("cp1252", "cp936"):
            env = {"PYTHONIOENCODING": encoding}
            msg = self.python(ANALYZE, "缺失–表.csv", status=2, **env)
            self.assertIn("海关原表校验失败", msg)
            self.assertIn("缺失–表.csv", msg)
            msg = self.python(REPORT, "不存在.json", BRIEF, self.output, status=1, **env)
            self.assertIn("导出失败", msg)
        self.python(ANALYZE, source, "--output", source, status=2)
        self.assertEqual(source.read_bytes(), SAMPLE.read_bytes())
        self.python(ANALYZE, source, "--output", self.analysis)
        before = self.analysis.read_bytes()
        self.python(ANALYZE, "缺失.csv", "-o", self.analysis, status=2)
        self.assertEqual(self.analysis.read_bytes(), before)

    def test_json_encodings(self):
        self.analyze("--monthly", SAMPLE)
        original = self.analysis.read_text(encoding="utf-8")
        brief = self.work / "brief.json"
        for encoding, bom in [("utf-16-le", codecs.BOM_UTF16_LE), ("utf-16-be", codecs.BOM_UTF16_BE),
                              ("utf-16-le", b""), ("utf-16-be", b""), ("gb18030", b""), ("utf-8-sig", b"")]:
            with self.subTest(encoding=encoding, bom=bom):
                self.analysis.write_bytes(bom + original.encode(encoding))
                brief.write_bytes(bom + BRIEF.read_text(encoding="utf-8").encode(encoding))
                self.output.unlink(missing_ok=True)
                self.python(REPORT, self.analysis, brief, self.output)
                self.book().close()

    def test_csv_encodings_and_period_paths(self):
        name = "数据导出-2.csv"
        for encoding, bom in [("utf-16-le", codecs.BOM_UTF16_LE), ("utf-16-be", codecs.BOM_UTF16_BE),
                              ("gb18030", b"")]:
            (self.work / name).write_bytes(bom + (FIELDS + ROW).encode(encoding))
            for source, key in [(name, ".\\" + name), (name, "./" + name),
                                (".\\" + name, name), ("./" + name, name)]:
                with self.subTest(encoding=encoding, source=source, key=key):
                    data = self.analyze(source, "--period", key + "=2025")
                    period, = data["products"][0]["periods"]
                    self.assertEqual((period["start"], period["end"], period["amount"]),
                                     ("2025-01", "2025-12", 10))

    def test_ambiguous_names_need_explicit_paths(self):
        name = "原表.csv"
        (self.work / "子目录").mkdir()
        (self.work / name).write_text(FIELDS + ROW, encoding="utf-8")
        other = "子目录/" + name
        (self.work / other).write_text(FIELDS + ROW * 2, encoding="utf-8")
        msg = self.python(ANALYZE, name, other, "--period", name + "=2025", status=2)
        self.assertIn("未匹配到唯一", msg)
        data = self.analyze(name, other, "--period", r".\原表.csv=2025",
                            "--period", r"./子目录\原表.csv=2026")
        periods = data["products"][0]["periods"]
        self.assertEqual([(p["start"], p["amount"]) for p in periods], [("2025-01", 10), ("2026-01", 20)])

    def test_zero_shipments_vs_missing_month(self):
        path = self.work / "分月.csv"
        for missing in (False, True):
            rows = "".join(f"2026{m:02},95071000,钓鱼竿,305,法国,1,副,5\n"
                           for m in range(1, 10) if not (missing and m == 8))
            path.write_text("数据年月," + FIELDS + rows + "202601," + ROW, encoding="utf-8")
            data = self.analyze("--monthly", "--market", "澳大利亚", path)
            product = data["products"][0]
            aus = next(m for m in product["markets"] if m["market"] == "澳大利亚")
            q = aus["quarters"][-1]
            self.assertEqual(q["missing_months"], ["2026-08"] if missing else [])
            self.assertEqual((q["amount"], q["quantity"]), (None, None) if missing else (0, 0))
            self.assertEqual(product["monthly"][7]["amount"], None if missing else 5)

    def test_equal_provinces_and_leading_zero(self):
        path = self.work / "2025.csv"
        rows = "".join(f"3011100,观赏鱼,601,澳大利亚,1,千克,55,{p}省\n" for p in ("广东", "山东"))
        path.write_text(FIELDS.strip() + ",注册地名称\n" + rows, encoding="utf-8")
        data = self.analyze(path)
        product, = data["products"]
        self.assertEqual(product["hs"], "03011100")
        self.assertIn("补前导零", "".join(data["warnings"]))
        self.assertEqual(product["periods"][0]["amount"], 110)
        self.assertEqual(data["duplicate_records"], 0)
        self.assertCountEqual(product["top_provinces"], [
            {"province": p, "amount": 55, "share_pct": 50} for p in ("广东省", "山东省")])

    def test_truncation_warning_on_both_pages(self):
        path = self.work / "2025.csv"
        path.write_text(FIELDS + ROW * 10000, encoding="utf-8")
        data = self.analyze(path)
        self.assertEqual(data["raw_records"], 10000)
        self.assertIn("截断", "".join(data["warnings"]))
        self.python(REPORT, self.analysis, BRIEF, self.output)
        book = self.book()
        for page in ("先看这里", "月度与来源"):
            self.assertTrue(any("截断" in str(v) and "10,000" in str(v) for r in book[page].values for v in r))

    def test_market_outside_top_ten_and_redirect_rejection(self):
        path = self.work / "2025.csv"
        rows = "".join(f"95071000,钓鱼竿,{n},市场{n},3,副,{n}\n" for n in range(101, 111))
        path.write_text(FIELDS + ROW + rows, encoding="utf-8")
        product, = self.analyze(path)["products"]
        aus = next(r for r in product["market_ranks"] if r["market"] == "澳大利亚")
        self.assertEqual(aus["size_rank"], 11)
        self.assertIn("澳大利亚", [m["market"] for m in product["markets"]])
        self.python(REPORT, self.analysis, BRIEF, self.output)
        brief = self.work / "跳转.json"
        data = json.loads(BRIEF.read_text(encoding="utf-8"))
        data["sources"] = [{"name": "搜索", "detail": "跳转", "url": "https://www.google.com/url?q=https://example.org"}]
        brief.write_text(json.dumps(data), encoding="utf-8")
        msg = self.python(REPORT, self.analysis, brief, self.output, status=1)
        self.assertIn("不能用搜索跳转链接", msg)

    def test_failed_json_replace_preserves_previous_file(self):
        self.analyze("--monthly", SAMPLE)
        before = self.analysis.read_bytes()
        code = """
import sys
from unittest.mock import patch
sys.path.insert(0, sys.argv.pop(1))
import analyze_customs
with patch("analyze_customs.os.replace", side_effect=PermissionError("locked")):
    analyze_customs.main()
"""
        msg = self.python("-c", code, SCRIPTS, SAMPLE, "-o", self.analysis, status=2)
        self.assertIn("分析结果写入失败", msg)
        self.assertEqual(self.analysis.read_bytes(), before)
        self.assertFalse(list(self.analysis.parent.glob(".customs-*")))

    def test_locked_workbook_preserves_previous_file(self):
        self.analyze("--monthly", SAMPLE)
        self.output.write_bytes(b"previous workbook")
        code = """
import sys
from unittest.mock import patch
sys.path.insert(0, sys.argv.pop(1))
import write_report
with patch("write_report.os.replace", side_effect=PermissionError("locked")):
    write_report.main()
"""
        msg = self.python("-c", code, SCRIPTS, self.analysis, BRIEF, self.output, status=1)
        self.assertIn("正在被 WPS 或 Excel 打开占用", msg)
        self.assertIn("示例报告.xlsx", msg)
        self.assertEqual(self.output.read_bytes(), b"previous workbook")
        self.assertFalse(list(self.work.glob(".customs-*")))

    @unittest.skipUnless(NODE, "Node.js is not installed")
    def test_node_override_and_store_stub(self):
        self.analyze("--monthly", SAMPLE)
        if os.name == "nt":
            stub = self.work / "python3.cmd"
            stub.write_text("@exit /b 9009\n", encoding="ascii")
        else:
            stub = self.work / "python3"
            stub.write_text("#!/bin/sh\nexit 9009\n", encoding="ascii")
            stub.chmod(0o755)
        args = (NODE, REPORT.with_suffix(".mjs"), self.analysis, BRIEF, self.output)
        # First force an absolute interpreter, then require discovery via PATH.
        for override in (sys.executable, ""):
            with self.subTest(override=bool(override)):
                self.output.unlink(missing_ok=True)
                path = str(self.work)
                if not override:
                    path += os.pathsep + str(Path(sys.executable).parent) + os.pathsep + os.environ["PATH"]
                self.command(*args, CUSTOMS_REPORT_PYTHON=override, PATH=path)
                self.book().close()
        if os.name != "nt":
            msg = self.command(*args, CUSTOMS_REPORT_PYTHON="", PATH=str(self.work), status=1)
            self.assertIn("未找到可用的 Python 3.9+", msg)


class DistributionTests(unittest.TestCase):
    def test_public_tree(self):
        self.assertTrue((SKILL / "SKILL.md").is_file())
        self.assertTrue((SKILL / "references/customs-portal-export.md").is_file())
        for root in {SKILL, PACKAGE}:
            for directory, dirs, files in os.walk(root):
                dirs[:] = [d for d in dirs if d not in {".git", ".venv"}]
                self.assertFalse({".DS_Store", "__pycache__"} & set(dirs + files), directory)
                for name in files:
                    path = Path(directory) / name
                    self.assertNotEqual(path.suffix, ".pyc")
                    self.assertNotRegex(path.read_bytes(), rb"(?i)(?:[a-z]:)?[/\\](?:users|home)[/\\]", str(path))

    def test_readme_install_commands(self):
        readme = (PACKAGE / "README.md").read_text(encoding="utf-8").replace(r"\|", "|")
        commands = re.findall(r"`((?:d=|\$d=)[^`]+)`", readme)
        self.assertEqual(len(commands), 12)
        items = "SKILL.md requirements.txt scripts references examples README.md LICENSE"
        windows = os.name == "nt"
        shell = (shutil.which("powershell") or shutil.which("pwsh")) if windows else shutil.which("sh")
        for parent in (".codex/skills", ".gemini/config/skills", ".cursor/skills",
                       ".claude/skills", ".config/opencode/skills", ".gemini/skills"):
            rel = parent + "/china-customs-market-analysis"
            posix = f'd="$HOME/{rel}" && test ! -e "$d" && mkdir -p "$d" && cp -R {items} "$d/"'
            win_rel = rel.replace("/", "\\")
            ps = (f'$d="$HOME\\{win_rel}"; ' + 'if (Test-Path $d) { throw "目录已存在：$d" }; '
                  'New-Item -ItemType Directory -Force $d | Out-Null; Copy-Item -Recurse '
                  + items.replace(" ", ",") + " $d")
            with self.subTest(tool=parent):
                self.assertIn(posix, commands)
                self.assertIn(ps, commands)
                if shell:
                    self.check_install(shell, ps if windows else posix, rel, windows)

    def check_install(self, shell, command, rel, windows):
        with tempfile.TemporaryDirectory(dir=Path.cwd()) as folder:
            home = Path(folder).resolve()
            if windows:
                # PowerShell's automatic HOME does not follow the HOME environment variable.
                script = """
$ErrorActionPreference = 'Stop'
Set-Variable HOME $env:TEST_HOME -Force
if ($HOME -ne $env:TEST_HOME) { throw "Unexpected HOME" }
try {
""" + command + """
} catch {
    if ($_.Exception.Message -like '目录已存在：*') { exit 17 }
    throw
}
"""
                encoded = base64.b64encode(script.encode("utf-16-le")).decode("ascii")
                args = [shell, "-NoProfile", "-NonInteractive", "-EncodedCommand", encoded]
            else:
                args = [shell, "-c", command]

            def install():
                return subprocess.run(args, cwd=PACKAGE, capture_output=True,
                                      env={**os.environ, "HOME": str(home), "TEST_HOME": str(home)})

            first = install()
            self.assertEqual(first.returncode, 0, first.stderr)
            dest = home / rel
            copied = [f.relative_to(dest) for f in dest.rglob("*") if f.is_file()]
            self.assertEqual(len(copied), 11)
            for item in copied:
                self.assertEqual((dest / item).read_bytes(), (PACKAGE / item).read_bytes(), str(item))
            marker = dest / "SKILL.md"
            marker.write_bytes(b"keep")
            self.assertEqual(install().returncode, 17 if windows else 1)
            self.assertEqual(marker.read_bytes(), b"keep")


if __name__ == "__main__":
    unittest.main()
