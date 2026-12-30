"""第二批研究工具的离线 CLI 验收。Python 3.10+，无需第三方库。"""
import csv
from io import StringIO
import json
import math
from pathlib import Path
import shutil
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest


SKILLS = Path(__file__).resolve().parents[1] / "skills"


class ResearchTests(unittest.TestCase):
    def setUp(self):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.tmp = Path(directory.name)

    def cli(self, script, *args, status=0):
        proc = subprocess.run([sys.executable, "-B", script, *args], cwd=self.tmp,
                              text=True, capture_output=True, timeout=30)
        self.assertEqual(proc.returncode, status, f"{script.name}: {proc.stdout}\n{proc.stderr}")
        return proc.stdout

    def save_json(self, name, data):
        path = self.tmp / name
        path.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
        return path

    def test_industry(self):
        skill = SKILLS / "industry-research"
        script = skill / "scripts/industry_tracker.py"
        source = skill / "examples/indicators.csv"
        original = source.read_text(encoding="utf-8").rstrip()
        modified = self.tmp / "indicators.csv"
        # 新期读数和旧期修订都在截止日后发布。
        modified.write_text(original + "\n终端需求,台/月,2030-06-30,2030-07-02,120,S4,ge,115,35"
                            + "\n终端需求,台/月,2030-05-31,2030-07-01,110,S5,ge,115,35\n", encoding="utf-8")

        def rows(cutoff):
            result = self.cli(script, modified, "--as-of", cutoff)
            return {r["指标"]: r for r in csv.DictReader(StringIO(result))}

        dashboard = self.tmp / "test.html"
        self.cli(script, source, "--as-of", "2030-06-30", "--html", dashboard)
        self.assertEqual(dashboard.read_text(encoding="utf-8"), (skill / "examples/tracker.html").read_text(encoding="utf-8"))
        before = rows("2030-06-30")
        for name, (old, new) in {"终端需求": (90, 100), "验收能力": (85, 90), "单位贡献": (29, 30)}.items():
            self.assertEqual(int(before[name]["读数"]), new)
            self.assertEqual(int(before[name]["较上期变化"]), new - old)
            self.assertEqual(before[name]["判断"], "未触发")
        after = rows("2030-07-02")["终端需求"]
        self.assertEqual((after["来源"], after["较上期变化"], after["判断"]), ("S4", "10", "触发"))
        self.cli(script, modified, "--as-of", "2029-01-01", status=1)
        modified.write_text(original + "\n" + original.splitlines()[1] + "\n", encoding="utf-8")
        self.cli(script, modified, "--as-of", "2030-06-30", status=1)

    def test_financials(self):
        root = SKILLS / "stock-research"
        script, data = root / "scripts/check_financials.py", root / "examples/financials.csv"
        early = self.cli(script, data, "--as-of", "2026-06-30")
        self.assertIn("0.01 | 需复核", early)
        self.assertIn("25.0% | 1 | 基数≤0", early)
        self.assertIn("33.3% | 0.18 | 50.0%", early)
        self.assertNotIn("S14", early)
        late = self.cli(script, data, "--as-of", "2026-08-20")
        self.assertIn("S14", late)
        self.assertNotIn(" S1 |", late)
        mixed = self.tmp / "half.csv"
        mixed.write_text(data.read_text(encoding="utf-8").replace("-Q1", "-H1").replace("-03-31", "-06-30").replace("-04-25", "-07-25").replace("-04-27", "-07-27"), encoding="utf-8")
        self.assertIn("2025-H1 | 2.4 | 33.3%", self.cli(script, mixed, "--as-of", "2026-07-31"))
        mixed.write_text(mixed.read_text(encoding="utf-8").replace("2026-H1,2025-H1", "2026-H1,2025-Q1"), encoding="utf-8")
        self.cli(script, mixed, "--as-of", "2026-07-31", status=2)

    def test_quick_research(self):
        skill = SKILLS / "stock-quick-research"
        run = skill / "scripts/quick_check.py"
        files = skill / "examples"
        self.cli(run, "brief", files / "brief.md")
        incomplete = self.tmp / "brief.md"
        incomplete.write_text((files / "brief.md").read_text(encoding="utf-8").replace("证伪", "缺项"), encoding="utf-8")
        self.cli(run, "brief", incomplete, status=1)
        result = self.cli(run, "multiples", files / "forecast.csv")
        self.assertIn("20.87 | 2.09 | 已更新 4/6", result)
        self.assertIn("15.81 | 1.58 | 更新中 2/6", result)
        header = (files / "forecast.csv").read_text(encoding="utf-8").splitlines()[0]
        modified = self.tmp / "case.csv"
        modified.write_text(header+"\n2026,24,10,-1,4,6\n2027,24,11,1,0,6\n", encoding="utf-8")
        result = self.cli(run, "multiples", modified)
        self.assertIn("不适用 | 2.40", result)
        self.assertIn("无更新样本", result)
        modified.write_text(header+"\n2026,24,10,2,5,4\n", encoding="utf-8")
        self.cli(run, "multiples", modified, status=1)

    def test_bundled_materials(self):
        for name in ("industry-research", "stock-quick-research", "stock-research", "pe-research"):
            with self.subTest(name=name):
                skill = SKILLS / name
                script = skill / "scripts/check_sources.py"
                config = skill / "examples/sources.json"
                ledger = skill / "examples/evidence.csv"
                plan = json.loads(self.cli(script, config))
                report = json.loads(self.cli(script, config, ledger))
                self.assertTrue(plan["need_evidence"])
                self.assertTrue(set(report["need_evidence"]) < set(plan["need_evidence"]))
                self.assertTrue(report["limits"])
                self.cli(script, config, ledger, "--strict", status=1)

    def test_stock(self):
        skill = SKILLS / "stock-research"
        script = skill / "scripts/check_case.py"
        source = skill / "examples/pe-case.json"
        data = json.loads(source.read_text(encoding="utf-8"))
        lines = self.cli(script, source).splitlines()[1:]
        self.assertEqual(len(lines), 3)
        names = set()
        for line in lines:
            name, *values = (s.strip() for s in line.split("|"))
            names.add(name)
            case = data["scenarios"][name]
            revenue = 10 * case["opening_acceptance"] + 8 * 0.25 + 2.2
            profit = revenue * case["net_margin"]
            implied = (12 * 2 / 20 / case["net_margin"] - 4.2) / 10
            self.assertEqual(values, [f"{revenue:.2f}", f"{profit:.3f}", f"{24/profit:.2f}",
                                      f"{profit*20/2:.2f}", f"{implied:.1%}"])
        self.assertEqual(names, set(data["scenarios"]))
        for key, value in [("opening_acceptance", 1.01), ("net_margin", 0)]:
            with self.subTest(key=key):
                invalid = json.loads(source.read_text(encoding="utf-8"))
                invalid["scenarios"]["mainstream"][key] = value
                self.cli(script, self.save_json("invalid.json", invalid), status=2)

    def test_exit(self):
        skill = SKILLS / "pe-research"
        script = skill / "scripts/exit_returns.py"
        source = skill / "examples/exit-input.json"
        data = json.loads(source.read_text(encoding="utf-8"))
        output = json.loads(self.cli(script, source))
        self.assertEqual(len(output), 3)
        for case, row in zip(data["scenarios"], output, strict=True):
            share = 0.1 * math.prod(1 - r for r in case["dilution"])
            equity = case["equity_value"] if "equity_value" in case else case["net_parent"] * case["exit_pe"]
            proceeds = equity * share * (1 - case["exit_discount"])
            ratio = proceeds / data["investment"]
            self.assertEqual(row["scenario"], case["name"])
            for key, value in {"exit_share": share, "equity_value": equity, "proceeds": proceeds,
                               "moic": ratio, "irr": ratio ** (1 / case["years_to_cash"]) - 1}.items():
                self.assertAlmostEqual(row[key], value)
        data["scenarios"] = [dict(data["scenarios"][-1], equity_value=0)]
        failed_exit = json.loads(self.cli(script, self.save_json("zero.json", data)))[0]
        self.assertEqual((failed_exit["moic"], failed_exit["irr"]), (0, -1))
        for key, value in [("years_to_cash", 0), ("dilution", [1.01]), ("exit_discount", -0.1)]:
            invalid = dict(data, scenarios=[dict(data["scenarios"][0], **{key: value})])
            self.cli(script, self.save_json("invalid.json", invalid), status=2)

    def test_source_registers(self):
        for skill in ("industry-research", "stock-research", "stock-quick-research", "pe-research"):
            with self.subTest(skill=skill):
                self.check_register(skill)

    def check_register(self, skill):
        # 隔离测试规则，不绑定某技能的业务类别；执行文件与发布版逐字相同。
        root = self.tmp / skill
        (root / "scripts").mkdir(parents=True)
        (root / "references").mkdir()
        script = root / "scripts/check_sources.py"
        shutil.copyfile(SKILLS / skill / "scripts/check_sources.py", script)
        plan = {"primary": "核验原件", "market": "复核市场口径", "news": "检查报道"}
        (root / "references/source-plan.json").write_text(json.dumps(plan), encoding="utf-8")
        config = {"as_of": "2030-06-30", "routes": {"market": ["公开参照"], "news": []}}
        cfg = self.save_json("sources.json", config)
        pending = json.loads(self.cli(script, cfg, "--strict", status=1))
        self.assertEqual(set(pending["need_source"]), {"primary", "news"})
        self.assertEqual(set(pending["need_evidence"]), set(plan))
        evidence = self.tmp / "evidence.csv"

        def write(rows):
            with evidence.open("w", encoding="utf-8", newline="") as handle:
                writer = csv.writer(handle)
                writer.writerow("id kind source published period locator status".split())
                for ident, kind, origin, date, state in rows:
                    writer.writerow([ident, kind, origin, date, "2030Q1", "表一", state])

        rows = [("S1", "market", "公开参照", "2030-06-30", "verified"),
                ("S2", "market", "公开参照", "2030-06-29", "lead"),
                ("S3", "primary", "-", "-", "unavailable")]
        write(rows)
        result = json.loads(self.cli(script, cfg, evidence))
        self.assertEqual(result["verified_ids"], {"primary": [], "market": ["S1"], "news": []})
        self.assertEqual({r["id"] for r in result["limits"]}, {"S2", "S3"})
        self.cli(script, cfg, evidence, "--strict", status=1)
        for origin, date in [("未授权渠道", "2030-06-30"), ("公开参照", "2030-07-01")]:
            write([("S1", "market", origin, date, "verified")])
            self.cli(script, cfg, evidence, status=2)
        config["routes"].update(primary=["授权底稿"], news=["授权摘要"])
        self.save_json("sources.json", config)
        write(rows[:1] + [("S2", "primary", "授权底稿", "2030-06-30", "verified"),
                          ("S3", "news", "授权摘要", "2030-06-30", "verified")])
        complete = json.loads(self.cli(script, cfg, evidence, "--strict"))
        self.assertEqual(complete["need_evidence"], [])


if __name__ == "__main__":
    unittest.main(verbosity=2)
