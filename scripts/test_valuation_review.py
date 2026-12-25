"""离线核验文档样例、适用范围与工作簿公式。装有 soffice 时重算临时副本。"""

import io
import json
import re
import shutil
import subprocess
import tempfile
import unittest
from contextlib import redirect_stdout
from copy import deepcopy
from datetime import date
from pathlib import Path

from openpyxl import load_workbook

if __package__:
    from . import add_checks, dcf, excess_return, holding_bridge, reit, rnpv
    from . import valuation_review as review
else:
    import add_checks
    import dcf
    import excess_return
    import holding_bridge
    import reit
    import rnpv
    import valuation_review as review

ROOT = Path(__file__).resolve().parents[1]


def example(module):
    return json.loads(re.search(r"\{.*\n\}", module.__doc__, re.DOTALL).group())


def fragment(topic):
    text = (ROOT / "references" / f"valuation-{topic}.md").read_text(encoding="utf-8")
    return json.loads(text.split("```json")[1].split("```")[0])


def full_example():
    cfg = example(dcf) | fragment("review-detail")
    sc = cfg["scenarios"]["基准"]
    del sc["growth"], sc["margin"]
    sc.update(fragment("dcf"))
    return cfg


def render(folder, module, cfg, stem):
    src, dst = folder / f"{stem}.json", folder / f"{stem}.xlsx"
    src.write_text(json.dumps(cfg, ensure_ascii=False), encoding="utf-8")
    with redirect_stdout(io.StringIO()):
        module.main(src, dst)
    return dst


class ReviewTests(unittest.TestCase):
    def test_example_assumption_deltas(self):
        for cfg in (example(dcf), full_example()):
            with self.subTest(date=cfg["valuation_date"]):
                base = dcf.value(cfg, dcf.prepare(cfg, cfg["scenarios"]["基准"]))
                reported = {row[0]: row[5] for row in cfg["assumptions"]}
                for alt, (label, value) in zip(cfg["alternatives"], dcf.alternatives(cfg), strict=True):
                    (key,) = alt["set"]
                    name = {"margin": "末年利润率", "wacc": "WACC"}[key]
                    expected = " / ".join(f"{value[k] - base[k]:+.2f}" for k in ("perpetuity", "multiple"))
                    self.assertEqual(reported[name], expected, label)

    def test_review_gaps(self):
        cfg = example(dcf) | fragment("review")
        with tempfile.TemporaryDirectory() as tmp:
            wb = load_workbook(render(Path(tmp), dcf, cfg, "gaps"))
            self.assertEqual(wb["历史估值"]["C5"].value, 0)
            self.assertIsNone(wb["历史估值"]["E5"].value)
            self.assertNotIn("EPV", wb.sheetnames)
            self.assertIn(cfg["review"]["gaps"]["returns"], wb["投资回报"]["A10"].value)
            for reason in cfg["review"]["gaps"].values():
                self.assertIn(reason, wb["安全边际"]["A22"].value)

    def test_check_categories(self):
        for name in ("历史分位和同行", "EPV 与安全边际", "持有回报和压力测试"):
            add_checks.check(
                [
                    {
                        "type": name,
                        "claim": "示例",
                        "source": "示例",
                        "link": "https://example.com",
                        "found": "复算一致",
                        "result": "一致",
                    }
                ]
            )

    def test_drivers(self):
        cfg = full_example()
        sc = cfg["scenarios"]["基准"]
        p = dcf.prepare(cfg, sc)
        path = dcf.prepare(
            cfg,
            {
                **example(dcf)["scenarios"]["基准"],
                "growth": [
                    1080 / 1000 - 1,
                    1140 / 1080 - 1,
                    1200 / 1140 - 1,
                    1250 / 1200 - 1,
                    1300 / 1250 - 1,
                ],
            },
        )
        for method in ("perpetuity", "multiple"):
            self.assertAlmostEqual(dcf.value(cfg, p)[method], dcf.value(cfg, path)[method])
        self.assertEqual(len(dcf.alternatives(cfg)), 2)
        for bad in [
            {"growth": [1]},
            {"margin": [1]},
            {"cost_ratios": {"a": [0.5], "b": [0.3, 0.2]}},
            {"revenue_parts": {"a": [0]}},
        ]:
            with self.assertRaises(ValueError):
                dcf.prepare(cfg, sc | bad)

    def test_dates_and_limits(self):
        asof = date(2030, 3, 31)
        point = ["2030-03-30", 2]
        for values in [[point, point], [["2030-04-01", 1]], [["2030-03-31", 1]], [["2029-04-01", -1]]]:
            with self.assertRaises(ValueError):
                review.samples(values, asof)
        case = fragment("review-detail")["review"]["returns"][0]
        for key, bad in [("share_change", -1), ("years", 0), ("end", 0), ("dividends", -1), ("claims", None)]:
            with self.assertRaises(ValueError):
                review.return_inputs(case | {key: bad}, True)
        with self.assertRaises(ValueError):
            review.return_inputs(case, False)

    def test_holding_dates(self):
        case = full_example()["review"]["returns"][0]
        cases = {"基准": ("基准", 5)}
        match = holding_bridge.match_case
        self.assertEqual(match(case | {"years": 1096 / 365}, cases, 1, "EV/Sales")[1], 3)
        for bad in ({"dcf_period": 6}, {"dcf_scenario": "未知"}, {"years": 3.1}):
            with self.assertRaises(ValueError):
                match(case | bad, cases, 1, "EV/Sales")
        self.assertIsNone(match({}, cases, 1, "EV/Sales"))
        cfg = {"review": {"returns": [{"name": "x", "dcf_scenario": "基准", "dcf_period": 3}, {"name": "y", "years": 2.0}]}}
        holding_bridge.fill_years(cfg, 1.1)
        self.assertAlmostEqual(cfg["review"]["returns"][0]["years"], 3.1)
        self.assertEqual(cfg["review"]["returns"][1]["years"], 2.0)
        with self.assertRaises(ValueError):
            holding_bridge.fill_years({"review": {"returns": [{"dcf_period": 0}]}}, 1)
        with self.assertRaises(ValueError):
            match(case, cases, 1, "P/S")

    def test_scope(self):
        cfg = full_example()
        epv = cfg["review"]["epv"]
        with tempfile.TemporaryDirectory() as tmp:
            for module, changes in [
                (dcf, {"epv": epv | {"ebit": -10}}),
                (dcf, {"epv": epv | {"maintenance": 900}}),
                (dcf, {"discounts": [0, 1]}),
                (dcf, {"metric": "P/AFFO"}),
                (excess_return, {"epv": epv}),
                (reit, {"epv": epv}),
                (rnpv, {"metric": "P/E"}),
                (excess_return, {"metric": "EV/Sales"}),
            ]:
                with (
                    self.subTest(module=module.__name__, fields=list(changes)),
                    self.assertRaises(ValueError),
                ):
                    render(Path(tmp), module, example(module) | {"review": changes}, "bad")

    def test_sheets(self):
        with tempfile.TemporaryDirectory() as tmp:
            wb = load_workbook(render(Path(tmp), dcf, full_example(), "full"))
            self.assertTrue({"EPV", "安全边际", "投资回报", "历史估值", "压力测试"}.issubset(wb.sheetnames))
            for row in (5, 6, 7):
                self.assertIn("样本短", wb["历史估值"][f"A{row}"].value)
            self.assertEqual(wb["投资回报"]["A16"].data_type, "f")
            self.assertIn("SUM", wb["基准"]["B7"].value)
            self.assertIn("SUM", wb["基准"]["B8"].value)
            self.assertIn("B15", wb["安全边际"]["B5"].value)
            cfg = example(dcf)
            cfg["review"] = {
                "metric": "P/E",
                "base": 200,
                "basis": "TTM",
                "source": "示例",
                "peers": {"甲": 20},
            }
            wb = load_workbook(render(Path(tmp), dcf, cfg, "peers"))
            self.assertEqual(wb["历史估值"]["C5"].value, 0)
            self.assertNotIn("EPV", wb.sheetnames)
            self.assertIn("未提供输入", wb["安全边际"]["A22"].value)

    @unittest.skipUnless(shutil.which("soffice"), "未安装 soffice，跳过公式重算")
    def test_recalc(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp).resolve()
            cfg = full_example()
            render(folder, dcf, cfg, "full")
            fx = deepcopy(cfg)
            fx.update(fx=0.5, ads_ratio=4, price_currency="EUR", price=100)
            render(folder, dcf, fx, "adr")
            edge = deepcopy(cfg)
            edge["review"]["returns"][0]["claims"] = -6000
            edge["review"]["returns"][1]["dividends"] = 50
            edge["review"]["history"] = [["2020-12-31", 4]]
            sc = edge["scenarios"]["基准"]
            edge["scenarios"] = {
                "悲观": sc | {"exit_multiple": 9},
                "基准": sc,
                "乐观": sc | {"exit_multiple": 17},
            }
            render(folder, dcf, edge, "edge")
            edge["review"]["returns"][0]["end"] = 1300
            render(folder, dcf, edge, "mismatch")
            cash = deepcopy(cfg)
            cash["review"]["returns"][0]["claims"] = -8000  # 目标企业价值为负：两页都应为不适用
            render(folder, dcf, cash, "cash")
            for module, metric, base in [(excess_return, "P/TBV", 10000), (reit, "P/AFFO", 357)]:
                other = example(module)
                other["valuation_date"] = cfg["valuation_date"]
                other["review"] = {
                    "metric": metric,
                    "base": base,
                    "basis": "TTM",
                    "source": "示例",
                    "equity_rate": 0.10,
                    "returns": [
                        {
                            "name": "三年",
                            "end": base * 1.25,
                            "years": 3,
                            "multiple": 1.2 if module is excess_return else 14,
                            "share_change": -0.1,
                            "dividends": 6,
                        }
                    ],
                }
                render(folder, module, other, metric[2:])
            project = example(rnpv)
            del project["financing"]
            render(folder, rnpv, project, "project")
            out = folder / "recalculated"
            out.mkdir()
            subprocess.run(
                [
                    "soffice",
                    f"-env:UserInstallation={(folder / 'profile').as_uri()}",
                    "--headless",
                    "--convert-to",
                    "xlsx",
                    "--outdir",
                    str(out),
                    *map(str, folder.glob("*.xlsx")),
                ],
                check=True,
                capture_output=True,
                timeout=90,
            )
            books = {}
            for file in folder.glob("*.xlsx"):
                wb = books[file.stem] = load_workbook(out / file.name, data_only=True)
                errors = [
                    (s.title, c.coordinate, c.value)
                    for s in wb
                    for row in s
                    for c in row
                    if c.data_type == "e"
                ]
                self.assertEqual(errors, [], file.name)
            wb = books["full"]

            def check(tab, cell, expected, book=wb):
                self.assertAlmostEqual(book[tab][cell].value, expected, places=7, msg=f"{tab} {cell}")

            p = dcf.prepare(cfg, cfg["scenarios"]["基准"])
            v = dcf.value(cfg, p)
            tab = "回报一致性"
            for j, method in enumerate(("perpetuity", "multiple")):
                ev = v[method] * 100 + 200
                for period, col in enumerate("BCDEF", 1):
                    ev = ev * 1.09 - wb["基准"][col + "16"].value
                    if period == 3:
                        check(tab, f"B{9 + j}", ev)
                        check(tab, f"D{9 + j}", ev / 1200)
                        check(tab, f"G{9 + j}", ((ev - 150) / 110 + 3) / 1.1**3)
                        check(tab, f"H{9 + j}", 0)
                check(tab, f"B{18 + j}", ev)
                check(tab, f"H{18 + j}", 0)
            check(tab, "I7", ((50 * 1.1**3 - 3) * 110 + 150) / 1200)
            self.assertEqual(books["mismatch"][tab]["I9"].value, "口径不符")
            self.assertIsInstance(books["mismatch"][tab]["I7"].value, str)
            self.assertIn("未关联", wb[tab]["A23"].value)
            check("基准", "F13", 1300)
            check("基准", "F8", 0.21)
            check("汇总", "B15", v["perpetuity"])
            check("安全边际", "B11", v["perpetuity"] * 0.8)
            check("安全边际", "D11", 0.25)
            check("压力测试", "D7", v["perpetuity"])
            check("压力测试", "D15", v["perpetuity"])
            check("压力测试", "D23", v["multiple"])
            check("压力测试", "F29", v["perpetuity_tv_share"])
            epv = (170 / 0.09 - 200) / 100
            check("EPV", "B15", epv)
            check("EPV", "B17", 1 - epv / 50)
            check("安全边际", "B26", epv)
            check("投资回报", "B8", 5.2)
            check("历史估值", "E5", 0.5)
            check("历史估值", "E6", 0.625)
            check("历史估值", "F5", 50)
            check("历史估值", "D10", 48)
            price = (1200 * 4 - 150) / 110
            check(tab, "E11", ((price + 3) / 50) ** (1 / 3) - 1)
            check("投资回报", "A16", price)
            check("投资回报", "C16", ((price + 3) / 50) ** (1 / 3) - 1)
            check("投资回报", "D16", (price + 3) / 1.1**3)
            check("投资回报", "G18", (price + 3) / 50 - 1)
            check("投资回报", "F16", (47 * 110 + 150) / 1200)
            check("投资回报", "H16", (price + 3) / 1.1**3)
            check("投资回报", "I16", ((50 * 1.1**3 - 3) * 110 + 150) / 1200)
            check("投资回报", "H16", ((12500 * 1.2 / 180) + 6) / 1.1**3, books["TBV"])
            check("投资回报", "I16", ((60 * 1.1**3 - 6) * 180) / 12500, books["TBV"])
            check("投资回报", "E16", (((1200 * 5.2 - 150) / 110 + 3) / 50) ** (1 / 3) - 1)
            check("安全边际", "B6", v["multiple"], books["edge"])
            for cell in ("F16", "F25"):
                self.assertEqual(books["edge"]["投资回报"][cell].value, "不适用")
            self.assertAlmostEqual(books["edge"]["投资回报"]["I16"].value, books["edge"]["回报一致性"]["I7"].value, places=7)
            self.assertEqual(books["cash"]["投资回报"]["I16"].value, "不适用")
            self.assertEqual(books["cash"]["回报一致性"]["I7"].value, "不适用")
            self.assertEqual(books["edge"]["安全边际"]["B28"].value, "不适用")
            for row in (16, 25, 34, 43):
                self.assertEqual(wb["投资回报"][f"G{row}"].value, "一致")
            check("投资回报", "B8", 5.2, books["adr"])
            check("EPV", "B15", 2 * epv, books["adr"])
            check("投资回报", "B8", 1.2, books["TBV"])
            check("投资回报", "A16", 12500 * 1.2 / 180, books["TBV"])
            check("投资回报", "B8", 50 / 3.5, books["AFFO"])
            check("安全边际", "B5", reit.nav(example(reit), 0.07), books["AFFO"])
            self.assertEqual(books["project"]["安全边际"]["C6"].value, "不适用")


if __name__ == "__main__":
    unittest.main(verbosity=2)
