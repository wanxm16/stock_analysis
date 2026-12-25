"""通用超额收益模型：银行、保险、券商等以负债为经营工具的公司。

每股价值 = [期初权益 + Σ 期初权益 ×（回报率 − 股权成本）的现值 + 末年后价值] ÷ 股数
末年后两种算法：永续法（超额收益按永续增速一直增长）；消退法（每年只保留一部分）。

用法: uv run --no-project --with openpyxl python excess_return.py 输入.json 输出.xlsx

可选 review 的参数及示例见 references/valuation-review.md。
输入示例（虚构公司；股数单位与金额单位对应，如金额用百万、股数也用百万）:
{
  "name": "示例银行", "currency": "USD", "unit": "百万", "price": 60,
  "equity": 10000, "shares": 200, "equity_label": "有形普通股权益",
  "cost_of_equity": 0.10, "book_growth": 0.04, "terminal_growth": 0.03, "persistence": 0.6,
  "first_year": 2031,
  "scenarios": {"基准": {"roe": [0.14, 0.14, 0.13, 0.13, 0.13]}},
  "assumptions": [["成熟期回报率", "13%", "公司目标", "十年平均 12%"]]
}
equity       期初普通股权益。用有形权益时，回报率也要用有形口径（ROTCE）
roe          逐年回报率 = 归属普通股净利润 ÷ 期初权益（与 equity 同口径）
persistence  消退法里超额收益每年保留的比例，0 到 1
fx           可选，1 单位财报币种 = 多少股价币种；股价与财报币种不同时必填（同时写 price_currency）
ads_ratio    可选，每份 ADR 代表的普通股数，默认 1
情景里可以覆盖 cost_of_equity、book_growth、terminal_growth、persistence
情景按悲观、基准、乐观的顺序填，中间那个用于敏感性；只有一个情景时就用它
book_growth 是外生常数，与回报率和分红率脱钩，属于简化；账面增速高于回报率时脚本会提示要增发或少分红
"""
import json
import sys

PARAMS = ("cost_of_equity", "book_growth", "terminal_growth", "persistence")
METHODS = (("perpetuity", "永续法"), ("fade", "消退法"))


ASSUMPTION_HEADERS = {4: ["假设", "取值", "依据", "历史或同行参照"], 6: ["假设", "口径或判断", "本文取值", "依据", "另一种合理取法", "每股变化"]}


def assumption_header(rows):
    n = max(len(r) for r in rows)
    if n not in ASSUMPTION_HEADERS:
        raise ValueError("assumptions 每行应为 4 列或 6 列")
    return ASSUMPTION_HEADERS[n]


def prepare(cfg, sc):
    p = {k: sc.get(k, cfg.get(k)) for k in PARAMS}
    missing = [k for k, v in p.items() if v is None]
    if missing or not sc.get("roe"):
        raise ValueError(f"缺少 {missing or 'roe'}")
    p["roe"] = list(sc["roe"])
    if p["cost_of_equity"] <= p["terminal_growth"]:
        raise ValueError("股权成本必须大于永续增速")
    if not 0 <= p["persistence"] < 1:
        raise ValueError("persistence 应在 0 到 1 之间（不含 1）")
    return p


def unit_shares(cfg):
    """把普通股数折算成“报价单位”数，使结果直接以股价币种、每股或每份 ADR 表示。"""
    if cfg.get("price_currency", cfg["currency"]) != cfg["currency"] and "fx" not in cfg:
        raise ValueError("股价币种与财报币种不同，必须填 fx")
    fx, ratio = cfg.get("fx", 1), cfg.get("ads_ratio", 1)
    if fx <= 0 or ratio <= 0:
        raise ValueError("fx 和 ads_ratio 必须大于 0")
    return cfg["shares"] / fx / ratio


def value(cfg, p):
    k, book, pv = p["cost_of_equity"], cfg["equity"], 0.0
    for t, r in enumerate(p["roe"], 1):
        pv += book * (r - k) / (1 + k) ** t
        book *= 1 + p["book_growth"]
    nxt, disc, w = book * (p["roe"][-1] - k), (1 + k) ** len(p["roe"]), p["persistence"]
    tail = {"perpetuity": nxt / (k - p["terminal_growth"]) / disc, "fade": nxt * w / (1 + k - w) / disc}
    return {m: (cfg["equity"] + pv + x) / unit_shares(cfg) for m, x in tail.items()}


def implied_roe(cfg, p, method):
    """每年都用同一回报率时，要多高才等于现价。价值对回报率是线性的，直接解。"""
    f = lambda r: value(cfg, {**p, "roe": [r] * len(p["roe"])})[method]
    a, b = f(0.0), f(1.0)
    return (cfg["price"] - a) / (b - a)


def sensitivity(cfg, p):
    base, rows = value(cfg, p), []
    for label, change in (("股权成本 −1 个百分点", {"cost_of_equity": p["cost_of_equity"] - .01}),
                          ("每年回报率 +1 个百分点", {"roe": [x + .01 for x in p["roe"]]}),
                          ("预测期账面增速 +1 个百分点", {"book_growth": p["book_growth"] + .01}),
                          ("永续增速 +0.5 个百分点", {"terminal_growth": p["terminal_growth"] + .005}),
                          ("保留比例 +10 个百分点", {"persistence": p["persistence"] + .1})):
        q = {**p, **change}
        if q["cost_of_equity"] <= q["terminal_growth"] or q["persistence"] >= 1:
            continue
        v = value(cfg, q)
        rows.append((label, *(v[m] - base[m] for m, _ in METHODS)))
    return sorted(rows, key=lambda r: -max(abs(r[1]), abs(r[2])))


def warnings(name, p, v):
    w = []
    if v["fade"] <= 0 or abs(v["perpetuity"] / v["fade"] - 1) > .3:
        w.append("两种末年算法相差超过 30%")
    if len(p["roe"]) > 1 and abs(p["roe"][-1] - p["roe"][-2]) > .005:
        w.append("末年回报率还没稳定，考虑延长预测期")
    if p["book_growth"] > max(min(p["roe"]), 0):
        w.append("有年份的账面增速高于回报率，意味着要增发或少分红")
    return [f"{name}: {x}" for x in w]


def write_xlsx(cfg, results, path):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter as L
    wb, bold, blue, head = Workbook(), Font(bold=True), Font(color="0000FF"), PatternFill("solid", fgColor="EAF1FB")
    ws = wb.active
    ws.title = "汇总"
    label = cfg.get("equity_label", "普通股权益")
    ws["A1"], ws["A2"] = f"{cfg['name']} 超额收益模型（{cfg['currency']}，金额单位：{cfg['unit']}）", "蓝字是输入，可以直接改，情景结果会随公式更新。"
    ws["A1"].font = Font(bold=True, size=14)
    for r, (k, v, f) in enumerate((("现价", cfg["price"], "0.00"), (label, cfg["equity"], "#,##0.0"), ("股数（已按汇率和 ADR 比例折算）" if "fx" in cfg or "ads_ratio" in cfg else "股数", unit_shares(cfg), "#,##0.0")), 4):
        ws[f"A{r}"], ws[f"B{r}"] = k, v
        ws[f"B{r}"].number_format, ws[f"B{r}"].font = f, blue
    for j, h in enumerate(("情景", "永续法每股", "消退法每股", "永续法对现价", "消退法对现价", "平均回报率"), 1):
        c = ws.cell(9, j, h)
        c.font, c.fill = bold, head
    for i, (name, p, _) in enumerate(results):
        s = wb.create_sheet(name[:31])
        for r, (k, key) in enumerate((("股权成本", "cost_of_equity"), ("预测期账面增速", "book_growth"), ("永续增速", "terminal_growth"), ("超额收益每年保留比例", "persistence")), 1):
            s[f"A{r}"], s[f"B{r}"] = k, p[key]
            s[f"B{r}"].number_format, s[f"B{r}"].font = "0.0%", blue
        for r, k in enumerate(("年份", "回报率", "期初" + label, "超额收益", "现值"), 6):
            s[f"A{r}"] = k
        for t, x in enumerate(p["roe"], 1):
            c = L(t + 1)
            s[f"{c}6"], s[f"{c}7"] = cfg.get("first_year", 1) + t - 1, x
            s[f"{c}7"].font, s[f"{c}7"].number_format = blue, "0.0%"
            s[f"{c}8"] = "=汇总!$B$5" if t == 1 else f"={L(t)}8*(1+$B$2)"
            s[f"{c}9"], s[f"{c}10"] = f"={c}8*({c}7-$B$1)", f"={c}9/(1+$B$1)^{t}"
            for r in (8, 9, 10):
                s[f"{c}{r}"].number_format = "#,##0.0"
        e, n = L(len(p["roe"]) + 1), len(p["roe"])
        for r, (k, f) in enumerate((("末年后首年超额收益", f"={e}8*(1+B2)*({e}7-B1)"),
                                    ("末年后现值：永续法", f"=B12/(B1-B3)/(1+B1)^{n}"),
                                    ("末年后现值：消退法", f"=B12*B4/(1+B1-B4)/(1+B1)^{n}"),
                                    ("每股价值：永续法", f"=(汇总!B5+SUM(B10:{e}10)+B13)/汇总!B6"),
                                    ("每股价值：消退法", f"=(汇总!B5+SUM(B10:{e}10)+B14)/汇总!B6")), 12):
            s[f"A{r}"], s[f"B{r}"] = k, f
            s[f"B{r}"].number_format = "#,##0.00"
        s.column_dimensions["A"].width = 26
        for j in range(2, n + 2):
            s.column_dimensions[L(j)].width = 12
        r, q = 10 + i, f"'{s.title}'!"
        ws[f"A{r}"] = name
        for c, f, fmt in (("B", f"={q}B15", "0.00"), ("C", f"={q}B16", "0.00"), ("D", f"=B{r}/$B$4-1", "0%"), ("E", f"=C{r}/$B$4-1", "0%"), ("F", f"=AVERAGE({q}B7:{e}7)", "0.0%")):
            ws[f"{c}{r}"], ws[f"{c}{r}"].number_format = f, fmt
    r = 12 + len(results)
    mid = results[len(results) // 2]
    rows = [("以下由脚本算出，改输入后要重跑脚本才会更新", "", ""), (f"现价隐含的长期回报率（{mid[0]}参数）", *(round(implied_roe(cfg, mid[1], m), 4) for m, _ in METHODS)),
            (f"单项影响（{mid[0]}，每股）", "永续法", "消退法"), *sensitivity(cfg, mid[1])]
    for j, row in enumerate(rows):
        for c, x in zip("ABC", row):
            ws[f"{c}{r}"] = x
            if c != "A":
                ws[f"{c}{r}"].number_format = "0.0%" if j == 1 else "+0.00;-0.00;0.00"
        r += 1
    if cfg.get("assumptions"):
        r += 1
        for row in [assumption_header(cfg["assumptions"])] + cfg["assumptions"]:
            for j, x in enumerate(row, 1):
                ws.cell(r, j, x)
            r += 1
    ws.column_dimensions["A"].width = 36
    for c in "BCDEF":
        ws.column_dimensions[c].width = 18
    if __package__:
        from .valuation_review import add_review
    else:
        from valuation_review import add_review
    center = 10 + len(results) // 2
    add_review(wb, cfg, "financials", "汇总!B4", [("超额收益永续法", f"汇总!B{center}"),
               ("超额收益消退法", f"汇总!C{center}")], "汇总!B6")
    k = wb.create_sheet("输入")
    k["A1"] = "生成本文件用的输入。要改假设重跑脚本，把第 3 行起的内容存成 .json。直接改其他工作表的蓝字不会更新这里。"
    for line in json.dumps(cfg, ensure_ascii=False, indent=2).splitlines():
        k.cell(k.max_row + (2 if k.max_row == 1 else 1), 1, line)
    k.column_dimensions["A"].width = 100
    wb.save(path)


def main(src, dst):
    with open(src, encoding="utf-8") as file:
        cfg = json.load(file)
    results = []
    for name, sc in cfg["scenarios"].items():
        p = prepare(cfg, sc)
        results.append((name, p, value(cfg, p)))
    for name, p, v in results:
        print(f"{name}: 永续法 {v['perpetuity']:.2f}｜消退法 {v['fade']:.2f}｜现价 {cfg['price']}｜现价隐含长期回报率 "
              + " / ".join(f"{implied_roe(cfg, p, m):.1%}" for m, _ in METHODS))
    mid = results[len(results) // 2]
    print(f"单项影响（{mid[0]}，永续法 / 消退法）")
    for label, a, b in sensitivity(cfg, mid[1]):
        print(f"  {label}: {a:+.2f} / {b:+.2f}")
    for name, p, v in results:
        for w in warnings(name, p, v):
            print("注意 " + w)
    for k, x in (("cost_of_equity", "股权成本"), ("terminal_growth", "永续增速")):
        if len({p[k] for _, p, _ in results}) > 1:
            print(f"注意 {x}在各情景间不同，风险可能算了两次；默认只让回报率变，{x}放进敏感性表")
    write_xlsx(cfg, results, dst)
    print("已写入", dst)


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2])
