"""收租类公司（REITs 等）估值：净资产价值、P/AFFO、股利折现、反推，并输出带公式的 Excel。

用法: uv run --no-project --with openpyxl python reit.py 输入.json 输出.xlsx

可选 review 的参数及示例见 references/valuation-review.md。
输入示例（虚构公司；金额与股数单位要对应，如百万和百万股）:
{
  "name": "示例", "currency": "USD", "unit": "百万", "price": 50, "shares": 100,
  "basis": "pro_rata",
  "noi": 400, "noi_other_income": 20, "loans": 250, "other_assets": 0,
  "net_debt": 2000, "minority": 0,
  "forward": {"shares": 2, "proceeds": 98},
  "affo": 3.5, "peers": {"甲": [40, 3.0], "乙": [60, 4.0], "丙": [30, 2.2]},
  "dividend": 2.6, "cost_of_equity": 0.08, "growth_years": 5, "terminal_growth": 0.02,
  "scenarios": {"悲观": {"cap_rate": 0.075, "growth": 0.01},
                "基准": {"cap_rate": 0.07, "growth": 0.03},
                "乐观": {"cap_rate": 0.065, "growth": 0.04}},
  "investment": {"yield": 0.068, "debt_cost": 0.05, "equity_share": 0.65},
  "growth_drivers": {"rent": 420, "same_store": [0.01, 0.015], "yield": 0.068, "external": [200, 300],
                     "debt_cost": [0.055, 0.045], "equity_share": 0.65, "maturing_debt": 150, "old_rate": 0.03, "new_rate": [0.055, 0.045]}
}
basis             pro_rata（租金和债务都按应占比例，minority 必须为 0）或 consolidated（合并口径，要填 minority）
noi               年化现金净租金
noi_other_income  已包含在 noi 里的贷款利息等，会先扣掉；对应资产填在 loans
forward           可选，未交割的远期增发，股数和资金会同时计入
affo              每股；公司不公布 AFFO 时自行从 FFO 扣维护性资本开支等，并写明
multiple_metric   可选，同行不公布 AFFO 时用，如 {"name": "FFO", "value": 4.1}；peers 里也要填同一指标
shares            合并口径下，可换成普通股的合伙份额（OP units）计入股数，不放进 minority
dividend          每股，用分析当天最新宣布的年化股息
growth_drivers    可选，把每股 AFFO 一年增速拆成四项。两个数的列表依次是低、高情形，单个数表示两种情形相同；
                  rent 年租金，external 靠借债和增发的投资额（已扣留存利润和卖楼回款），maturing_debt 未来一年到期债务
investment        可选，检验外部扩张有没有利差；股权成本用 AFFO ÷ 股价
情景按悲观、基准、乐观的顺序填，中间那个用于敏感性；只有一个情景时就用它
"""
import json
import sys
from statistics import median


ASSUMPTION_HEADERS = {4: ["假设", "取值", "依据", "历史或同行参照"], 6: ["假设", "口径或判断", "本文取值", "依据", "另一种合理取法", "每股变化"]}


def assumption_header(rows):
    n = max(len(r) for r in rows)
    if n not in ASSUMPTION_HEADERS:
        raise ValueError("assumptions 每行应为 4 列或 6 列")
    return ASSUMPTION_HEADERS[n]


def check(c):
    if c["basis"] not in ("pro_rata", "consolidated"):
        raise ValueError("basis 应为 pro_rata 或 consolidated")
    if c["basis"] == "pro_rata" and c.get("minority", 0):
        raise ValueError("按应占比例计算时不再扣少数股东权益，minority 应为 0")
    if c["basis"] == "consolidated" and "minority" not in c:
        raise ValueError("合并口径必须填 minority（没有就填 0）")
    if c.get("noi_other_income", 0) and not c.get("loans"):
        raise ValueError("填了 noi_other_income，就要在 loans 填对应资产")
    if c["cost_of_equity"] <= c["terminal_growth"]:
        raise ValueError("股权成本必须大于永续增速")
    for n, s in c["scenarios"].items():
        if s["cap_rate"] <= 0:
            raise ValueError(f"{n}: cap_rate 必须大于 0")


def metric(c):
    m = c.get("multiple_metric")
    return (m["name"], m["value"]) if m else ("AFFO", c["affo"])


def nav(c, cap):
    f = c.get("forward", {"shares": 0, "proceeds": 0})
    ev = (c["noi"] - c.get("noi_other_income", 0)) / cap
    eq = ev + c.get("loans", 0) + c.get("other_assets", 0) - c["net_debt"] - c.get("minority", 0) + f["proceeds"]
    return eq / (c["shares"] + f["shares"])


DRIVERS = ("rent", "same_store", "yield", "external", "debt_cost", "equity_share", "maturing_debt", "old_rate", "new_rate")
PARTS = ("现有物业涨租", "留存利润再投资", "外部融资扩张", "到期债务重借")


def drivers(c):
    """返回低、高两种情形的输入。"""
    d = c["growth_drivers"]
    miss = [k for k in DRIVERS if k not in d]
    if miss:
        raise ValueError(f"growth_drivers 缺少 {miss}")
    if any(isinstance(d[k], list) and len(d[k]) != 2 for k in DRIVERS):
        raise ValueError("growth_drivers 的列表应为 [低, 高] 两项")
    return [{k: d[k][i] if isinstance(d[k], list) else d[k] for k in DRIVERS} for i in (0, 1)]


def growth_parts(c, d):
    spread = d["yield"] - d["equity_share"] * c["affo"] / c["price"] - (1 - d["equity_share"]) * d["debt_cost"]
    n = c["shares"] * c["affo"]
    return [d["rent"] * d["same_store"] / n, (c["affo"] - c["dividend"]) * c["shares"] * d["yield"] / n,
            d["external"] * spread / n, -d["maturing_debt"] * (d["new_rate"] - d["old_rate"]) / n]


def write_drivers(c, wb, b, i, h):
    from openpyxl.styles import Font
    t = wb.create_sheet("每股增长拆解")
    t["A1"], t["A1"].font = "每股 AFFO 一年增速的四个来源", Font(bold=True, size=14)
    t["A2"] = "蓝字是输入，可以直接改。方向性估算，不是盈利预测。"
    for r in (4, 15):
        for j, k in enumerate(["项目", "低", "高"], 1):
            x = t.cell(r, j, k)
            x.font, x.fill = b, h
    names = ("年租金", "同店租金增速", "新投资初始回报率", "外部融资投资额", "借债利率", "股权占比", "未来一年到期债务", "到期债务旧利率", "重借新利率")
    for j, d in enumerate(drivers(c)):
        q = "BC"[j]
        for r, (k, n) in enumerate(zip(DRIVERS, names), 5):
            t[f"A{r}"], t[f"{q}{r}"], t[f"{q}{r}"].font = n, d[k], i
            t[f"{q}{r}"].number_format = "#,##0.0" if k in ("rent", "external", "maturing_debt") else "0.00%"
        n = "/估值!$B$5/估值!$B$14"
        t[f"{q}16"] = f"={q}5*{q}6{n}"
        t[f"{q}17"] = f"=(估值!$B$14-估值!$B$15)*{q}7/估值!$B$14"
        t[f"{q}18"] = f"={q}8*({q}7-{q}10*估值!$B$14/估值!$B$4-(1-{q}10)*{q}9){n}"
        t[f"{q}19"] = f"=-{q}11*({q}13-{q}12){n}"
        t[f"{q}20"], t[f"{q}20"].font = f"=SUM({q}16:{q}19)", b
        for r in range(16, 21):
            t[f"{q}{r}"].number_format = "0.0%"
        t.column_dimensions[q].width = 16
    for r, k in enumerate(PARTS + ("合计",), 16):
        t[f"A{r}"] = k
    t.column_dimensions["A"].width = 30


def ddm(c, g, r=None):
    r, gt, d, v = r or c["cost_of_equity"], c["terminal_growth"], c["dividend"], 0
    n = c.get("growth_years", 5)
    for t in range(1, n + 1):
        d *= 1 + g
        v += d / (1 + r) ** t
    return v + d * (1 + gt) / (r - gt) / (1 + r) ** n


def solve(f, target, lo, hi):
    if (f(lo) - target) * (f(hi) - target) > 0:
        return None
    up = f(hi) > f(lo)
    for _ in range(100):
        m = (lo + hi) / 2
        lo, hi = (lo, m) if (f(m) > target) == up else (m, hi)
    return m


def write_xlsx(c, path, notes):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    b, i, h = Font(bold=True), Font(color="0000FF"), PatternFill("solid", fgColor="EAF1FB")
    wb = Workbook()
    w = wb.active
    w.title = "估值"
    w["A1"], w["A1"].font = f"{c['name']}（{c['currency']}，金额单位：{c['unit']}）", Font(bold=True, size=14)
    w["A2"] = "蓝字是输入，可以直接改，结果随公式更新。"
    f = c.get("forward", {"shares": 0, "proceeds": 0})
    rows = [("现价", c["price"]), ("股数", c["shares"]), ("远期增发股数", f["shares"]), ("远期增发资金", f["proceeds"]),
            ("年化净租金", c["noi"]), ("其中贷款利息等", c.get("noi_other_income", 0)), ("贷款等资产", c.get("loans", 0)),
            ("其他资产", c.get("other_assets", 0)), ("净债务", c["net_debt"]), ("少数股东权益", c.get("minority", 0)),
            ("每股 AFFO", c["affo"]), ("每股股息", c["dividend"]), ("股权成本", c["cost_of_equity"]), ("永续增速", c["terminal_growth"])]
    for r, (k, v) in enumerate(rows, 4):
        w[f"A{r}"], w[f"B{r}"], w[f"B{r}"].font = k, v, i
    w["B16"].number_format = w["B17"].number_format = "0.0%"
    for j, k in enumerate(["情景", "资本化率", "股息增速", "净资产价值每股", "股利折现每股"], 1):
        x = w.cell(20, j, k)
        x.font, x.fill = b, h
    n, r = c.get("growth_years", 5), 20
    for name, s in c["scenarios"].items():
        r += 1
        w[f"A{r}"], w[f"B{r}"], w[f"C{r}"] = name, s["cap_rate"], s["growth"]
        w[f"B{r}"].font = w[f"C{r}"].font = i
        w[f"D{r}"] = f"=(($B$8-$B$9)/B{r}+$B$10+$B$11-$B$12-$B$13+$B$7)/($B$5+$B$6)"
        w[f"E{r}"] = "=" + "+".join(f"$B$15*(1+C{r})^{t}/(1+$B$16)^{t}" for t in range(1, n + 1)) + f"+$B$15*(1+C{r})^{n}*(1+$B$17)/($B$16-$B$17)/(1+$B$16)^{n}"
        w[f"B{r}"].number_format = w[f"C{r}"].number_format = "0.00%"
        w[f"D{r}"].number_format = w[f"E{r}"].number_format = "0.00"
    r += 2
    for j, k in enumerate(["同行", "股价", f"每股 {metric(c)[0]}", "倍数"], 1):
        x = w.cell(r, j, k)
        x.font, x.fill = b, h
    p0 = r + 1
    for k, (p, a) in c.get("peers", {}).items():
        r += 1
        w[f"A{r}"], w[f"B{r}"], w[f"C{r}"], w[f"D{r}"] = k, p, a, f"=B{r}/C{r}"
        w[f"B{r}"].font = w[f"C{r}"].font = i
        w[f"D{r}"].number_format = "0.0"
    if r >= p0:
        w[f"A{r+1}"], w[f"D{r+1}"] = "中位数", f"=MEDIAN(D{p0}:D{r})"
        w[f"A{r+2}"], w[f"D{r+2}"] = "同行倍数对应每股价值", f"=D{r+1}*" + (str(metric(c)[1]) if "multiple_metric" in c else "B14")
        w[f"D{r+1}"].number_format, w[f"D{r+2}"].number_format = "0.0", "0.00"
        r += 2
    r += 2
    w[f"A{r}"], w[f"A{r}"].font = "以下由脚本算出，改输入后要重跑", b
    for x in notes:
        r += 1
        w[f"A{r}"] = x
    if c.get("assumptions"):
        r += 1
        for row in [assumption_header(c["assumptions"])] + c["assumptions"]:
            r += 1
            for j, x in enumerate(row, 1):
                w.cell(r, j, x)
    w.column_dimensions["A"].width = 30
    for k in "BCDE":
        w.column_dimensions[k].width = 18
    if c.get("growth_drivers"):
        write_drivers(c, wb, b, i, h)
    if __package__:
        from .valuation_review import add_review
    else:
        from valuation_review import add_review
    center = 21 + len(c["scenarios"]) // 2
    add_review(wb, c, "reit", "估值!B4", [("每股净资产", f"估值!D{center}"),
               ("股利折现", f"估值!E{center}")], "估值!B5+估值!B6")
    k = wb.create_sheet("输入")
    k["A1"] = "生成本文件用的输入。要改假设重跑脚本，把第 3 行起的内容存成 .json。直接改其他工作表的蓝字不会更新这里。"
    for line in json.dumps(c, ensure_ascii=False, indent=2).splitlines():
        k.cell(k.max_row + (2 if k.max_row == 1 else 1), 1, line)
    k.column_dimensions["A"].width = 100
    wb.save(path)


def main(src, dst):
    with open(src, encoding="utf-8") as file:
        c = json.load(file)
    check(c)
    P, notes = c["price"], []
    for n, s in c["scenarios"].items():
        print(f"{n}: 净资产价值 {nav(c, s['cap_rate']):.2f}｜股利折现 {ddm(c, s['growth']):.2f}｜现价 {P}")
    if c.get("peers"):
        m, (k, x) = median(p / a for p, a in c["peers"].values()), metric(c)
        notes.append(f"P/{k}：本公司 {P / x:.1f} 倍，同行中位数 {m:.1f} 倍，对应每股 {m * x:.2f}")
        if len(c["peers"]) < 3:
            notes.append("注意：同行少于 3 家，倍数只作参考")
    pay = c["dividend"] / c["affo"]
    notes.append(f"股息率 {c['dividend'] / P:.1%}，派息率 {pay:.0%}")
    x, y = solve(lambda k: nav(c, k), P, .02, .3), solve(lambda g: ddm(c, g), P, -.3, .3)
    notes.append(f"现价隐含：资本化率 {'无解' if x is None else f'{x:.2%}'}，前 {c.get('growth_years', 5)} 年股息增速 {'无解' if y is None else f'{y:.1%}'}")
    mid = list(c["scenarios"].values())[len(c["scenarios"]) // 2]
    k, g = mid["cap_rate"], mid["growth"]
    notes.append(f"基准资本化率 ±0.5 个百分点：{nav(c, k + .005):.2f} / {nav(c, k - .005):.2f}")
    notes.append(f"股权成本 ±0.5 个百分点：{ddm(c, g, c['cost_of_equity'] + .005):.2f} / {ddm(c, g, c['cost_of_equity'] - .005):.2f}")
    v = c.get("investment")
    if v:
        cost = v["equity_share"] * c["affo"] / P + (1 - v["equity_share"]) * v["debt_cost"]
        notes.append(f"扩张利差：初始回报 {v['yield']:.1%} − 综合融资成本 {cost:.1%} = {(v['yield'] - cost) * 100:+.1f} 个百分点")
        if v["yield"] - cost < .005:
            notes.append("注意：利差不足 0.5 个百分点，扩张几乎不增加每股价值，股息增速不应主要靠新投资")
    if c.get("growth_drivers"):
        lo, hi = (growth_parts(c, d) for d in drivers(c))
        for k, x, z in zip(PARTS, lo, hi):
            a, b = f"{x:+.1%}", f"{z:+.1%}"
            notes.append(f"{k}：{a}" + ("" if a == b else f" 至 {b}"))
        s, e = sum(lo), sum(hi)
        if s > e:
            raise ValueError("growth_drivers 的低情形合计高于高情形，检查 [低, 高] 顺序")
        notes.append(f"每股增速合计：{s:+.1%} 至 {e:+.1%}（未计新增坏账、费用、汇率）")
        if not s - .0005 <= g <= e + .0005:
            notes.append(f"注意：基准股息增速 {g:.1%} 不在这个区间内，要写明靠什么实现")
    if pay > 1:
        notes.append("注意：派息超过 AFFO，股息不能靠现金利润维持")
    print("\n".join(notes))
    write_xlsx(c, dst, notes)
    print("已写入", dst)


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2])
