"""尚无收入公司的风险调整后现值（rNPV）：多产品、现金可用时间、增发、可转债、反推，并输出带公式的 Excel。

用法: uv run --no-project --with openpyxl python rnpv.py 输入.json 输出.xlsx

可选 review 的参数及示例见 references/valuation-review.md。
输入示例（虚构公司；金额与股数单位要对应，如百万和百万股）:
{
  "name": "示例药业", "currency": "USD", "unit": "百万", "price": 20,
  "first_year": 2031, "shares": 100, "cash": 500, "debt": 0,
  "convertible": {"principal": 200, "conversion_price": 40},
  "discount_rate": 0.11, "tax": 0.2,
  "costs": [200, 220, 150],
  "programs": [{"name": "甲药", "pos": 0.55, "launch_year": 2034, "peak": 2000,
                "ramp": [0.05, 0.2, 0.4, 0.6, 0.8, 1.0], "margin": [-0.8, -0.1, 0.2, 0.35],
                "royalty": 0.05, "loe_year": 2045, "erosion": 0.4, "tail_years": 5}],
  "financing": {"amount": 300, "price": 20},
  "failure_costs": [200, 50]
}
first_year     首个预测年，从年初算起；每年现金流按年中折现
costs          逐年研发和上市准备支出，不乘成功率；上市后的费用放在 margin 里
ramp / margin  从上市年起逐年填，之后沿用最后一个值；margin 为扣销售、生产、持续研发后的营业利润率，不含 royalty
loe_year       专利到期首年；从这年起销售每年变为上一年的 erosion 倍，持续 tail_years 年
margin_after_loe  可选，专利到期后的利润率，默认沿用 margin 最后一个值
milestones     可选，写在产品里，如 {"2034": 100, "2037": 200}：授权方里程碑，只在成功时支付，会乘成功率；不计税盾
shares         要包含可转换优先股按转股计入的股数；资产负债表日之后的融资，资金和股数一起计入
financing      可选，按给定价格增发；convertible 在每股价值低于转股价时当债务，高于时按转股
failure_costs  可选，全部失败时还要花的钱，用来估计失败后每股剩多少
cash 和 debt 用最近资产负债表；first_year 之前还要花的钱，先从 cash 里扣掉并写明
"""
import json
import sys


ASSUMPTION_HEADERS = {4: ["假设", "取值", "依据", "历史或同行参照"], 6: ["假设", "口径或判断", "本文取值", "依据", "另一种合理取法", "每股变化"]}


def assumption_header(rows):
    n = max(len(r) for r in rows)
    if n not in ASSUMPTION_HEADERS:
        raise ValueError("assumptions 每行应为 4 列或 6 列")
    return ASSUMPTION_HEADERS[n]


def at(xs, i):
    return xs[min(i, len(xs) - 1)]


def path(p):
    """返回 [(年份, 销售, 税前现金流)]。"""
    out, sales = [], 0.0
    if p["loe_year"] <= p["launch_year"]:
        raise ValueError(f"{p['name']}: loe_year 应晚于 launch_year")
    for y in range(p["launch_year"], p["loe_year"] + p.get("tail_years", 5)):
        k = y - p["launch_year"]
        late = y >= p["loe_year"]
        sales = sales * p["erosion"] if late else p["peak"] * at(p["ramp"], k)
        m = p.get("margin_after_loe", p["margin"][-1]) if late else at(p["margin"], k)
        out.append((y, sales, sales * (m - p.get("royalty", 0))))
    return out


def program_pv(c, p):
    r, t = c["discount_rate"], c["tax"]
    # 亏损年度不计税盾
    pv = lambda y: (1 + r) ** (y - c["first_year"] + .5)
    return sum((x - max(x, 0) * t) / pv(y) for y, _, x in path(p)) - sum(x / pv(int(y)) for y, x in p.get("milestones", {}).items())


def costs_pv(c, xs):
    return sum(x / (1 + c["discount_rate"]) ** (i + .5) for i, x in enumerate(xs))


def per_share(c, equity, finance=False):
    """equity 为扣可转债之前的股权价值。"""
    sh, f, v = c["shares"], c.get("financing"), c.get("convertible")
    if finance and f:
        equity, sh = equity + f["amount"], sh + f["amount"] / f["price"]
    if not v:
        return equity / sh
    x = (equity - v["principal"]) / sh
    return x if x < v["conversion_price"] else equity / (sh + v["principal"] / v["conversion_price"])


def equity(c, scale=1.0, pos=None):
    """scale 和 pos 只作用于第一个产品。"""
    e = c["cash"] - c.get("debt", 0) - costs_pv(c, c["costs"])
    for i, p in enumerate(c["programs"]):
        q = {**p, "peak": p["peak"] * scale} if i == 0 else p
        e += (pos if i == 0 and pos is not None else p["pos"]) * program_pv(c, q)
    return e


def solve(f, target, lo, hi):
    if (f(lo) - target) * (f(hi) - target) > 0:
        return None
    for _ in range(100):
        m = (lo + hi) / 2
        lo, hi = (lo, m) if f(m) > target else (m, hi)
    return m


def runway(c):
    """按 costs 估算现金能撑几年；撑过全部预测支出时返回 None。"""
    left = c["cash"]
    for i, x in enumerate(c["costs"]):
        if left < x:
            return i + left / x
        left -= x
    return None


def check(c):
    for p in c["programs"]:
        if not 0 <= p["pos"] <= 1:
            raise ValueError(f"{p['name']}: pos 应在 0 到 1 之间")
        if p["launch_year"] < c["first_year"]:
            raise ValueError(f"{p['name']}: launch_year 早于 first_year")
        if any(int(y) < c["first_year"] for y in p.get("milestones", {})):
            raise ValueError(f"{p['name']}: milestones 年份早于 first_year")
        if not 0 <= p["erosion"] <= 1:
            raise ValueError(f"{p['name']}: erosion 应在 0 到 1 之间")


def write_xlsx(c, path_, notes, table):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter as L
    b, inp, h = Font(bold=True), Font(color="0000FF"), PatternFill("solid", fgColor="EAF1FB")
    wb = Workbook()
    w = wb.active
    w.title = "汇总"
    w["A1"], w["A1"].font = f"{c['name']} 风险调整后现值（{c['currency']}，金额单位：{c['unit']}）", Font(bold=True, size=14)
    w["A2"] = "蓝字是输入，可以直接改；产品表和每股价值随公式更新。"
    v, f = c.get("convertible", {}), c.get("financing", {})
    rows = [("现价", c["price"]), ("股数", c["shares"]), ("现金", c["cash"]), ("债务（不含可转债）", c.get("debt", 0)),
            ("可转债本金", v.get("principal", 0)), ("转股价", v.get("conversion_price", 1e9)), ("折现率", c["discount_rate"]), ("税率", c["tax"]),
            ("增发金额", f.get("amount", 0)), ("增发价", f.get("price", c["price"]))]
    for r, (k, x) in enumerate(rows, 4):
        w[f"A{r}"], w[f"B{r}"], w[f"B{r}"].font = k, x, inp
    w["B10"].number_format = w["B11"].number_format = "0.0%"
    s = wb.create_sheet("支出")
    s.append(["年份"] + [c["first_year"] + i for i in range(len(c["costs"]))])
    s.append(["研发和上市准备支出"] + c["costs"])
    s.append(["现值"] + [f"={L(i+2)}2/(1+汇总!$B$10)^({i}+0.5)" for i in range(len(c["costs"]))])
    s.column_dimensions["A"].width = 22
    for j in range(2, len(c["costs"]) + 2):
        s.column_dimensions[L(j)].width = 12
    w["A15"], w["B15"], w["C15"], w["D15"] = "产品", "成功后现值", "成功率", "风险调整后"
    r = 15
    for i, p in enumerate(c["programs"]):
        t = wb.create_sheet(f"产品{i+1}")
        for j, (k, x) in enumerate([(p["name"], None), ("销售峰值", p["peak"]), ("授权费率", p.get("royalty", 0)), ("到期后每年剩余比例", p["erosion"])], 1):
            t[f"A{j}"], t[f"B{j}"], t[f"B{j}"].font = k, x, inp
        for j, k in enumerate(["年份", "占峰值比例", "利润率", "销售", "税后现金流", "现值"], 6):
            t[f"A{j}"], t[f"A{j}"].font = k, b
        ys = path(p)
        for j, (y, _, _) in enumerate(ys):
            q, k, late = L(j + 2), y - p["launch_year"], y >= p["loe_year"]
            t[f"{q}6"] = y
            t[f"{q}7"] = f"={L(j+1)}7*$B$4" if late else at(p["ramp"], k)
            t[f"{q}8"] = p.get("margin_after_loe", p["margin"][-1]) if late else at(p["margin"], k)
            t[f"{q}8"].font = inp
            if not late:
                t[f"{q}7"].font = inp
            t[f"{q}9"] = f"=$B$2*{q}7"
            t[f"{q}10"] = f"={q}9*({q}8-$B$3)-MAX({q}9*({q}8-$B$3),0)*汇总!$B$11"
            t[f"{q}11"] = f"={q}10/(1+汇总!$B$10)^({q}6-{c['first_year']}+0.5)"
            for z, fmt in ((7, "0%"), (8, "0%"), (9, "#,##0"), (10, "#,##0"), (11, "#,##0")):
                t[f"{q}{z}"].number_format = fmt
        t.column_dimensions["A"].width = 22
        for j in range(2, len(path(p)) + 2):
            t.column_dimensions[L(j)].width = 12
        ms = sorted(p.get("milestones", {}).items())
        if ms:
            for z, k in ((13, "里程碑年份"), (14, "里程碑付款"), (15, "现值")):
                t[f"A{z}"], t[f"A{z}"].font = k, b
            for j, (y, x) in enumerate(ms):
                q = L(j + 2)
                t[f"{q}13"], t[f"{q}14"], t[f"{q}14"].font = int(y), x, inp
                t[f"{q}15"] = f"={q}14/(1+汇总!$B$10)^({q}13-{c['first_year']}+0.5)"
        less = f"-SUM(产品{i+1}!B15:{L(len(ms)+1)}15)" if ms else ""
        r += 1
        w[f"A{r}"], w[f"B{r}"], w[f"C{r}"], w[f"D{r}"] = p["name"], f"=SUM(产品{i+1}!B11:{L(len(ys)+1)}11){less}", p["pos"], f"=B{r}*C{r}"
        w[f"C{r}"].font, w[f"C{r}"].number_format = inp, "0%"
        w[f"B{r}"].number_format = w[f"D{r}"].number_format = "#,##0"
    n = r + 1
    w[f"A{n}"], w[f"D{n}"] = "减：支出现值", f"=-SUM(支出!B3:{L(len(c['costs'])+1)}3)"
    w[f"A{n+1}"], w[f"D{n+1}"] = "现金减债务", "=B6-B7"
    w[f"A{n+2}"], w[f"D{n+2}"] = "股权价值（扣可转债前）", f"=SUM(D16:D{n+1})"
    e = f"D{n+2}"
    w[f"A{n+3}"], w[f"D{n+3}"] = "每股价值（不增发）", f"=IF(({e}-B8)/B5<B9,({e}-B8)/B5,{e}/(B5+B8/B9))"
    a, z = f"({e}+B12)", "(B5+B12/B13)"
    w[f"A{n+4}"], w[f"D{n+4}"] = "每股价值（增发后）", f"=IF(({a}-B8)/{z}<B9,({a}-B8)/{z},{a}/({z}+B8/B9))"
    for q in range(n, n + 3):
        w[f"D{q}"].number_format = "#,##0"
    for q in (n + 3, n + 4):
        w[f"D{q}"].number_format, w[f"D{q}"].font = "0.00", b
    r = n + 6
    w[f"A{r}"], w[f"A{r}"].font = "以下由脚本算出，改输入后要重跑", b
    for x in notes:
        r += 1
        w[f"A{r}"] = x
    r += 1
    for row in table:
        r += 1
        for j, x in enumerate(row, 1):
            w.cell(r, j, x).number_format = "0.0" if j > 1 else "#,##0"
    if c.get("assumptions"):
        r += 1
        for row in [assumption_header(c["assumptions"])] + c["assumptions"]:
            r += 1
            for j, x in enumerate(row, 1):
                w.cell(r, j, x)
    for q in range(1, 5):
        w.cell(15, q).font, w.cell(15, q).fill = b, h
    w.column_dimensions["A"].width = 34
    for k in "BCDEF":
        w.column_dimensions[k].width = 16
    if __package__:
        from .valuation_review import add_review
    else:
        from valuation_review import add_review
    second = ("假设增发后", f"汇总!D{n+4}") if f.get("amount") else ("未设增发", '"不适用"')
    add_review(wb, c, "rnpv", "汇总!B4", [("未增发", f"汇总!D{n+3}"), second])
    k = wb.create_sheet("输入")
    k["A1"] = "生成本文件用的输入。要改假设重跑脚本，把第 3 行起的内容存成 .json。直接改其他工作表的蓝字不会更新这里。"
    for line in json.dumps(c, ensure_ascii=False, indent=2).splitlines():
        k.cell(k.max_row + (2 if k.max_row == 1 else 1), 1, line)
    k.column_dimensions["A"].width = 100
    wb.save(path_)


def main(src, dst):
    with open(src, encoding="utf-8") as file:
        c = json.load(file)
    check(c)
    P, p, notes = c["price"], c["programs"][0], []
    for q in c["programs"]:
        x = program_pv(c, q)
        print(f"{q['name']}: 成功后现值 {x:,.0f}｜成功率 {q['pos']:.0%}｜风险调整后 {x * q['pos']:,.0f}")
    print(f"每股价值 {per_share(c, equity(c)):.2f}｜现价 {P}")
    if c.get("financing"):
        notes.append(f"按 {c['financing']['price']} 增发 {c['financing']['amount']:,} 后每股 {per_share(c, equity(c), True):.2f}")
    launch, run = min(q["launch_year"] for q in c["programs"]), runway(c)
    if run is None:
        gap = launch - c["first_year"] - len(c["costs"])
        notes.append("现金能覆盖预测的全部支出" + (f"；注意：支出只填到上市前 {gap} 年" if gap > 0 else ""))
    else:
        notes.append(f"现金约能用 {run:.1f} 年，最早上市在 {launch - c['first_year']} 年后；预测支出总缺口 {sum(c['costs']) - c['cash']:,.0f}")
    if c.get("failure_costs"):
        x = c["cash"] - c.get("debt", 0) - costs_pv(c, c["failure_costs"])
        notes.append(f"全部失败时每股约剩 {max((x - c.get('convertible', {}).get('principal', 0)) / c['shares'], 0):.2f}")
    s = solve(lambda k: per_share(c, equity(c, k)), P, .01, 50)
    q = solve(lambda k: per_share(c, equity(c, 1, k)), P, 0, 1)
    notes.append(f"现价隐含（{p['name']}）：销售峰值 {'无解' if s is None else f'{s * p['peak']:,.0f}'}，或成功率{'在 0–100% 内无解' if q is None else f' {q:.0%}'}")
    for d in (-.02, .02):
        if c["discount_rate"] + d <= 0:
            continue
        k = {**c, "discount_rate": c["discount_rate"] + d}
        notes.append(f"折现率 {d * 100:+.0f} 个百分点：每股 {per_share(k, equity(k)):.2f}")
    k = {**c, "programs": [{**p, "launch_year": p["launch_year"] + 1}] + c["programs"][1:], "costs": c["costs"] + [c["costs"][-1]]}
    if p["loe_year"] > p["launch_year"] + 1:
        notes.append(f"{p['name']}晚一年上市、多花一年支出：每股 {per_share(k, equity(k)):.2f}")
    x = per_share(c, equity(c))
    if not P / 3 < x < P * 3:
        notes.append("注意：结果与现价相差 3 倍以上，先核对销售峰值、长期利润率、专利到期年和适应症范围，不能直接说股价错了")
    if c["discount_rate"] > .15:
        notes.append("注意：折现率超过 15%，又乘了成功率，失败风险可能算了两次")
    ps = sorted({max(0.0, round(p["pos"] + d, 2)) for d in (-.3, -.15, 0)} | {min(1.0, round(p["pos"] + .15, 2))})
    table = [[f"{p['name']} 峰值 ＼ 成功率"] + ps] + [[p["peak"] * m] + [round(per_share(c, equity(c, m, x)), 2) for x in ps] for m in (.5, .75, 1, 1.5, 2)]
    print("\n".join(notes))
    print("  " + "  ".join([table[0][0]] + [f"{x:.0%}" for x in ps]))
    for row in table[1:]:
        print("  " + "  ".join([f"{row[0]:,.10g}"] + [f"{x:,.2f}" for x in row[1:]]))
    write_xlsx(c, dst, notes, table)
    print("已写入", dst)


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2])
