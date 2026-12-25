"""通用 DCF：情景、两种终值、反推现价、敏感性，并输出带公式的 Excel。

用法: uv run --no-project --with openpyxl python dcf.py 输入.json 输出.xlsx
不适用于银行、保险等以负债为经营工具的公司。

可选 review 的参数及示例见 references/valuation-review.md。
输入示例（虚构公司；金额单位自定，但要全部一致，股数单位与金额单位对应）:
{
  "name": "示例公司", "currency": "USD", "unit": "百万",
  "valuation_date": "2030-03-29", "first_fy_end": "2030-12-31",
  "price": 50, "base_revenue": 1000, "net_debt": 200, "other_claims": 0, "shares": 100,
  "wacc": 0.09, "terminal_growth": 0.025, "terminal_ronic": 0.15,
  "exit_metric": "nopat",
  "scenarios": {
    "基准": {"growth": [0.08,0.06,0.05,0.04,0.03], "margin": [0.2,0.2,0.21,0.21,0.21],
            "tax": 0.21, "da": 0.04, "capex": 0.05, "nwc": 0.1, "exit_multiple": 14}
  },
  "alternatives": [{"name": "股权风险溢价上升，WACC 增至 10%", "set": {"wacc": 0.1}}, {"name": "末年利润率回到十年中位数", "set": {"margin": [0.2,0.195,0.19,0.185,0.18]}}],
  "assumptions": [["末年利润率","判断","21%","近 5 年中位数","回到十年中位数 18%","-3.23 / -3.40"],
                  ["WACC","判断","9%","虚构资本结构示例","提高至 10%","-3.34 / -1.01"]]
}
base_revenue   首个预测年度之前那个完整财年的收入（该财年还没结束时，用已公布季度加剩余季度指引拼出来，并在文中写明）
first_fy_end   首个预测财年的结束日。可以在估值日之后 15 个月以内：超过 12 个月时首年现金流全额计入，折现年数按实际天数
other_claims   少数股东权益 + 优先股 − 重大股权投资
margin         营业利润率，口径自定（建议已扣股权激励）
da/capex/nwc   折旧、资本开支占收入；营运资金占新增收入
exit_metric    nopat | ebit | ebitda | revenue
fx           可选，1 单位财报币种 = 多少股价币种；股价与财报币种不同时必填（同时写 price_currency）
ads_ratio    可选，每份 ADR 代表的普通股数，默认 1
useful_life   可选，设备折旧年限（整数）。填了就由资本开支自动推算折旧，此时不要再填 da
capex_history 配合 useful_life，历年资本开支金额，如 {"2025": 40, "2026": 48}；要覆盖首个预测年之前的 useful_life 年
first_year    可选，首个预测年的标签。默认取 first_fy_end 的年份；财年在 1 月 7 日以前结束时自动减一年（如 2028-01-01 结束的财年记为 2027）
base_margin、base_da  可选，最近一期的营业利润率和折旧占收入，填了会算“新增折旧完全抵消不掉”的压力测试
capex_floor   可选，“资本开支不回落”压力测试里的下限（占收入），默认取首个预测年的比例
assumptions   每行 4 列（假设｜取值｜依据｜参照）或 6 列（假设｜口径或判断｜本文取值｜依据｜另一种合理取法｜每股变化）。每股变化按“永续法 / 倍数法”填 alternatives 输出的两项差额，改输入后重算
implied_fix_years  可选，反推现价时固定前几年的增速不动（如首年已有公司指引），只解之后年份；默认 0
alternatives  可选，换一种取法重算基准情景，每条写 name 和 set；set 可改情景里的任何一项，以及 net_debt、other_claims、shares、base_revenue
情景里可以覆盖 wacc、terminal_growth、terminal_ronic；tax/da/capex/nwc 可写单值或逐年列表
情景按悲观、基准、乐观的顺序填，中间那个用于敏感性和压力测试；只有一个情景时就用它
"""
import json
import sys
from datetime import date
from math import isfinite

KEYS = ("tax", "da", "capex", "nwc")
METRICS = ("nopat", "ebit", "ebitda", "revenue")


ASSUMPTION_HEADERS = {4: ["假设", "取值", "依据", "历史或同行参照"], 6: ["假设", "口径或判断", "本文取值", "依据", "另一种合理取法", "每股变化"]}


def assumption_header(rows):
    n = max(len(r) for r in rows)
    if n not in ASSUMPTION_HEADERS:
        raise ValueError("assumptions 每行应为 4 列或 6 列")
    return ASSUMPTION_HEADERS[n]


DRIVERS = {"revenue_parts": "growth", "cost_ratios": "margin"}


def expand_drivers(cfg, sc):
    """分部收入、成本率分别替代增速和营业利润率。保留原始输入，便于 Excel 复算。"""
    out = dict(sc)
    for key, target in DRIVERS.items():
        if key not in sc:
            continue
        parts = sc[key]
        if target in sc or not isinstance(parts, dict) or not parts:
            raise ValueError(f"{key} 需提供非空的分项，且不能同时填 {target}")
        for name, path in parts.items():
            if not name.strip() or not isinstance(path, list) or not path or any(
                    type(x) not in (int, float) or not isfinite(x) or x < 0 for x in path):
                raise ValueError(f"{key} 的每个分项须提供逐年非负数列")
        if len({len(path) for path in parts.values()}) != 1:
            raise ValueError(f"{key} 各分项的年数不一致")
        totals = [sum(row) for row in zip(*parts.values())]
        if key == "revenue_parts":
            prior = [cfg["base_revenue"]] + totals[:-1]
            if min(totals + prior) <= 0:
                raise ValueError("合计收入必须为正")
            out[target] = [v / base - 1 for v, base in zip(totals, prior)]
        else:
            out[target] = [1 - v for v in totals]
    return out


def prepare(cfg, sc):
    sc = expand_drivers(cfg, sc)
    n = len(sc["growth"])
    p = {k: sc.get(k, cfg.get(k)) for k in ("wacc", "terminal_growth", "terminal_ronic")}
    p.update(growth=list(sc["growth"]), margin=list(sc["margin"]), exit_multiple=sc["exit_multiple"])
    for k in KEYS:
        v = sc.get(k, cfg.get(k))
        if k == "da" and "useful_life" in cfg:
            if v is not None:
                raise ValueError("useful_life 和 da 只能填一个")
            v = 0  # 占位，由 da_path 按资本开支推算
        if v is None:
            raise ValueError(f"缺少 {k}")
        p[k] = list(v) if isinstance(v, list) else [v] * n
    for k in ("margin",) + KEYS:
        if len(p[k]) != n:
            raise ValueError(f"{k} 有 {len(p[k])} 项，应与 growth 的 {n} 项一致")
    if p["wacc"] <= p["terminal_growth"]:
        raise ValueError("折现率必须大于永续增速")
    if p["terminal_ronic"] <= max(p["terminal_growth"], 0):
        raise ValueError("terminal_ronic 必须大于永续增速，否则永续现金流不为正")
    return p


def unit_shares(cfg):
    """把普通股数折算成“报价单位”数，使结果直接以股价币种、每股或每份 ADR 表示。"""
    if cfg.get("price_currency", cfg["currency"]) != cfg["currency"] and "fx" not in cfg:
        raise ValueError("股价币种与财报币种不同，必须填 fx")
    fx, ratio = cfg.get("fx", 1), cfg.get("ads_ratio", 1)
    if fx <= 0 or ratio <= 0:
        raise ValueError("fx 和 ads_ratio 必须大于 0")
    return cfg["shares"] / fx / ratio


def first_period(cfg):
    """返回 (首年现金流计入比例, 首年折现年数)。估值日落在财年末前几周时，首个预测财年可能在 13–15 个月后结束：现金流全额计入，折现按实际天数。"""
    days = (date.fromisoformat(cfg["first_fy_end"]) - date.fromisoformat(cfg["valuation_date"])).days
    if not 0 < days <= 460:
        raise ValueError("first_fy_end 应在 valuation_date 之后 15 个月以内；更远就把 base_revenue 换成下一个财年")
    return min(days / 365, 1.0), days / 365


def first_year(cfg):
    """首个预测年的标签。"""
    if "first_year" in cfg:
        return int(cfg["first_year"])
    d = date.fromisoformat(cfg["first_fy_end"])
    return d.year - 1 if d.month == 1 and d.day <= 7 else d.year


def capex_years(cfg):
    """自动推算折旧时需要的历史年份；没有启用则返回空列表。"""
    if "useful_life" not in cfg:
        return []
    life = cfg["useful_life"]
    if not isinstance(life, int) or life < 1:
        raise ValueError("useful_life 应为正整数")
    y0 = first_year(cfg)
    years = list(range(y0 - life, y0))
    lack = [y for y in years if str(y) not in cfg.get("capex_history", {})]
    if lack:
        raise ValueError(f"capex_history 缺少 {lack}")
    return years


def da_path(cfg, p):
    """逐年折旧占收入。直线折旧，购入当年和最后一年各计半年。"""
    hist = capex_years(cfg)
    if not hist:
        return p["da"]
    life, rev = cfg["useful_life"], cfg["base_revenue"]
    spend, out = [cfg["capex_history"][str(y)] for y in hist], []
    for g, c in zip(p["growth"], p["capex"]):
        rev *= 1 + g
        spend.append(rev * c)
        out.append((sum(spend[-life:]) - spend[-1] / 2 + spend[-life - 1] / 2) / life / rev)
    return out


def stress(cfg, p):
    """折旧压力测试，返回 [(说明, 结果)]。收入路径不变。"""
    if "useful_life" not in cfg:
        return []
    da, out = da_path(cfg, p), []
    if "base_margin" in cfg and "base_da" in cfg:
        m = [cfg["base_margin"] - (x - cfg["base_da"]) for x in da]
        out.append((f"新增折旧完全抵消不掉（利润率最低 {min(m):.1%}）", value(cfg, {**p, "margin": m})))
    floor = cfg.get("capex_floor", p["capex"][0])
    q = {**p, "capex": [max(c, floor) for c in p["capex"]]}
    q["margin"] = [m - (b - a) for m, a, b in zip(p["margin"], da, da_path(cfg, q))]
    out.append((f"资本开支不低于收入的 {floor:.1%}，多出的折旧由利润承担", value(cfg, q)))
    return out


def value(cfg, p):
    """返回两种终值法的每股价值和检查项。首年只计入剩余月份的现金流。"""
    frac, t0 = first_period(cfg)
    rev, pv, da = cfg["base_revenue"], 0.0, da_path(cfg, p)
    for i, g in enumerate(p["growth"]):
        new = rev * (1 + g)
        ebit = new * p["margin"][i]
        # 亏损年度不计税盾
        nopat = ebit - max(ebit, 0) * p["tax"][i]
        fcf = nopat + new * (da[i] - p["capex"][i]) - (new - rev) * p["nwc"][i]
        t = t0 + i
        pv += fcf * (frac if i == 0 else 1) / (1 + p["wacc"]) ** t
        rev = new
    metric = {"nopat": nopat, "ebit": ebit, "ebitda": ebit + rev * da[-1], "revenue": rev}[cfg.get("exit_metric", "nopat")]
    w, g = p["wacc"], p["terminal_growth"]
    tv = {"perpetuity": nopat * (1 + g) * (1 - g / p["terminal_ronic"]) / (w - g),
          "multiple": metric * p["exit_multiple"]}
    disc = (1 + w) ** t
    out = {"revenue_end": rev, "implied_multiple": tv["perpetuity"] / metric if metric > 0 else None}
    for k, x in tv.items():
        ev = pv + x / disc
        out[k] = (ev - cfg["net_debt"] - cfg.get("other_claims", 0)) / unit_shares(cfg)
        out[k + "_tv_share"] = x / disc / ev if ev > 0 else None
    return out


def shifted(p, key, d):
    q = dict(p)
    q[key] = [x + d for x in p[key]] if isinstance(p[key], list) else p[key] + d
    return q


def implied_growth(cfg, p, method):
    """预测期每年同一增速时，要多少才等于现价；无解返回 None。填了 implied_fix_years=k 就保留前 k 年的增速不动，只解之后的年份。"""
    n, k = len(p["growth"]), int(cfg.get("implied_fix_years", 0))
    if not 0 <= k < n:
        raise ValueError("implied_fix_years 应小于预测年数")
    f = lambda x: value(cfg, {**p, "growth": p["growth"][:k] + [x] * (n - k)})[method] - cfg["price"]
    lo, hi = -0.5, 2.0
    if f(lo) * f(hi) > 0:
        return None
    up = f(hi) > 0
    for _ in range(100):
        mid = (lo + hi) / 2
        if (f(mid) > 0) == up:
            hi = mid
        else:
            lo = mid
    return mid


SHOCKS = [("每年增速 +2 个百分点", "growth", .02), ("每年利润率 +2 个百分点", "margin", .02),
          ("折现率 −1 个百分点", "wacc", -.01), ("永续增速 +0.5 个百分点", "terminal_growth", .005),
          ("退出倍数 +10%", "exit_multiple", None)]


def sensitivity(cfg, p):
    base, rows = value(cfg, p), []
    for label, key, d in SHOCKS:
        q = shifted(p, key, p[key] * .1 if d is None else d)
        if q["wacc"] <= q["terminal_growth"] or q["terminal_ronic"] <= q["terminal_growth"]:
            continue
        v = value(cfg, q)
        rows.append((label, v["perpetuity"] - base["perpetuity"], v["multiple"] - base["multiple"]))
    return sorted(rows, key=lambda r: -max(abs(r[1]), abs(r[2])))


ALT_TOP = ("net_debt", "other_claims", "shares", "base_revenue")
ALT_SC = ("growth", "margin", "exit_multiple", "wacc", "terminal_growth", "terminal_ronic") + KEYS + tuple(DRIVERS)


def alternatives(cfg):
    """换一种取法重算中间情景，返回 [(说明, 结果)]。"""
    scs, out = list(cfg["scenarios"].values()), []
    for a in cfg.get("alternatives", []):
        bad = [k for k in a["set"] if k not in ALT_TOP + ALT_SC]
        if bad:
            raise ValueError(f"alternatives「{a['name']}」不认识 {bad}")
        c = {**cfg, **{k: x for k, x in a["set"].items() if k in ALT_TOP}}
        sc = {**scs[len(scs) // 2], **{k: x for k, x in a["set"].items() if k in ALT_SC}}
        for driver, target in DRIVERS.items():
            for key, other in ((driver, target), (target, driver)):
                if key in a["set"] and other not in a["set"]:
                    sc.pop(other, None)
        out.append((a["name"], value(c, prepare(c, sc))))
    return out


def same_across(results):
    """折现率和永续增速在各情景间应相同，否则风险算了两次。"""
    names = {"wacc": "折现率", "terminal_growth": "永续增速"}
    return [f"{x}在各情景间不同，风险可能算了两次；默认只让现金流变，{x}放进敏感性表" for k, x in names.items()
            if len({p[k] for _, p, _ in results}) > 1]


def warnings(name, p, v):
    w, gap = [], None
    if v["perpetuity"] > 0:
        gap = v["multiple"] / v["perpetuity"] - 1
    if gap is None or abs(gap) > .3:
        w.append("两种终值法相差超过 30%" if gap is not None else "永续法每股价值不为正")
    if p["growth"][-1] - p["terminal_growth"] > .03:
        w.append(f"末年增速 {p['growth'][-1]:.1%} 仍明显高于永续增速，考虑延长预测期")
    if v["implied_multiple"] and p["exit_multiple"] > v["implied_multiple"] * 1.3:
        w.append(f"退出倍数 {p['exit_multiple']} 高于永续法隐含的 {v['implied_multiple']:.1f}，需要说明依据")
    if (v["perpetuity_tv_share"] or 0) > .8 or (v["multiple_tv_share"] or 0) > .8:
        w.append("终值占比超过 80%")
    return [f"{name}: {x}" for x in w]


def write_stress(wb, cfg, mid, base_sheet, review):
    """沿用 value 重算各格，包含首年折算和资本开支驱动的折旧。"""
    name, p, _ = mid
    ws = review.sheet(wb, "压力测试", [30, 18, 18, 18, 18, 18],
                      f"{name} · 表内为生成时的每股价值快照，改假设须重跑脚本。固定步长仅作敏感性检验。")
    axes = [
        ("永续法 · 各年收入增速变动 × 各年营业利润率变动", "增长率 ↓ / 利润率 →",
         "growth", .02, "margin", .02, "perpetuity"),
        ("永续法 · 折现率变动 × 永续增速变动", "WACC ↓ / 永续增速 →",
         "wacc", .005, "terminal_growth", .0025, "perpetuity"),
        ("倍数法 · 各年收入增速变动 × 退出倍数相对变动", "增长率 ↓ / 退出倍数 →",
         "growth", .02, "exit_multiple", .10, "multiple"),
    ]
    for i, (title, label, x, dx, y, dy, method) in enumerate(axes):
        row = 3 + 8*i
        review.band(ws, row, title, 6, dark=True)
        steps = range(-2, 3)
        axis_format = "0.00%;(0.00%);0.00%" if y == "terminal_growth" else review.PCT
        review.line(ws, row+1, [label, *[j*dy for j in steps]], [None]+[axis_format]*5, head=True)
        for j in steps:
            cells = [j*dx]
            for k in steps:
                delta = k*dy*(p[y] if y == "exit_multiple" else 1)
                q = shifted(shifted(p, x, j*dx), y, delta)
                if (min(q["growth"]) <= -1 or q["wacc"] <= max(0, q["terminal_growth"])
                        or q["terminal_ronic"] <= q["terminal_growth"]
                        or (method == "perpetuity" and q["margin"][-1] <= 0)):
                    cells.append("不适用")
                else:
                    cells.append(value(cfg, q)[method])
            review.line(ws, row+4+j, cells, [review.PCT]+[review.NUM]*5)
    review.band(ws, 27, "以下随基准表联动。远期占比按企业价值计算，含从第六个预测财年起的现金流和终值。", 6)
    review.line(ws, 28, ["终值方法", "前五期现值", "其余期现值", "终值现值", "企业价值", "远期占比"], head=True)
    q = f"'{base_sheet}'!"
    end = review.col(min(5, len(p["growth"])) + 1)
    for r, c, method in [(29, "B", "永续法"), (30, "C", "退出倍数")]:
        review.line(ws, r, [method, f"=SUM({q}B18:{end}18)", f"=E{r}-B{r}-D{r}",
                            f"={q}{c}22", f"={q}{c}23", f'=IF(E{r}>0,1-B{r}/E{r},"不适用")'],
                    [None]+[review.NUM]*4+[review.PCT])
    review.band(ws, 31, "预测不足五期时单列终值，不把它解读成第五年后的占比。前期现金流为负时远期占比可能超过 100%。", 6)


def write_xlsx(cfg, results, path):
    if __package__:
        from . import valuation_review as review
        from .holding_bridge import fill_years, write_bridge
    else:
        import valuation_review as review
        from holding_bridge import fill_years, write_bridge
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    from openpyxl.utils import get_column_letter as L
    wb, bold, inp = Workbook(), Font(bold=True), Font(color="0000FF")
    head = PatternFill("solid", fgColor="EAF1FB")
    ws = wb.active
    ws.title = "汇总"

    def put(s, cell, v, fmt=None, font=None):
        c = s[cell]
        c.value = v
        if fmt:
            c.number_format = fmt
        if font:
            c.font = font

    put(ws, "A1", f"{cfg['name']} DCF（{cfg['currency']}，金额单位：{cfg['unit']}）", font=Font(bold=True, size=14))
    put(ws, "A2", "蓝字是输入，可以直接改；情景表和下方汇总会随公式更新。")
    common = [("估值日", cfg["valuation_date"], None), ("首个预测财年末", cfg["first_fy_end"], None),
              ("首年计入比例", first_period(cfg)[0], "0.000"), ("现价", cfg["price"], "0.00"),
              ("基期收入", cfg["base_revenue"], "#,##0.0"), ("净债务", cfg["net_debt"], "#,##0.0"),
              ("其他权益扣减", cfg.get("other_claims", 0), "#,##0.0"), ("稀释股数（已按汇率和 ADR 比例折算）" if "fx" in cfg or "ads_ratio" in cfg else "稀释股数", unit_shares(cfg), "#,##0.000"),
              ("首年折现年数", first_period(cfg)[1], "0.000")]
    for i, (k, v, f) in enumerate(common, 4):
        put(ws, f"A{i}", k)
        put(ws, f"B{i}", v, f, inp)
    r0 = 14
    for j, h in enumerate(["情景", "永续法每股", "倍数法每股", "永续法对现价", "倍数法对现价", "永续法终值占比", "倍数法终值占比", "永续法隐含倍数"], 1):
        put(ws, f"{L(j)}{r0}", h, font=bold)
        ws[f"{L(j)}{r0}"].fill = head
    for si, (name, p, v) in enumerate(results):
        t = wb.create_sheet(name[:31])
        q = "'" + t.title.replace("'", "''") + "'!"
        n = len(p["growth"])
        for i, (k, key) in enumerate([("折现率", "wacc"), ("永续增速", "terminal_growth"), ("新增资本回报率", "terminal_ronic"), ("退出倍数", "exit_multiple")], 1):
            put(t, f"A{i}", k)
            put(t, f"B{i}", p[key], "0.0" if key == "exit_multiple" else "0.0%", inp)
        labels = ["预测年", "收入增速", "营业利润率", "税率", "折旧/收入", "资本开支/收入", "营运资金/新增收入",
                  "收入", "营业利润", "税后营业利润", "自由现金流", "折现年数", "现值"]
        for i, k in enumerate(labels, 6):
            put(t, f"A{i}", k, font=bold if i == 6 else None)
        y0 = first_year(cfg)
        hist = capex_years(cfg)
        if hist:
            life = cfg["useful_life"]
            put(t, "A28", f"历年资本开支（折旧按 {life} 年直线推算，改年限需重跑）", font=bold)
            for i, y in enumerate(hist):
                put(t, f"{L(i + 2)}28", y, font=bold)
                put(t, f"{L(i + 2)}29", cfg["capex_history"][str(y)], "#,##0.0", inp)
            put(t, "A29", "金额")
            spend = [f"{L(i + 2)}29" for i in range(life)] + [f"{L(i + 2)}13*{L(i + 2)}11" for i in range(n)]
        blocks, row = {}, 31
        sc = cfg["scenarios"][name]
        for key, title in (("revenue_parts", "分部收入"), ("cost_ratios", "营业成本与费用率")):
            if key not in sc:
                continue
            put(t, f"A{row}", title, font=bold)
            for j in range(n):
                put(t, f"{L(j+2)}{row}", y0+j, font=bold)
            blocks[DRIVERS[key]] = (row+1, row+len(sc[key]))
            for part, series in sc[key].items():
                row += 1
                put(t, f"A{row}", part)
                t[f"A{row}"].data_type = "s"
                for j, x in enumerate(series, 2):
                    put(t, f"{L(j)}{row}", x, "#,##0.0" if key == "revenue_parts" else "0.0%", inp)
            row += 2
        for i in range(n):
            c, prev = L(i + 2), L(i + 1)
            put(t, f"{c}6", y0 + i, font=bold)
            pr = "汇总!$B$8" if i == 0 else f"{prev}13"
            for r, key in zip(range(7, 13), ("growth", "margin") + KEYS):
                if key in blocks:
                    start, stop = blocks[key]
                    total = f"SUM({c}{start}:{c}{stop})"
                    formula = f"={total}/{pr}-1" if key == "growth" else f"=1-{total}"
                    put(t, f"{c}{r}", formula, "0.0%")
                else:
                    put(t, f"{c}{r}", p[key][i], "0.0%", inp)
            if hist:
                k = life + i
                full = "".join("+" + x for x in spend[k - life + 1:k])
                put(t, f"{c}10", f"=(({spend[k]}+{spend[k - life]})/2{full})/{life}/{c}13", "0.0%")
            put(t, f"{c}13", f"={pr}*(1+{c}7)", "#,##0.0")
            put(t, f"{c}14", f"={c}13*{c}8", "#,##0.0")
            put(t, f"{c}15", f"={c}14-MAX({c}14,0)*{c}9", "#,##0.0")
            put(t, f"{c}16", f"={c}15+{c}13*({c}10-{c}11)-({c}13-{pr})*{c}12", "#,##0.0")
            put(t, f"{c}17", "=汇总!$B$12" if i == 0 else f"={prev}17+1", "0.000")
            put(t, f"{c}18", f"={c}16*{'汇总!$B$6' if i == 0 else 1}/(1+$B$1)^{c}17", "#,##0.0")
        e = L(n + 1)
        m = {"nopat": f"{e}15", "ebit": f"{e}14", "ebitda": f"({e}14+{e}13*{e}10)", "revenue": f"{e}13"}[cfg.get("exit_metric", "nopat")]
        put(t, "A20", "终值方法", font=bold)
        put(t, "B20", "永续法", font=bold)
        put(t, "C20", "倍数法", font=bold)
        for i, k in enumerate(["终值", "终值现值", "企业价值", "股权价值", "每股价值", "终值占比"], 21):
            put(t, f"A{i}", k)
        put(t, "B21", f"={e}15*(1+B2)*(1-B2/B3)/(B1-B2)", "#,##0.0")
        put(t, "C21", f"={m}*B4", "#,##0.0")
        for c in "BC":
            put(t, f"{c}22", f"={c}21/(1+$B$1)^{e}17", "#,##0.0")
            put(t, f"{c}23", f"=SUM(B18:{e}18)+{c}22", "#,##0.0")
            put(t, f"{c}24", f"={c}23-汇总!$B$9-汇总!$B$10", "#,##0.0")
            put(t, f"{c}25", f"={c}24/汇总!$B$11", "0.00", bold)
            put(t, f"{c}26", f'=IF({c}23>0,{c}22/{c}23,"不适用")', "0.0%")
        t.column_dimensions["A"].width = 32 if blocks else 22
        peak = cfg["base_revenue"]
        for g in p["growth"]:
            peak = max(peak, peak * (1 + g))
        # 终值（最大的数）约为末年收入的 20 倍以内；按字符数估列宽
        width = max(12, int(len(f"{peak * 20:,.1f}") * 1.35) + 2)
        for j in range(2, max(n, len(hist) + n if hist else n) + 2):
            t.column_dimensions[L(j)].width = width
        t.freeze_panes = "B7"
        r = r0 + 1 + si
        put(ws, f"A{r}", name)
        ws[f"A{r}"].data_type = "s"
        terminal_base = m.replace(e, q + e)
        for c, f, fmt in (("B", f"={q}B25", "0.00"), ("C", f"={q}C25", "0.00"), ("D", f"=B{r}/$B$7-1", "0%"), ("E", f"=C{r}/$B$7-1", "0%"),
                          ("F", f"={q}B26", "0%"), ("G", f"={q}C26", "0%"), ("H", f'=IF({terminal_base}>0,{q}B21/({terminal_base}),"不适用")', "0.0")):
            put(ws, f"{c}{r}", f, fmt)
    r = r0 + len(results) + 3
    put(ws, f"A{r}", "以下由脚本算出，改输入后要重跑脚本才会更新", font=bold)
    for name, p, v in results:
        r += 1
        for c, method, tag in (("B", "perpetuity", "永续法"), ("C", "multiple", "倍数法")):
            x = implied_growth(cfg, p, method)
            put(ws, f"{c}{r}", f"{tag} " + ("无解" if x is None else f"{x:.1%}"))
        k = int(cfg.get("implied_fix_years", 0))
        put(ws, f"A{r}", f"{name}：现价隐含年增速" + (f"（前 {k} 年按情景，解之后各年）" if k else ""))
    r += 2
    put(ws, f"A{r}", f"单项影响（{results[len(results) // 2][0]}，每股）", font=bold)
    put(ws, f"B{r}", "永续法", font=bold)
    put(ws, f"C{r}", "倍数法", font=bold)
    for row in sensitivity(cfg, results[len(results) // 2][1]):
        r += 1
        for c, x in zip("ABC", row):
            put(ws, f"{c}{r}", x, None if c == "A" else "+0.00;-0.00;0.00")
    tests = stress(cfg, results[len(results) // 2][1])
    if tests:
        r += 2
        put(ws, f"A{r}", f"折旧压力测试（{results[len(results) // 2][0]}，每股）", font=bold)
        put(ws, f"B{r}", "永续法", font=bold)
        put(ws, f"C{r}", "倍数法", font=bold)
        for label, v in tests:
            r += 1
            put(ws, f"A{r}", label)
            put(ws, f"B{r}", v["perpetuity"], "0.00")
            put(ws, f"C{r}", v["multiple"], "0.00")
    alts, mid = alternatives(cfg), results[len(results) // 2]
    if alts:
        r += 2
        for c, x in zip("ABCDE", (f"换一种取法（{mid[0]}，每股）", "永续法", "倍数法", "永续法变化", "倍数法变化")):
            put(ws, f"{c}{r}", x, font=bold)
        for label, v in [("本文取法", mid[2])] + alts:
            r += 1
            put(ws, f"A{r}", label)
            for c, d, k in (("B", "D", "perpetuity"), ("C", "E", "multiple")):
                put(ws, f"{c}{r}", v[k], "0.00")
                put(ws, f"{d}{r}", v[k] - mid[2][k], "+0.00;-0.00;0.00")
    if cfg.get("assumptions"):
        r += 2
        for row in [assumption_header(cfg["assumptions"])] + cfg["assumptions"]:
            for j, x in enumerate(row, 1):
                put(ws, f"{L(j)}{r}", x, font=bold if row[0] == "假设" else None)
            r += 1
    ws.column_dimensions["A"].width = 34
    for c in "BCDEFGH":
        ws.column_dimensions[c].width = max(18, int(len(f"{cfg['base_revenue'] * 20:,.1f}") * 1.35) + 2)
    fill_years(cfg, first_period(cfg)[1])
    mid_index = len(results) // 2
    center = r0 + 1 + mid_index
    base_sheet = wb.worksheets[1 + mid_index].title.replace("'", "''")
    review.add_review(wb, cfg, "dcf", "汇总!B7", [("DCF 永续法", f"汇总!B{center}"), ("DCF 退出倍数", f"汇总!C{center}")],
               "汇总!B11", f"'{base_sheet}'!B1")
    write_stress(wb, cfg, mid, base_sheet, review)
    write_bridge(wb, cfg, results, first_period(cfg)[1])
    k = wb.create_sheet("输入")
    k["A1"] = "生成本文件用的输入。要改假设重跑脚本，把第 3 行起的内容存成 .json。直接改其他工作表的蓝字不会更新这里。"
    for line in json.dumps(cfg, ensure_ascii=False, indent=2).splitlines():
        k.cell(k.max_row + (2 if k.max_row == 1 else 1), 1, line)
    k.column_dimensions["A"].width = 100
    wb.save(path)


def main(src, dst):
    with open(src, encoding="utf-8") as file:
        cfg = json.load(file)
    if cfg.get("exit_metric", "nopat") not in METRICS:
        raise ValueError(f"exit_metric 应为 {METRICS} 之一")
    results = []
    for name, sc in cfg["scenarios"].items():
        p = prepare(cfg, sc)
        results.append((name, p, value(cfg, p)))
    for name, p, v in results:
        g = [implied_growth(cfg, p, m) for m in ("perpetuity", "multiple")]
        print(f"{name}: 永续法 {v['perpetuity']:.2f}｜倍数法 {v['multiple']:.2f}｜现价 {cfg['price']}｜现价隐含年增速 "
              + " / ".join("无解" if x is None else f"{x:.1%}" for x in g))
    mid = results[len(results) // 2]
    print(f"单项影响（{mid[0]}，永续法 / 倍数法）")
    for label, a, b in sensitivity(cfg, mid[1]):
        print(f"  {label}: {a:+.2f} / {b:+.2f}")
    if "useful_life" in cfg:
        for name, p, _ in results:
            print(f"{name} 折旧占收入: " + " ".join(f"{x:.1%}" for x in da_path(cfg, p)))
        for label, v in stress(cfg, mid[1]):
            print(f"压力测试（{mid[0]}）{label}: 永续法 {v['perpetuity']:.2f}｜倍数法 {v['multiple']:.2f}")
    for label, v in alternatives(cfg):
        print(f"换一种取法（{mid[0]}）{label}: 永续法 {v['perpetuity']:.2f}（{v['perpetuity'] - mid[2]['perpetuity']:+.2f}）｜倍数法 {v['multiple']:.2f}（{v['multiple'] - mid[2]['multiple']:+.2f}）")
    for w in same_across(results):
        print("注意 " + w)
    for name, p, v in results:
        for w in warnings(name, p, v):
            print("注意 " + w)
    write_xlsx(cfg, results, dst)
    print("已写入", dst)


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2])
