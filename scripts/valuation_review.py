"""四种主模型共用的价格检验。输入及口径见 references/valuation-review.md。"""

from datetime import date
from itertools import pairwise
from math import isfinite

from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter as col

PCT, NUM, MULT = "0.0%;(0.0%);0.0%", "#,##0.00;(#,##0.00);0.00", '0.00"x"'
EV = {"EV/Sales", "EV/EBITDA", "EV/EBIT"}
NA = '"不适用"'


def number(x, key, *, positive=False, floor=None):
    if (
        type(x) not in (int, float)
        or not isfinite(x)
        or (positive and x <= 0)
        or (floor is not None and x < floor)
    ):
        raise ValueError(f"{key} 数值无效：{x}")
    return x


def label(x, key):
    if not isinstance(x, str) or not x.strip():
        raise ValueError(f"缺少 {key}")
    return x.strip()


def sheet(wb, title, widths, note):
    if title in wb.sheetnames:
        raise ValueError(f"工作表重名，请调整情景名：{title}")
    ws = wb.create_sheet(title)
    ws.sheet_view.showGridLines = False
    ws.freeze_panes = "B4"
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[col(i)].width = width
    band(ws, 1, title, len(widths), dark=True)
    band(ws, 2, note, len(widths))
    return ws


def band(ws, row, text, width, dark=False):
    ws.merge_cells(start_row=row, end_row=row, start_column=1, end_column=width)
    cell = ws.cell(row, 1, text)
    cell.data_type = "s"
    cell.fill = PatternFill("solid", fgColor="153953" if dark else "EDF3F7")
    cell.font = Font(name="Calibri", size=13 if dark else 10, bold=dark, color="FFFFFF" if dark else "23405A")
    cell.alignment = Alignment(wrap_text=True, vertical="center", indent=1)
    ws.row_dimensions[row].height = 26 if dark else 36


def line(ws, r, values, formats=(), inputs=(), head=False):
    for j, value in enumerate(values, 1):
        if value is None:
            continue
        cell = ws.cell(r, j, value)
        if isinstance(value, str) and (j in inputs or head):
            cell.data_type = "s"
        if j <= len(formats) and formats[j - 1]:
            cell.number_format = formats[j - 1]
        ink = "155899" if j in inputs else "173752"
        cell.font = Font(name="Calibri", size=10, bold=head, color=ink)
        if head or j in inputs or r % 2 == 0:
            fill = "DCE9F0" if head else "ECF5FF" if j in inputs else "F4F8FA"
            cell.fill = PatternFill("solid", fgColor=fill)
        cell.alignment = Alignment(
            vertical="center", wrap_text=True, horizontal="left" if j == 1 else "right"
        )
    ws.row_dimensions[r].height = 34 if head else 25


def ratio(a, b, tail=""):
    return f"=IF(AND(ISNUMBER({a}),ISNUMBER({b}),{b}>0),{a}/{b}{tail},{NA})"


def safety(wb, cfg, rev, price, anchors):
    """两个现值基准并列，不平均，不对未来目标直接打折。"""
    grid = rev.get("discounts", [0, 0.1, 0.2, 0.3, 0.4])
    if not grid or any(number(d, "discounts", floor=0) >= 1 for d in grid):
        raise ValueError("折价率须在 [0,1) 内")
    if sorted(set(grid)) != grid:
        raise ValueError("discounts 须递增且不重复")
    day = date.fromisoformat(cfg["valuation_date"]).isoformat() if "valuation_date" in cfg else "见行情来源"
    unit = cfg.get("price_currency", cfg["currency"])
    ws = sheet(
        wb,
        "安全边际",
        [27, 18, 18, 18, 18, 18],
        f"{day}  ·  {unit} / 报价单位。蓝字可改。折价以估值日价值为分母，回归空间以价格为分母。",
    )
    line(ws, 3, ["收盘价", "=" + price, "估值日", day], [None, NUM])
    line(ws, 4, ["估值依据", "每股现值", "现价折价率", "回归空间", "与首项差异", "方向"], head=True)
    for i, (name, ref) in enumerate(anchors):
        r = 5 + i
        line(
            ws,
            r,
            [
                name,
                "=" + ref,
                f"=IF(AND(ISNUMBER(B{r}),B{r}>0,B3>0),1-B3/B{r},{NA})",
                f"=IF(AND(ISNUMBER(B{r}),B{r}>0,B3>0),B{r}/B3-1,{NA})",
                ratio(f"B{r}", "$B$5", "-1") if i else None,
                f'=IF(ISNUMBER(C{r}),IF(C{r}>0,"折价",IF(C{r}<0,"溢价","持平")),{NA})',
            ],
            [None, NUM, PCT, PCT, PCT],
        )
    band(ws, 7, "按同一时点比较。若方向相反，先核对口径，再解释差异。折价档仅为算例。", 6)
    line(
        ws,
        8,
        ["假设折价率", anchors[0][0], anchors[1][0], "回到原值涨幅", "首项较现价", "次项较现价"],
        head=True,
    )
    for r, d in enumerate(grid, 9):
        line(
            ws,
            r,
            [
                d,
                *[
                    f"=IF(AND(ISNUMBER(A{r}),A{r}>=0,A{r}<1,ISNUMBER(B{k}),B{k}>0),B{k}*(1-A{r}),{NA})"
                    for k in (5, 6)
                ],
                f"=IF(AND(ISNUMBER(A{r}),A{r}>=0,A{r}<1),1/(1-A{r})-1,{NA})",
                ratio(f"B{r}", "$B$3", "-1"),
                ratio(f"C{r}", "$B$3", "-1"),
            ],
            [PCT, NUM, NUM, PCT, PCT, PCT],
            (1,),
        )
    r = 10 + len(grid)
    band(
        ws,
        r,
        "任一模型显示折价时复核流动性、再融资、潜在稀释、经营受损和重估条件。未核实项不能视为风险已排除。",
        6,
    )
    checks = rev.get("checks", {})
    fields = ("流动性", "再融资", "稀释", "经营受损", "重估条件")
    if set(checks) - set(fields):
        raise ValueError("checks 项目应为 " + "、".join(fields))
    for k, name in enumerate(fields, r + 1):
        ws.merge_cells(start_row=k, end_row=k, start_column=2, end_column=6)
        line(ws, k, [name, label(checks.get(name, "未核实"), name)], inputs=(2,))
        ws[f"B{k}"].alignment = Alignment(wrap_text=True, vertical="center")
        ws.row_dimensions[k].height = 42
    gaps = []
    for key, title in [
        ("history", "历史估值"),
        ("peers", "同口径同行"),
        ("epv", "EPV"),
        ("returns", "投资回报"),
    ]:
        if not rev.get(key):
            gaps.append(title + " · " + rev.get("gaps", {}).get(key, "未提供输入"))
    if gaps:
        band(ws, r + 7, "  /  ".join(gaps), 6)
        ws.row_dimensions[r + 7].height = 54

    refs = []
    if rev.get("epv"):
        refs.append(("零增长 EPV", "'EPV'!B15"))
    if rev.get("peers"):
        refs.append(("同行中位数", "'历史估值'!D10"))
    if rev.get("history"):
        for i in (5, 6, 7):
            window = wb["历史估值"][f"A{i}"].value
            refs.append((window + "中位数", f"'历史估值'!F{i}"))
    for i, case in enumerate(rev.get("returns", [])):
        refs.append((f"含息折现 · {case['name']}", f"'投资回报'!D{16 + 9 * i}"))
    if refs:
        band(ws, r + 9, "其他参照 · 历史样本覆盖见历史估值表。横向比较须统一时点，各项不做平均。", 6)
        line(
            ws,
            r + 10,
            ["依据", "每股参照值", "现价折价率", "回归空间", "与首项差异", "相对首项方向"],
            head=True,
        )
        for i, (title, ref) in enumerate(refs, r + 11):
            line(
                ws,
                i,
                [
                    title,
                    f"=IF(ISNUMBER({ref}),{ref},{NA})",
                    f"=IF(AND(ISNUMBER(B{i}),B{i}>0,B3>0),1-B3/B{i},{NA})",
                    f"=IF(AND(ISNUMBER(B{i}),B{i}>0,B3>0),B{i}/B3-1,{NA})",
                    ratio(f"B{i}", "$B$5", "-1"),
                    f'=IF(AND(ISNUMBER(C{i}),ISNUMBER(C5)),IF(SIGN(C{i})=SIGN(C5),"一致","有分歧"),{NA})',
                ],
                [None, NUM, PCT, PCT, PCT],
            )
            ws.row_dimensions[i].height = 44


def epv(wb, cfg, data, wacc, price):
    fields = [
        ("正常化营业利润", "ebit"),
        ("常态税率", "tax"),
        ("折旧摊销", "da"),
        ("维持性资本开支", "maintenance"),
        ("必要营运资金增加", "working_capital"),
    ]
    e, t, da, cap, wc = [number(data.get(k), k) for _, k in fields]
    if not (e > 0 and 0 <= t < 1 and min(da, cap) >= 0 and e * (1 - t) + da - cap - wc > 0):
        raise ValueError("EPV 需要正的可持续利润和现金流、有效税率以及非负的折旧和维持性开支；不满足时删掉 review.epv，在 review.gaps.epv 写明原因")
    ws = sheet(
        wb,
        "EPV",
        [32, 22, 26, 22],
        f"零增长情景 · 总额为{cfg['unit']}{cfg['currency']}，每股按 {cfg.get('price_currency', cfg['currency'])} 报价。假定盈利可维持，盈利下滑时估值还会降低。",
    )
    line(ws, 3, ["项目", "金额或比例", "维持开支变动", "每股 EPV"], head=True)
    for r, ((title, _), value) in enumerate(zip(fields, [e, t, da, cap, wc]), 4):
        line(ws, r, [title, value], [None, PCT if r == 5 else NUM], (2,))
    for r, (name, f) in enumerate(
        [
            ("资本成本", wacc),
            ("可持续企业自由现金流", "B4*(1-B5)+B6-B7-B8"),
            ("经营价值", "IF(AND(COUNT(B4:B9)=6,B4>0,B5>=0,B5<1,B6>=0,B7>=0,B9>0,B10>0),B10/B9," + NA + ")"),
            ("净债务", "汇总!B9"),
            ("其他权益扣减", "汇总!B10"),
            ("折算后股数", "汇总!B11"),
            ("每股 EPV", f"IF(AND(ISNUMBER(B11),B14>0), (B11-B12-B13)/B14,{NA})"),
            ("收盘价", price),
            ("现价高于 EPV 的部分 / 现价", f"IF(AND(ISNUMBER(B15),B15>0,B16>0),1-B15/B16,{NA})"),
        ],
        9,
    ):
        line(ws, r, [name, "=" + f], [None, PCT if r in (9, 17) else NUM])
    for r, shock in enumerate([-0.2, 0, 0.2], 4):
        line(
            ws,
            r,
            [None, None, shock, f"=IF(AND(ISNUMBER(B15),B10-B7*C{r}>0),B15-B7*C{r}/B9/B14,{NA})"],
            [None, None, PCT, NUM],
            (3,),
        )
    band(ws, 18, "差额为负表示市价低于零增长估值。差额还会受风险、利润正常化和维持开支判断影响。", 4)
    band(ws, 19, label(data.get("source"), "epv.source"), 4)
    ws.row_dimensions[19].height = 60


def samples(history, asof):
    """样本排除估值日，逐个时间窗取实际可用观测，使用并列值中点分位。"""
    points = []
    for day, multiple in history:
        dt = date.fromisoformat(day)
        if dt >= asof:
            raise ValueError("历史观测日期必须早于估值日")
        points.append((dt, number(multiple, day, positive=True)))
    points.sort()
    if len({dt for dt, _ in points}) != len(points):
        raise ValueError("历史估值日期重复")
    return points


def history_sheet(wb, rev, points):
    ws = sheet(
        wb,
        "历史估值",
        [22, 17, 16, 17, 16, 18, 18],
        f"{rev['metric']} · {rev['basis']}。按观测日期统计，分位按相等值的一半计入。估值日不进样本。",
    )
    line(ws, 3, ["估值日倍数", "='投资回报'!B8", "收盘价", "='投资回报'!B4"], [None, MULT, None, NUM])
    line(ws, 4, ["回看窗口", "首个样本", "样本数", "中位数", "当前分位", "对应价格", "较现价"], head=True)
    first, last = 12, 11 + len(points)
    asof = rev["asof"]
    for r, years in enumerate((3, 5, 10), 5):
        try:
            start = asof.replace(year=asof.year - years)
        except ValueError:
            start = asof.replace(year=asof.year - years, day=28)
        n = sum(dt > start for dt, _ in points)
        if not n:
            line(ws, r, [f"近 {years} 年", "无有效样本", 0])
            continue
        lo = last - n + 1
        ran = f"B{lo}:B{last}"
        pct = f'=IF(AND(C{r}>0,ISNUMBER(B3),B3>0),(COUNTIF({ran},"<"&B3)+COUNTIF({ran},"="&B3)/2)/C{r},{NA})'
        dates = [start, *(dt for dt, _ in points[-n:]), asof]
        short = any((b - a).days > 92 for a, b in pairwise(dates)) or n < years * 4
        line(
            ws,
            r,
            [
                f"近 {years} 年" + ("（样本短）" if short else ""),
                points[lo - first][0].isoformat(),
                f"=COUNT({ran})",
                f"=MEDIAN({ran})",
                pct,
                f"=(D{r}*'投资回报'!B5-'投资回报'!B6)/'投资回报'!B7",
                ratio(f"F{r}", "D3", "-1"),
            ],
            [None, None, None, MULT, PCT, NUM, PCT],
        )
    band(
        ws,
        8,
        "短样本只作参照。对应价格仅替换倍数，维持当前经营指标、净债务和股数。更新估值日或样本日期后需重跑。",
        7,
    )
    band(ws, 9, rev["source"], 7)
    line(ws, 11, ["观测日期", "历史倍数", None, "同行", "同口径倍数"], head=True)
    for r, (dt, m) in enumerate(points, first):
        line(ws, r, [dt.isoformat(), m], [None, MULT], (2,))
    peers = rev.get("peers", {})
    if peers:
        for r, (peer, m) in enumerate(peers.items(), first):
            line(ws, r, [None, None, None, peer, number(m, peer, positive=True)], [None] * 4 + [MULT], (4, 5))
        line(
            ws,
            10,
            [
                "同行中位数",
                f"=MEDIAN(E{first}:E{r})",
                "对应价格",
                "=(B10*'投资回报'!B5-'投资回报'!B6)/'投资回报'!B7",
                "较现价",
                ratio("D10", "D3", "-1"),
            ],
            [None, MULT, None, NUM, None, PCT],
        )


def return_inputs(a, enterprise):
    years = number(a.get("years"), "years", positive=True)
    end = number(a.get("end"), "end", positive=True)
    claims = number(a.get("claims") if enterprise else a.get("claims", 0), "claims")
    if not enterprise and claims:
        raise ValueError("股权倍数不能再减净债务")
    change = number(a.get("share_change"), "share_change")
    if change <= -1:
        raise ValueError("总股数变动必须大于 -100%")
    div = number(a.get("dividends"), "dividends", floor=0)
    multiple = number(a.get("multiple"), "multiple", positive=True)
    return years, end, claims, change, div, multiple


def returns_sheet(wb, rev, price, shares, claims, cfg):
    """按顺序替换经营指标、倍数、权益扣减和股数。各项贡献均以期初价格为分母。"""
    ev = rev["metric"] in EV
    ws = sheet(
        wb,
        "投资回报",
        [25, 18, 18, 18, 18, 18, 18, 18, 18],
        f"{rev['metric']} · {rev['basis']}。经营指标按全公司{cfg['unit']}{cfg['currency']}计。每股按 {cfg.get('price_currency', cfg['currency'])} 报价。股息留存现金，不再投资。",
    )
    line(ws, 3, ["估值日", rev["asof"].isoformat()])
    for r, (name, x, fmt) in enumerate(
        [
            ("收盘价", "=" + price, NUM),
            ("基期指标总额", rev["base"], NUM),
            ("净债务等扣减", "=" + claims if ev else 0, NUM),
            ("折算后股数", "=" + shares, NUM),
            ("当前倍数", f"=IF(AND(B4>0,B5>0,B7>0,B4*B7+B6>0),(B4*B7+B6)/B5,{NA})", MULT),
        ],
        4,
    ):
        line(ws, r, [name, x], [None, fmt], (2,) if r == 5 else ())
    band(ws, 9, rev["source"], 9)
    cases = rev.get("returns", [])
    if not cases:
        band(
            ws,
            10,
            "仅核算当前倍数。" + rev.get("gaps", {}).get("returns", "持有期预测缺失，未算年化回报。"),
            9,
        )
        return
    ke = number(rev.get("equity_rate"), "equity_rate", positive=True)
    req = rev.get("required_return")
    if req is not None:
        number(req, "required_return", positive=True)
    line(ws, 10, ["股权折现率", ke, "要求年化", req if req is not None else "=B10"], [None, PCT, None, PCT], (2, 4) if req is not None else (2,))
    for i, case in enumerate(cases):
        if not isinstance(case, dict):
            raise TypeError("returns 中每项须为对象")
        y, end, debt, change, div, multiple = return_inputs(case, ev)
        if end * multiple <= debt:
            raise ValueError("期末普通股价值非正，请改做偿付和融资压力测试")
        r = 12 + 9 * i
        band(ws, r, label(case.get("name"), "returns.name"), 9, dark=True)
        line(
            ws,
            r + 1,
            ["持有年数", "期末总额", "期末倍数", "期末扣减", "总股数变动", "累计每股股息", "期末股数"],
            head=True,
        )
        a = r + 2
        line(
            ws,
            a,
            [y, end, multiple, debt, change, div, f"=B7*(1+E{a})"],
            [NUM, NUM, MULT, NUM, PCT, NUM, NUM],
            (1, 2, 3, 4, 5, 6) if ev else (1, 2, 3, 5, 6),
        )
        b, c = a + 2, a + 4
        line(
            ws,
            b - 1,
            ["倍数法期末股价", "含息总回报", "倍数法年化", "含息折现值", "倍数不变年化", "盈亏平衡倍数", "回报核对", "达标买入价", "达标退出倍数"],
            head=True,
        )
        # 期末股价不含股息。累计股息在持有期内以零利率留存到期末。
        valid = f"AND(COUNT(A{a}:F{a})=6,A{a}>0,B{a}>0,C{a}>0,G{a}>0,F{a}>=0,B{a}*C{a}>D{a},B4>0,B5>0,B7>0,ISNUMBER(B8))"
        line(
            ws,
            b,
            [
                f"=IF({valid},(B{a}*C{a}-D{a})/G{a},{NA})",
                f"=IF(ISNUMBER(A{b}),(A{b}+F{a})/B4-1,{NA})",
                f"=IF(ISNUMBER(B{b}),(1+B{b})^(1/A{a})-1,{NA})",
                f"=IF(AND(ISNUMBER(A{b}),B10>0),(A{b}+F{a})/(1+B10)^A{a},{NA})",
                f"=IF(ISNUMBER(A{b}),IF(B{a}*B8>D{a},(((B{a}*B8-D{a})/G{a}+F{a})/B4)^(1/A{a})-1,{NA}),{NA})",
                f"=IF(AND(ISNUMBER(A{b}),B4>F{a},(B4-F{a})*G{a}+D{a}>0),((B4-F{a})*G{a}+D{a})/B{a},{NA})",
                f'=IF(ISNUMBER(B{b}),IF(ABS(SUM(B{c}:F{c})-B{b})<0.0000001,"一致","请复核"),{NA})',
                # 达标买入价：按要求年化折现期末价和留存股息；达标退出倍数：现价按要求年化增长到期末所需的倍数
                f"=IF(AND(ISNUMBER(A{b}),$D$10>0),(A{b}+F{a})/(1+$D$10)^A{a},{NA})",
                # 目标期末价和目标企业价值（股权倍数时即股权价值）都要为正，与回报一致性页同一判断
                f"=IF(AND(ISNUMBER(A{b}),$D$10>0,B4*(1+$D$10)^A{a}-F{a}>0,B{a}>0,(B4*(1+$D$10)^A{a}-F{a})*G{a}+D{a}>0),((B4*(1+$D$10)^A{a}-F{a})*G{a}+D{a})/B{a},{NA})",
            ],
            [NUM, PCT, PCT, NUM, PCT, MULT, None, NUM, MULT],
        )
        line(ws, c - 1, ["累计回报拆解", "经营指标", "倍数", "权益扣减", "股数", "股息", "合计"], head=True)
        terms = [
            f"(B{a}-B5)*B8/B7",
            f"B{a}*(C{a}-B8)/B7",
            f"(B6-D{a})/B7",
            f"A{b}-(B{a}*C{a}-D{a})/B7",
            f"F{a}",
        ]
        line(
            ws,
            c,
            [
                "对期初价格的贡献",
                *[f"=IF(ISNUMBER(A{b}),({x})/B4,{NA})" for x in terms],
                f"=IF(ISNUMBER(A{b}),SUM(B{c}:F{c}),{NA})",
            ],
            [None] + [PCT] * 6,
        )
        band(
            ws,
            c + 1,
            "按经营指标、倍数、权益扣减、股数、股息依次替换。盈亏平衡倍数对应累计回报为零；达标退出倍数对应要求年化（D10）。无正股价和正倍数解时标为不适用。",
            9,
        )


def add_review(wb, cfg, model, price, anchors, shares=None, wacc=None):
    """引用主模型的现价、股数、基准情景现值。旧 JSON 无须补字段。"""
    rev = cfg.get("review", {})
    if not isinstance(rev, dict):
        raise TypeError("review 须为对象")
    rev = dict(rev)
    for key in ("gaps", "checks", "peers", "epv"):
        if key in rev and not isinstance(rev[key], dict):
            raise ValueError(f"{key} 须为对象")
    for key in ("discounts", "history", "returns"):
        if key in rev and not isinstance(rev[key], list):
            raise ValueError(f"{key} 须为数组")
    if set(rev) - {
        "discounts",
        "checks",
        "gaps",
        "metric",
        "base",
        "basis",
        "source",
        "history",
        "peers",
        "epv",
        "returns",
        "equity_rate",
        "required_return",
    }:
        raise ValueError("review 字段不符合 references/valuation-review.md")
    number(cfg["price"], "price", positive=True)
    number(cfg["shares"], "shares", positive=True)
    for key, reason in rev.get("gaps", {}).items():
        if key not in {"history", "peers", "epv", "returns"} or rev.get(key):
            raise ValueError(f"gaps 请仅填写未使用的模块：{key}")
        label(reason, key)
    if rev.get("epv"):
        if model != "dcf":
            raise ValueError("EPV 仅适用于有可持续利润的非金融普通企业")
        if wb.worksheets[1 + len(cfg["scenarios"]) // 2]["B1"].value <= 0:
            raise ValueError("EPV 折现率必须为正")
        epv(wb, cfg, rev["epv"], wacc, price)
    if (
        not any(rev.get(k) for k in ("history", "returns", "peers"))
        and "metric" not in rev
        and "base" not in rev
    ):
        return safety(wb, cfg, rev, price, anchors)
    allowed = {
        "dcf": EV | {"P/E", "P/S", "P/B"},
        "financials": {"P/B", "P/TBV", "P/E"},
        "reit": {"P/FFO", "P/AFFO"},
        "rnpv": set(),
    }
    if rev.get("metric") not in allowed[model]:
        raise ValueError(f"{model} 不适用该倍数")
    rev["asof"] = date.fromisoformat(label(cfg.get("valuation_date"), "valuation_date"))
    number(rev.get("base"), "base", positive=True)
    for key in ["basis", "source"]:
        label(rev.get(key), key)
    if rev["metric"] in EV:
        number(
            cfg["price"] * wb["汇总"]["B11"].value + cfg["net_debt"] + cfg.get("other_claims", 0),
            "企业价值",
            positive=True,
        )
    returns_sheet(wb, rev, price, shares, "汇总!B9+汇总!B10", cfg)
    if rev.get("history") or rev.get("peers"):
        history_sheet(wb, rev, samples(rev.get("history", []), rev["asof"]))
    safety(wb, cfg, rev, price, anchors)
