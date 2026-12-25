"""将企业自由现金流 DCF 和市场倍数法对齐到同一预测期末。"""

from math import isclose

if __package__:
    from .valuation_review import EV, MULT, NA, NUM, PCT, band, col, line, number, sheet
else:
    from valuation_review import EV, MULT, NA, NUM, PCT, band, col, line, number, sheet

TAB = "回报一致性"


def holding_ev(flows, terminal, wacc, period):
    """期末刚收完本期现金流。后续流量每隔一年，末年末还收到终值。"""
    if type(period) is not int or not 1 <= period <= len(flows):
        raise ValueError("dcf_period 必须在显式预测期内，从 1 开始")
    return sum(cf / (1 + wacc) ** i for i, cf in enumerate(flows[period:], 1)) + terminal / (1 + wacc) ** (
        len(flows) - period
    )


def fill_years(cfg, first):
    """填了 dcf_period 但没填 years 时，按 DCF 的折现年数自动补上；填了就留给 match_case 校验。"""
    for case in cfg.get("review", {}).get("returns", []):
        period = case.get("dcf_period") if isinstance(case, dict) else None
        if period is not None and "years" not in case:
            if type(period) is not int or period < 1:
                raise ValueError("dcf_period 必须是从 1 开始的整数")
            case["years"] = first + period - 1


def match_case(case, scenarios, first, metric):
    name, period = case.get("dcf_scenario"), case.get("dcf_period")
    if name is None and period is None:
        return None
    if name not in scenarios:
        raise ValueError("dcf_scenario 须与情景名完全一致")
    title, n = scenarios[name]
    if type(period) is not int or not 1 <= period <= n:
        raise ValueError("dcf_period 必须在显式预测期内，从 1 开始")
    if not isclose(case["years"], first + period - 1, abs_tol=1 / 365 + 1e-10):
        raise ValueError(f"{case['name']} 持有年数应为 {first + period - 1:.6f}，请对齐 DCF 期末")
    if metric not in EV:
        number(case.get("dcf_claims"), "dcf_claims")
    elif "dcf_claims" in case:
        raise ValueError("EV 倍数共用 claims，不另填 dcf_claims")
    return "'" + title.replace("'", "''") + "'!", period, n


def write_bridge(wb, cfg, results, first):
    review = cfg.get("review", {})
    cases = review.get("returns", [])
    metric = review.get("metric")
    ws = sheet(
        wb,
        TAB,
        [25, 17, 17, 17, 17, 17, 17, 17, 18],
        "同一情景、同一预测期末。上两行只取持有期后的现金流和终值，第三行采用市场倍数。差额按市场年化减 DCF 年化计算。",
    )
    if not cases:
        reason = review.get("gaps", {}).get("returns", "未提供持有期、股数及期末扣减。")
        band(ws, 4, "无法比较。" + reason, 9)
        return
    line(
        ws,
        3,
        [
            "要求年化",
            review.get("required_return", "='投资回报'!B10"),
            "现价",
            "='投资回报'!B4",
            "口径",
            metric,
            "年化差单位",
            "百分点",
        ],
        [None, PCT, None, NUM],
        inputs=(2,) if "required_return" in review else (),
    )
    if "required_return" in review:
        number(review["required_return"], "required_return", positive=True)
    scenarios = {nm: (wb.worksheets[i + 1].title, len(p["growth"])) for i, (nm, p, _) in enumerate(results)}
    # 投资回报每组占 9 行。共用同一份期末股数、股息、经营指标和 EV 扣减。
    inv = "'投资回报'!"
    for i, case in enumerate(cases):
        r = 5 + 9 * i
        a = 14 + 9 * i
        link = match_case(case, scenarios, first, metric)
        if not link:
            band(
                ws,
                r,
                case["name"]
                + " · 未关联 DCF。请提供 dcf_scenario 与 dcf_period，不能据此声称 DCF 支持该回报。",
                9,
            )
            continue
        q, k, n = link
        c = col(k + 1)
        ent = metric in EV
        band(
            ws,
            r,
            f"{case['name']}  /  {case['dcf_scenario']}  ·  第 {k} 个预测财年末  ·  {review['basis']}",
            9,
            True,
        )
        line(
            ws,
            r + 1,
            [
                "预测财年",
                "持有年数",
                "期末指标",
                "净债务等",
                "期末股数",
                "累计每股股息",
                "市场倍数",
                "目标期末价",
                "达标退出倍数",
            ],
            head=True,
        )
        h = r + 2
        debt = f"={inv}D{a}" if ent else case["dcf_claims"]
        deduction = f"+D{h}" if ent else ""
        # FY 或财年末 TTM 的收入及经营利润可与主表交叉验证。其他指标需要外部核对。
        den = {
            "EV/Sales": f"{q}{c}13",
            "P/S": f"{q}{c}13",
            "EV/EBIT": f"{q}{c}14",
            "EV/EBITDA": f"({q}{c}14+{q}{c}13*{q}{c}10)",
        }.get(metric)
        check_den = den and review["basis"].upper() in ("TTM", "FY")
        valid = f"AND(COUNT(B{h}:G{h})=6,$D$3>0,E{h}>0,B{h}>0,C{h}>0,F{h}>=0,G{h}>0,ABS(B{h}-{q}{c}17)<=1/365+1E-10"
        if check_den:
            valid += f",ABS(C{h}-{den})<=0.0001*C{h}"
        valid += ")"
        goal = f"$D$3*(1+$B$3)^B{h}-F{h}"
        line(
            ws,
            h,
            [
                f"={q}{c}6",
                f"={inv}A{a}",
                f"={inv}B{a}",
                debt,
                f"={inv}G{a}",
                f"={inv}F{a}",
                f"={inv}C{a}",
                f"=IF(AND({valid},$B$3>0),{goal},{NA})",
                f"=IF(ISNUMBER(H{h}),IF(AND(H{h}>0,C{h}>0,H{h}*E{h}{deduction}>0),(H{h}*E{h}{deduction})/C{h},{NA}),{NA})",
            ],
            ["0", "0.000", NUM, NUM, NUM, NUM, MULT, NUM, MULT],
            inputs=() if ent else (4,),
        )
        line(
            ws,
            r + 3,
            [
                "定价方式",
                "期末企业价值",
                "期末每股价",
                "隐含倍数",
                "含息年化",
                "年化差",
                "达标买入价",
                "EV 还原差额",
                "检查",
            ],
            head=True,
        )
        market = r + 6
        for j, method in enumerate(["DCF 永续法", "DCF 退出法", "市场倍数假设"]):
            u = r + 4 + j
            if j < 2:
                t = "BC"[j]
                remain = f"SUM({q}{col(k + 2)}18:{col(n + 1)}18)+" if k < n else ""
                gross = f"({remain}{q}{t}22)*(1+{q}B1)^{q}{c}17"
                verify = f"SUM({q}B18:{c}18)+B{u}/(1+{q}B1)^{q}{c}17-{q}{t}23"
                price = f"=IF(AND({valid},B{u}>D{h}),(B{u}-D{h})/E{h},{NA})"
                ev = "=" + gross
                mult = (
                    f"=IF(ISNUMBER(C{u}),"
                    + (f"IF(B{u}>0,B{u}/C{h},{NA})" if ent else f"C{u}*E{h}/C{h}")
                    + f",{NA})"
                )
                diff = f"=IF(COUNT(E{market},E{u})=2,(E{market}-E{u})*100,{NA})"
                status = f'=IF(NOT({valid}),"口径不符",IF(NOT(ISNUMBER(C{u})),"权益非正",IF(ABS(H{u})>0.0001,"复核还原","{"EV与分母通过" if check_den else "另核分母"}")))'
            else:
                price = f"=IF({valid},{inv}A{a + 2},{NA})"
                ev = f"=IF(ISNUMBER(C{u}),C{u}*E{h}+D{h},{NA})"
                mult = f"=G{h}"
                diff = verify = None
                status = f'=IF(ISNUMBER(C{u}),IF(COUNT(E{u - 2}:E{u - 1})<2,"缺少对照",IF(OR(SIGN(E{u})<>SIGN(E{u - 2}),SIGN(E{u})<>SIGN(E{u - 1})),"回报异号","回报同号")),"检查口径")'
            ann = f"=IF(ISNUMBER(C{u}),((C{u}+F{h})/$D$3)^(1/B{h})-1,{NA})"
            bid = f"=IF(AND(ISNUMBER(C{u}),$B$3>0),(C{u}+F{h})/(1+$B$3)^B{h},{NA})"
            line(
                ws,
                u,
                [method, ev, price, mult, ann, diff, bid, "=" + verify if verify else None, status],
                [None, NUM, NUM, MULT, PCT, "+0.00;-0.00;0.00", NUM, NUM],
            )
        band(
            ws,
            r + 7,
            "达标买入价按要求年化折现期末价和留存股息。EV 还原差额应为零。另核分红、回购、融资与期末扣减。目标期末价非正时不报所需倍数。",
            9,
        )
