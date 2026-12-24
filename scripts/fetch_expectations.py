"""取一致预期、预期修正、财报 EPS 对比与财报后股价反应（yfinance）。

用法: uv run --no-project --with yfinance --with lxml python fetch_expectations.py MSFT [更多代码]
"""
import sys

import pandas as pd
import yfinance as yf

PERIODS = {"0q": "本季", "+1q": "下季", "0y": "今年", "+1y": "明年"}


def get(label, fn):
    """取一项数据；失败或为空时明确打印缺口。"""
    try:
        data = fn()
    except Exception as e:
        print(f"{label}: 无数据（{type(e).__name__}: {str(e)[:100]}）")
        return None
    if data is None or len(data) == 0:
        print(f"{label}: 无数据")
        return None
    return data


def pct(new, old):
    if pd.isna(new) or pd.isna(old) or old == 0:
        return "无"
    return f"{(new - old) / abs(old):+.1%}"


def reaction(closes, ts, close_hour=16):
    """财报前最后一个收盘价到财报后第一个收盘价的涨跌幅。

    用交易所当地时间判断：收盘时间及以后算盘后发布，否则算盘前或盘中。
    """
    days = closes.index.date
    d = ts.date()
    if ts.hour >= close_hour:
        pre, post = closes[days <= d], closes[days > d]
    else:
        pre, post = closes[days < d], closes[days >= d]
    if pre.empty or post.empty:
        return None
    return post.iloc[0] / pre.iloc[-1] - 1


def report(symbol):
    print(f"\n===== {symbol} =====")
    t = yf.Ticker(symbol)
    info = get("概况", lambda: t.info)
    if info:
        print(f"现价 {info.get('currentPrice')} {info.get('currency')}｜"
              f"市值 {info.get('marketCap')}｜财报币种 {info.get('financialCurrency')}｜"
              f"取数时间 {pd.Timestamp.now():%Y-%m-%d %H:%M}")
        if info.get("currency") != info.get("financialCurrency"):
            print("注意：股价币种与财报币种不同，先换算再算倍数")

    for label, fn in (("EPS 一致预期", lambda: t.earnings_estimate),
                      ("收入一致预期", lambda: t.revenue_estimate)):
        est = get(label, fn)
        if est is None:
            continue
        print(f"\n[{label}]")
        for p, r in est.iterrows():
            n = r["numberOfAnalysts"]
            avg = r["avg"]
            if pd.isna(avg):
                print(f"{PERIODS.get(p, p)}: 无数据")
                continue
            width = (r["high"] - r["low"]) / abs(avg) if avg else float("nan")
            flags = [s for s, on in (("区间宽", width > 0.15), ("覆盖少", n < 5)) if on]
            print(f"{PERIODS.get(p, p)}: {avg:,.2f}（{r['low']:,.2f}–{r['high']:,.2f}，"
                  f"宽度 {width:.0%}，{n:.0f} 人）{r.get('currency', '币种未知')} {' '.join(flags)}")

    trend = get("EPS 预期修正", lambda: t.eps_trend)
    if trend is not None:
        print("\n[EPS 预期修正]")
        for p, r in trend.iterrows():
            print(f"{PERIODS.get(p, p)}: 现 {r['current']:.2f}｜30 天 {pct(r['current'], r['30daysAgo'])}"
                  f"｜90 天 {pct(r['current'], r['90daysAgo'])}")
    rev = get("修正次数", lambda: t.eps_revisions)
    if rev is not None:
        for p, r in rev.iterrows():
            print(f"{PERIODS.get(p, p)}: 近 30 天上调 {r['upLast30days']}，下调 {r['downLast30days']}")

    dates = get("财报日期", lambda: t.get_earnings_dates(limit=12))
    if dates is None:
        return
    done = dates[dates["Reported EPS"].notna()].sort_index(ascending=False).head(5)
    if done.empty:
        print("财报日期: 没有已公布的记录")
        return
    hist = get("股价历史", lambda: t.history(
        start=(done.index[-1] - pd.Timedelta(days=15)).date()))
    closes = None if hist is None else hist["Close"].dropna()
    print("\n[最近财报]（日期为交易所当地时间）")
    moves = []
    close_hour = 15 if symbol.upper().endswith((".SS", ".SZ")) else 16  # A 股 15:00 收盘
    for ts, r in done.iterrows():
        if closes is not None:
            ts = ts.tz_convert(closes.index.tz)
        m = None if closes is None else reaction(closes, ts, close_hour)
        moves.append(m)
        print(f"{ts:%Y-%m-%d %H:%M}: 实际 {r['Reported EPS']}，预期 {r['EPS Estimate']}，"
              f"差 {pct(r['Reported EPS'], r['EPS Estimate'])}，"
              f"股价 {'无数据' if m is None else f'{m:+.1%}'}")
    prior = [abs(m) for m in moves[1:] if m is not None]
    if moves[0] is not None and prior:
        print(f"最近一次 {moves[0]:+.1%}，此前 {len(prior)} 次平均绝对波动 {sum(prior) / len(prior):.1%}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        sys.exit(__doc__)
    for s in sys.argv[1:]:
        report(s)
