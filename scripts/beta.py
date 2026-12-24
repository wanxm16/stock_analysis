"""按固定口径算 Beta，让不同的人、不同的模型得到同一个数。

用法: uv run --no-project --with yfinance --with lxml python beta.py 代码 [指数] [截止日 YYYY-MM-DD]
默认指数：美股和 ADR 用 ^GSPC，港股 ^HSI，A 股 510300.SS（沪深 300 ETF，Yahoo 没有指数本身的历史）；其他市场要自己填，常用：加拿大 ^GSPTSE，英国 ^FTSE，日本 ^N225，德国 ^GDAXI，台湾 ^TWII，印度 ^NSEI。
口径：复权周收盘（周五）的简单回报，对指数做普通最小二乘回归，只用完整的周。
默认采用值 = 5 年周度原始 Beta × 0.67 + 0.33（Blume 调整）。其余几行用来对照。
"""
import sys
from datetime import date


def ols(x, y):
    """返回 (斜率, 标准误, R²)。"""
    n, mx, my = len(x), sum(x) / len(x), sum(y) / len(y)
    sxx = sum((a - mx) ** 2 for a in x)
    syy = sum((b - my) ** 2 for b in y)
    b = sum((a - mx) * (c - my) for a, c in zip(x, y)) / sxx
    sse = max(syy - b * b * sxx, 0)
    return b, (sse / (n - 2) / sxx) ** .5, 1 - sse / syy


def blume(b):
    return 0.67 * b + 0.33


def index_for(code):
    if code.endswith(".HK"):
        return "^HSI"
    if code.endswith((".SS", ".SZ")):
        return "510300.SS"
    if "." in code:
        raise ValueError("不认识这个市场，请在代码后面填当地宽基指数")
    return "^GSPC"


def main(code, index=None, end=None):
    import pandas as pd
    import yfinance as yf
    index, end = index or index_for(code), pd.Timestamp(end or date.today())
    get = lambda s: yf.Ticker(s).history(start=end - pd.DateOffset(years=5, days=40), end=end + pd.Timedelta(days=1), auto_adjust=True)["Close"].tz_localize(None)
    px = pd.concat([get(code), get(index)], axis=1, keys=["s", "m"]).dropna()
    if px.empty:
        raise ValueError("没有取到行情")
    print(f"{code} 对 {index}，截止 {end.date()}")
    rows = {}
    for label, freq, years, need in (("5 年周度", "W-FRI", 5, 250), ("2 年周度", "W-FRI", 2, 100), ("5 年月度", "ME", 5, 58)):
        r = px.resample(freq).last().dropna()  # 长假整周休市时，与下一周合并
        r = r[r.index <= end].pct_change().dropna()
        r = r[r.index > end - pd.DateOffset(years=years)]
        if len(r) < need:
            print(f"{label}: 只有 {len(r)} 期，样本不足")
            continue
        b, se, r2 = ols(list(r["m"]), list(r["s"]))
        rows[label] = b
        print(f"{label}: 原始 {b:.2f}（标准误 {se:.2f}，R² {r2:.2f}，{len(r)} 期）｜Blume 调整后 {blume(b):.2f}")
    if "5 年周度" in rows:
        print(f"默认采用: {blume(rows['5 年周度']):.2f}")
    else:
        print("默认采用: 5 年样本不足，改用行业 Beta，并写明")


if __name__ == "__main__":
    if not 2 <= len(sys.argv) <= 4:
        sys.exit(__doc__)
    main(*sys.argv[1:])
