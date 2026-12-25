"""把事实核查记录写进估值 Excel 的“核查”工作表，并检查记录是否完整。

用法: uv run --no-project --with openpyxl python add_checks.py 核查.json 估值.xlsx
重跑估值脚本会覆盖 Excel，要再跑一次本脚本。

输入示例（虚构）:
[
  {"type": "日期", "claim": "首席执行官 3 月 5 日离任", "draft": "3 月 4 日", "source": "公司公告，3 月 5 日",
   "link": "https://example.com/a", "found": "公告日期栏为 March 5", "result": "已改正"},
  {"type": "金额", "claim": "收购付款 30 亿", "draft": "30 亿", "source": "年报现金流量表第 60 页",
   "link": "https://example.com/b", "found": "Acquisitions (3,000)", "result": "一致"}
]
type    日期 | 人事治理 | 金额 | 利润口径 | 股价高低点 | 未披露 | 历史分位和同行 | EPV 与安全边际 | 持有回报和压力测试 | 其他
found   原文里的字句或数字；“未披露”类写查过哪几份文件
result  一致 | 已改正 | 未能核实。“一致”的可以不填 draft；“未能核实”的可以不填 link，但正文里要标出来或删掉
"""
import json
import sys

CORE_TYPES = ("日期", "人事治理", "金额", "利润口径", "股价高低点", "未披露")
TYPES = CORE_TYPES + ("历史分位和同行", "EPV 与安全边际", "持有回报和压力测试", "其他")
RESULTS = ("一致", "已改正", "未能核实")
COLS = (("type", "类型", 22), ("claim", "正文说法（定稿）", 40), ("draft", "初稿写法", 24), ("source", "核对的原始文件", 32),
        ("link", "链接", 36), ("found", "原文怎么写", 40), ("result", "结果", 12))


def check(rows):
    if not isinstance(rows, list) or not rows:
        raise ValueError("核查记录是空的")
    for i, r in enumerate(rows, 1):
        skip = {"未能核实": "link", "一致": "draft"}.get(r.get("result"))
        need = [k for k, _, _ in COLS if k != skip]
        lack = [k for k in need if not str(r.get(k, "")).strip()]
        if lack:
            raise ValueError(f"第 {i} 条缺少 {lack}")
        if r["type"] not in TYPES:
            raise ValueError(f"第 {i} 条 type 应为 {TYPES} 之一")
        if r["result"] not in RESULTS:
            raise ValueError(f"第 {i} 条 result 应为 {RESULTS} 之一")


def main(src, dst):
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter as L
    with open(src, encoding="utf-8") as file:
        rows = json.load(file)
    check(rows)
    wb = load_workbook(dst)
    if "核查" in wb.sheetnames:
        del wb["核查"]
    ws = wb.create_sheet("核查")
    for j, (_, h, w) in enumerate(COLS, 1):
        c = ws.cell(1, j, h)
        c.font, c.fill = Font(bold=True), PatternFill("solid", fgColor="EAF1FB")
        ws.column_dimensions[L(j)].width = w
    for i, r in enumerate(rows, 2):
        for j, (k, _, _) in enumerate(COLS, 1):
            c = ws.cell(i, j, str(r.get(k, "")))
            c.data_type = "s"  # 原文以等号开头时不当公式
            c.alignment = Alignment(wrap_text=True, vertical="top")
    ws.freeze_panes = "A2"
    wb.save(dst)
    print(f"共核查 {len(rows)} 条：" + "，".join(f"{x} {sum(r['result'] == x for r in rows)}" for x in RESULTS))
    none = [t for t in CORE_TYPES if all(r["type"] != t for r in rows)]
    if none:
        print("注意：这些类型没有记录，确认正文里确实没有这类说法：" + "、".join(none))
    for r in rows:
        if r["result"] == "未能核实":
            print("未能核实，正文要标出或删掉：" + r["claim"])


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2])
