"""
stock_fetcher.py
────────────────
抓取港股 / A股 / 美股数据并导出到 Excel 文件。
数据源：Alpha Vantage（免费 API key，日本/海外可正常访问）

免费限额：25 次/天，每分钟 5 次
港股代码示例：0005.HK / 9988.HK（Yahoo 格式，自动转换）
A股代码示例： 600519.SS / 000858.SZ（自动转换）
美股代码示例：AAPL / MSFT

依赖安装：
    pip install requests openpyxl

运行方式：
    python stock_fetcher.py --key YOUR_API_KEY
    python stock_fetcher.py --key YOUR_API_KEY 0005.HK 9988.HK 600519.SS
    python stock_fetcher.py --key YOUR_API_KEY --output my_data.xlsx

也可以把 API key 写入环境变量，之后就不用每次加 --key：
    export AV_API_KEY=YOUR_API_KEY   # Mac/Linux
    set AV_API_KEY=YOUR_API_KEY      # Windows
    python stock_fetcher.py
"""

import os
import sys
import time
import argparse
import datetime
import requests
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# ── 默认股票列表 ───────────────────────────────────────────────
DEFAULT_TICKERS = ["600519.SS", "000858.SZ", "601318.SS", "000001.SZ", "600036.SS"]

# ── 列定义 ─────────────────────────────────────────────────────
COLUMNS = [
    ("股票代码",         16),
    ("股票名称",         24),
    ("最新收盘价",       14),
    ("货币",              8),
    ("前一交易日收盘价", 18),
    ("涨跌幅 (%)",       13),
    ("成交量",           18),
    ("市值",             22),
    ("数据日期",         14),
    ("状态 / 错误信息",  38),
]

CLR_HEADER_BG = "1F3864"
CLR_HEADER_FG = "FFFFFF"
CLR_ROW_ODD   = "EBF3FB"
CLR_ROW_EVEN  = "FFFFFF"
CLR_ERROR_BG  = "FCE4D6"
CLR_UP        = "375623"
CLR_DOWN      = "C00000"
CLR_TITLE_BG  = "2E75B6"

AV_BASE = "https://www.alphavantage.co/query"


# ══════════════════════════════════════════════════════════════
# 代码格式转换
# ══════════════════════════════════════════════════════════════

def to_av_symbol(symbol: str) -> tuple:
    """
    将用户输入的代码转成 Alpha Vantage 格式，返回 (av_symbol, currency)。
    0005.HK  → ("0005.HKG", "HKD")
    9988.HK  → ("9988.HKG", "HKD")
    600519.SS → ("600519.SHH", "CNY")
    000858.SZ → ("000858.SHZ", "CNY")
    AAPL     → ("AAPL", "USD")
    """
    s = symbol.upper()
    if s.endswith(".HK"):
        return s.replace(".HK", ".HKG"), "HKD"
    if s.endswith(".SS"):
        return s.replace(".SS", ".SHH"), "CNY"
    if s.endswith(".SZ"):
        return s.replace(".SZ", ".SHZ"), "CNY"
    return s, "USD"


# ══════════════════════════════════════════════════════════════
# 数据抓取（Alpha Vantage GLOBAL_QUOTE）
# ══════════════════════════════════════════════════════════════

def fetch_one(symbol: str, api_key: str) -> dict:
    row = _empty_row(symbol)
    av_sym, currency = to_av_symbol(symbol)
    row["货币"] = currency

    try:
        # ── 实时报价（含最新价、前收、涨跌幅、成交量）──────────
        params = {
            "function": "GLOBAL_QUOTE",
            "symbol": av_sym,
            "apikey": api_key,
        }
        resp = requests.get(AV_BASE, params=params, timeout=15)
        resp.raise_for_status()
        data = resp.json()

        if "Note" in data:
            raise ValueError("已达每分钟请求上限（5次/分钟），请稍候再试")
        if "Information" in data:
            raise ValueError("已达每日请求上限（25次/天）")

        quote = data.get("Global Quote", {})
        if not quote or not quote.get("05. price"):
            raise ValueError(f"未找到行情数据（代码可能有误：{av_sym}）")

        last_close = float(quote["05. price"])
        prev_close = float(quote["08. previous close"])
        change_pct = float(quote["10. change percent"].replace("%", ""))

        row["最新收盘价"]       = last_close
        row["前一交易日收盘价"] = prev_close
        row["涨跌幅 (%)"]       = change_pct
        row["成交量"]           = int(quote["06. volume"])
        row["数据日期"]         = quote.get("07. latest trading day", "")

        # ── 公司名称 + 市值（OVERVIEW 接口）────────────────────
        # 注意：此接口仅支持美股，港股/A股会返回空，静默跳过
        ov_params = {
            "function": "OVERVIEW",
            "symbol": av_sym,
            "apikey": api_key,
        }
        ov_resp = requests.get(AV_BASE, params=ov_params, timeout=15)
        ov_data = ov_resp.json() if ov_resp.ok else {}

        row["股票名称"] = ov_data.get("Name") or symbol
        mc = ov_data.get("MarketCapitalization")
        row["市值"] = int(mc) if mc and mc != "None" else None

        row["状态 / 错误信息"] = "OK"

    except Exception as exc:
        row["状态 / 错误信息"] = f"ERROR: {exc}"

    return row


def fetch_all(tickers: list, api_key: str) -> list:
    results = []
    total = len(tickers)
    for i, sym in enumerate(tickers):
        sym = sym.strip().upper()
        if not sym:
            continue
        print(f"  → 抓取 {sym} ({i+1}/{total}) …", end=" ", flush=True)
        row = fetch_one(sym, api_key)
        print("✓" if row["状态 / 错误信息"] == "OK" else f"✗ {row['状态 / 错误信息']}")
        results.append(row)

        # 免费版限速：每分钟最多 5 次请求（每只股票调用 2 次接口）
        # 每只之间等待 13 秒，确保不超限
        if i < total - 1:
            wait = 13
            print(f"     （等待 {wait}s 避免超出频率限制…）")
            time.sleep(wait)

    return results


def _empty_row(sym):
    return {
        "股票代码": sym, "股票名称": "", "最新收盘价": None,
        "货币": "", "前一交易日收盘价": None, "涨跌幅 (%)": None,
        "成交量": None, "市值": None, "数据日期": "",
        "状态 / 错误信息": "OK",
    }


# ══════════════════════════════════════════════════════════════
# Excel 输出
# ══════════════════════════════════════════════════════════════

def _thin_border():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)

def _fill(color):
    return PatternFill("solid", fgColor=color)


def write_excel(rows, output_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "股票数据"

    col_names  = [c[0] for c in COLUMNS]
    col_widths = [c[1] for c in COLUMNS]

    # 第 1 行：大标题
    now_str = datetime.datetime.now().strftime("%Y-%m-%d %H:%M")
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(COLUMNS))
    tc = ws.cell(row=1, column=1, value=f"股票数据快照　|　生成时间：{now_str}")
    tc.font      = Font(name="Arial", bold=True, size=13, color=CLR_HEADER_FG)
    tc.fill      = _fill(CLR_TITLE_BG)
    tc.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    # 第 2 行：列标题
    for ci, (name, _) in enumerate(COLUMNS, start=1):
        c = ws.cell(row=2, column=ci, value=name)
        c.font      = Font(name="Arial", bold=True, size=10, color=CLR_HEADER_FG)
        c.fill      = _fill(CLR_HEADER_BG)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border    = _thin_border()
    ws.row_dimensions[2].height = 22

    # 数据行
    for ri, row in enumerate(rows, start=1):
        er       = ri + 2
        is_error = row["状态 / 错误信息"] != "OK"
        bg       = CLR_ERROR_BG if is_error else (CLR_ROW_ODD if ri % 2 else CLR_ROW_EVEN)

        values = [
            row["股票代码"], row["股票名称"], row["最新收盘价"], row["货币"],
            row["前一交易日收盘价"], row["涨跌幅 (%)"], row["成交量"],
            row["市值"], row["数据日期"], row["状态 / 错误信息"],
        ]

        for ci, val in enumerate(values, start=1):
            c = ws.cell(row=er, column=ci, value=val)
            c.fill      = _fill(bg)
            c.border    = _thin_border()
            c.font      = Font(name="Arial", size=10)
            c.alignment = Alignment(vertical="center")
            cn = col_names[ci - 1]

            if cn in ("最新收盘价", "前一交易日收盘价") and val is not None:
                c.number_format = "#,##0.00"
                c.alignment = Alignment(horizontal="right", vertical="center")

            elif cn == "涨跌幅 (%)" and val is not None:
                c.value         = val / 100
                c.number_format = "+0.00%;-0.00%;0.00%"
                color = CLR_UP if val > 0 else (CLR_DOWN if val < 0 else "000000")
                c.font      = Font(name="Arial", size=10, bold=True, color=color)
                c.alignment = Alignment(horizontal="right", vertical="center")

            elif cn in ("成交量", "市值") and val is not None:
                c.number_format = "#,##0"
                c.alignment = Alignment(horizontal="right", vertical="center")

            elif cn == "股票代码":
                c.font      = Font(name="Arial", size=10, bold=True)
                c.alignment = Alignment(horizontal="center", vertical="center")

            elif cn in ("货币", "数据日期"):
                c.alignment = Alignment(horizontal="center", vertical="center")

        ws.row_dimensions[er].height = 18

    # 汇总行
    sr        = len(rows) + 3
    ok_count  = sum(1 for r in rows if r["状态 / 错误信息"] == "OK")
    err_count = len(rows) - ok_count
    ws.merge_cells(start_row=sr, start_column=1, end_row=sr, end_column=len(COLUMNS))
    sc = ws.cell(row=sr, column=1,
                 value=f"共 {len(rows)} 只股票　|　成功：{ok_count}　|　失败：{err_count}")
    sc.font      = Font(name="Arial", size=9, italic=True, color="595959")
    sc.fill      = _fill("F2F2F2")
    sc.alignment = Alignment(horizontal="right", vertical="center")
    sc.border    = _thin_border()
    ws.row_dimensions[sr].height = 16

    for ci, width in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(ci)].width = width

    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:{get_column_letter(len(COLUMNS))}{len(rows) + 2}"

    wb.save(output_path)
    print(f"\n✅ Excel 文件已保存至：{output_path}")


# ══════════════════════════════════════════════════════════════
# 入口
# ══════════════════════════════════════════════════════════════

def parse_args():
    parser = argparse.ArgumentParser(
        description="抓取港股/A股/美股数据并导出为 Excel（Alpha Vantage）"
    )
    parser.add_argument("tickers", nargs="*",
                        help="股票代码，如 0005.HK 600519.SS AAPL")
    parser.add_argument("--key", "-k",
                        default=os.environ.get("AV_API_KEY", ""),
                        help="Alpha Vantage API key（或设置环境变量 AV_API_KEY）")
    parser.add_argument("--output", "-o", default="stock_data.xlsx",
                        help="输出文件名（默认：stock_data.xlsx）")
    return parser.parse_args()


def main():
    args = parse_args()

    if not args.key:
        print("❌ 请提供 API key：python stock_fetcher.py --key YOUR_KEY")
        print("   或设置环境变量：export AV_API_KEY=YOUR_KEY")
        sys.exit(1)

    tickers = args.tickers if args.tickers else DEFAULT_TICKERS
    print(f"\n📈 开始抓取 {len(tickers)} 只股票数据 …")
    print(f"   （免费版限速：每分钟 5 次，预计耗时约 {len(tickers) * 13 // 60} 分 {len(tickers) * 13 % 60} 秒）\n")

    rows = fetch_all(tickers, args.key)

    print("\n📊 正在生成 Excel 文件 …")
    write_excel(rows, args.output)


if __name__ == "__main__":
    main()