import baostock as bs
import pandas as pd
import time
import multiprocessing
import os
from datetime import datetime, timedelta

# ==================== 辅助函数 ====================

def get_zt_limit(symbol):
    """根据代码判断涨停板幅度 (20% 或 10%)"""
    if symbol.startswith("sz.300") or symbol.startswith("sh.688"):
        return 0.195
    return 0.095

def get_recent_trading_day():
    """获取一个绝对安全的已收盘交易日，用于查询股票列表"""
    today = datetime.now()
    offset = 1 
    if today.weekday() == 0:       # 周一
        offset = 3
    elif today.weekday() == 6:     # 周日
        offset = 2
    target_date = today - timedelta(days=offset)
    return target_date.strftime('%Y-%m-%d')


# ==================== 子进程工作函数 ====================

def process_stock_chunk(stock_chunk):
    """
    子进程核心任务：加入了断线重连与进度汇报机制
    """
    pid = os.getpid() # 获取当前进程ID，方便打印日志
    bs.login()
    
    results = []
    total_stocks = len(stock_chunk)
    end_date = datetime.now().strftime('%Y-%m-%d')
    start_date = (datetime.now() - timedelta(days=30)).strftime('%Y-%m-%d')

    for idx, stock in enumerate(stock_chunk):
        symbol = stock['code']
        name = stock['code_name']
        
        # --- 进度打印机制 ---
        # 每处理 50 只股票，或者处理到最后一只时，打印一次进度
        if (idx + 1) % 50 == 0 or (idx + 1) == total_stocks:
            progress = (idx + 1) / total_stocks * 100
            print(f"[进程 {pid}] 扫描进度: {idx + 1}/{total_stocks} ({progress:.1f}%)")

        # --- 断线重连机制 ---
        data_list = []
        fetch_success = False
        
        for attempt in range(3): # 最多重试 3 次
            try:
                rs_hist = bs.query_history_k_data_plus(
                    symbol,
                    "date,code,close,preclose,volume,pctChg",
                    start_date=start_date, end_date=end_date,
                    frequency="d", adjustflag="2"
                )
                
                if rs_hist.error_code == '0':
                    # 数据获取成功
                    while (rs_hist.error_code == '0') & rs_hist.next():
                        data_list.append(rs_hist.get_row_data())
                    fetch_success = True
                    break # 成功跳出重试循环
                else:
                    # 错误码不为 0，说明可能被踢出，执行重连
                    bs.logout()
                    time.sleep(1) # 停顿1秒再重连
                    bs.login()
            except Exception as e:
                # 捕获其他网络异常
                bs.logout()
                time.sleep(1)
                bs.login()
                
        # 如果重试 3 次仍然失败，或者上市天数不足 7 天，跳过这只股票
        if not fetch_success or len(data_list) < 7:
            continue

        # --- 数据处理与计算 ---
        try:
            df_hist = pd.DataFrame(data_list, columns=rs_hist.fields)
            df_hist['close'] = pd.to_numeric(df_hist['close'])
            df_hist['preclose'] = pd.to_numeric(df_hist['preclose'])
            df_hist['volume'] = pd.to_numeric(df_hist['volume'])
            df_hist['pctChg'] = pd.to_numeric(df_hist['pctChg']) / 100
            
            df_hist['MA5'] = df_hist['close'].rolling(window=5).mean()
            df_hist['Vol_MA5'] = df_hist['volume'].rolling(window=5).mean()
            
            curr = df_hist.iloc[-1]
            prev = df_hist.iloc[-2]

            # --- 逻辑判定 ---
            zt_ratio = get_zt_limit(symbol)
            cond_zt = (curr['pctChg'] >= zt_ratio) and (prev['pctChg'] < zt_ratio)
            cond_ma5 = (curr['close'] > curr['MA5']) and (prev['close'] <= prev['MA5'])
            cond_vol = (curr['volume'] > (prev['Vol_MA5'] * 2)) if prev['Vol_MA5'] > 0 else False

            if cond_zt and cond_ma5 and cond_vol:
                print(f"🌟 [进程 {pid}] 发现目标 -> {symbol} {name}")
                results.append({
                    "代码": symbol,
                    "名称": name,
                    "收盘价": round(curr['close'], 2),
                    "今日涨幅(%)": round(curr['pctChg'] * 100, 2),
                    "成交量倍数": round(curr['volume'] / prev['Vol_MA5'], 2),
                    "交易日期": curr['date']
                })
        except Exception as e:
            # 防止单只股票的计算错误导致进程崩溃
            continue

    bs.logout()
    return results


# ==================== 主进程调度 ====================

def run_multiprocess_screener():
    print("=== 开始全市场多进程选股 (含重连防护) ===")
    start_time = time.time()

    bs.login()
    query_date = get_recent_trading_day()
    rs_stocks = bs.query_all_stock(day=query_date)
    stock_list = []
    while (rs_stocks.error_code == '0') & rs_stocks.next():
        stock_list.append(rs_stocks.get_row_data())
    bs.logout() 

    df_all = pd.DataFrame(stock_list, columns=rs_stocks.fields)
    df_target = df_all[df_all['code'].str.match(r'^(sh\.6|sz\.0|sz\.3)')]
    all_stocks_dicts = df_target.to_dict('records')
    total_stocks = len(all_stocks_dicts)
    
    cpu_cores = multiprocessing.cpu_count()
    print(f"获取到 {total_stocks} 只 A 股。启动 {cpu_cores} 个子进程并发计算...")
    
    chunk_size = (total_stocks // cpu_cores) + 1
    chunks = [all_stocks_dicts[i:i + chunk_size] for i in range(0, total_stocks, chunk_size)]

    final_results = []
    with multiprocessing.Pool(processes=cpu_cores) as pool:
        list_of_results = pool.map(process_stock_chunk, chunks)
        for sub_list in list_of_results:
            final_results.extend(sub_list)

    end_time = time.time()
    cost_time = round(end_time - start_time, 2)

    if final_results:
        final_df = pd.DataFrame(final_results)
        file_name = f"稳健版多进程选股结果_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx"
        final_df.to_excel(file_name, index=False)
        print(f"\n✅ 选股完成！共找到 {len(final_results)} 只符合条件的股票。")
        print(f"💾 结果已保存至: {file_name}")
    else:
        print("\n✅ 选股完成，今日无符合条件的股票。")
        
    print(f"⏱️ 全市场扫描总耗时: {cost_time} 秒")


if __name__ == "__main__":
    run_multiprocess_screener()
# 2025-03-06