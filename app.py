import streamlit as st
import yfinance as yf
import pandas as pd
import numpy as np
import warnings
import logging
import os
import pickle
import time
from datetime import datetime
from dateutil.relativedelta import relativedelta
import xlsxwriter

# =========================================================
# SILENCE NOISE & CONFIG
# =========================================================
warnings.simplefilter("ignore")
logging.getLogger("yfinance").setLevel(logging.CRITICAL)
st.set_page_config(page_title="Quant Backtest Suite", layout="wide")

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
OUTPUT_DIR = os.path.join(SCRIPT_DIR, "outputs")
os.makedirs(OUTPUT_DIR, exist_ok=True)

# --- STRATEGY 1 (SWING) FILES ---
UNIVERSE_FILE = os.path.join(SCRIPT_DIR, "monthly_universe_main.csv")
UNIQUE_STOCKS_FILE = os.path.join(SCRIPT_DIR, "unique_stocks_main.csv")
PHASE1_OUTPUT = os.path.join(OUTPUT_DIR, "phase1_breakout_returns.csv")
PHASE2_OUTPUT = os.path.join(OUTPUT_DIR, "phase2_target_list.csv")
PHASE3_OUTPUT = os.path.join(OUTPUT_DIR, "phase3_momentum_confirmed.csv")
PHASE4_OUTPUT = os.path.join(OUTPUT_DIR, "phase4_best_per_stock.csv")
PHASE5_OUTPUT = os.path.join(OUTPUT_DIR, "phase5_portfolio_matrix.xlsx")

# --- STRATEGY 2 (FUNDAMENTAL) FILES ---
INPUT_BASE_FILE = os.path.join(SCRIPT_DIR, 'SECTOR.xlsx')
INPUT_SCREENER_FILE = os.path.join(SCRIPT_DIR, 'Screener_industries.csv')
INPUT_TIJORI_FILE = os.path.join(SCRIPT_DIR, 'Tijori_industries.xlsx')
INTERMEDIATE_MARKET_CAP_FILE = os.path.join(OUTPUT_DIR, 'merged_historical_data.xlsx')
MASTER_CSV = os.path.join(OUTPUT_DIR, 'merged_stocks_data.csv')
CACHE_FILE = os.path.join(OUTPUT_DIR, 'stocks_cache.pkl')
FINAL_BACKTEST_FILE = os.path.join(OUTPUT_DIR, 'fully_enriched_backtest.csv')
FUNDAMENTALS_EXCEL = os.path.join(SCRIPT_DIR, 'OPERATING PROFIT.xlsx')
PORTFOLIO_SL_OUTPUT = os.path.join(OUTPUT_DIR, 'portfolio_matrix_v2.xlsx')
PORTFOLIO_NO_SL_OUTPUT = os.path.join(OUTPUT_DIR, 'portfolio_matrix_no_sl.xlsx')

MANUAL_SPLITS = {
    'GMDCLTD.NS': {'ex_date': '2007-11', 'ratio': 5.0},
    'VOLTAS.NS':  {'ex_date': '2006-09', 'ratio': 10.0},
    'CGPOWER.NS': {'ex_date': '2006-08', 'ratio': 5.0},
    'BALRAMCHIN.NS': {'ex_date': '2005-03', 'ratio': 10.0}
}
TARGET_PERIODS = {
    '2012-02': ('2012-02-01', '2012-03-01'), '2016-06': ('2016-06-01', '2016-07-01'),
    '2020-03': ('2020-03-01', '2020-04-01'), '2022-06': ('2022-06-01', '2022-07-01'),
    '2025-02': ('2025-02-01', '2025-03-01'),
}

# =========================================================
# HELPER FUNCTIONS (SHARED & STRAT 1)
# =========================================================
def normalize_symbol(symbol):
    symbol = str(symbol).strip().upper()
    if not symbol.endswith(".NS") and not symbol.endswith(".BO"): symbol += ".NS"
    return symbol

def compute_rsi(series, period=14):
    delta = series.diff()
    gain = delta.clip(lower=0); loss = -delta.clip(upper=0)
    avg_gain = gain.ewm(alpha=1/period, adjust=False).mean()
    avg_loss = loss.ewm(alpha=1/period, adjust=False).mean()
    rs = avg_gain / avg_loss
    return 100 - (100 / (1 + rs))

def momentum_score(df, t):
    def ret(months):
        if t - months < 0: return np.nan
        return (df.iloc[t]["Close"] / df.iloc[t - months]["Close"] - 1) * 100
    r3, r6, r12 = ret(3), ret(6), ret(12)
    if np.isnan(r3) or np.isnan(r6) or np.isnan(r12): return np.nan
    return 0.6 * r6 + 0.2 * r3 + 0.2 * r12

def get_momentum_sim(series, idx):
    if idx < 12: return -np.inf
    try:
        p_now = series.iloc[idx]
        def ret(m):
            if idx - m < 0: return np.nan
            return (p_now / series.iloc[idx - m] - 1) * 100
        r3, r6, r12 = ret(3), ret(6), ret(12)
        if np.isnan(r3) or np.isnan(r6) or np.isnan(r12): return -np.inf
        return 0.6 * r6 + 0.2 * r3 + 0.2 * r12
    except: return -np.inf

def backward_valid_peaks(df, t, avg_ref_price, current_close, lower_band_pct, peak_lookback):
    lower_limit = avg_ref_price * lower_band_pct; stop_limit  = current_close; valid = []
    peaks = []
    limit = t - peak_lookback
    if limit >= peak_lookback:
        for p in range(peak_lookback, limit + 1):
            if (df.iloc[p]["Close"] > df.iloc[p-peak_lookback:p]["Close"].max() and 
                df.iloc[p]["Close"] > df.iloc[p+1:p+peak_lookback+1]["Close"].max()):
                peaks.append(p)
    for p in reversed(peaks):
        price = df.iloc[p]["Close"]
        if price >= stop_limit: break 
        if price >= lower_limit: valid.append(p)
    return valid

# =========================================================
# HELPER FUNCTIONS (STRAT 2)
# =========================================================
def get_excel_lookup_year(market_buy_str):
    year, month = map(int, str(market_buy_str).split('-')[:2])
    return year if month >= 4 else year - 1

def check_fundamentals(stock_symbol, lookup_year, op_df):
    stock_symbol = str(stock_symbol).strip()
    if stock_symbol not in op_df.index: return 'no'
    stock_data = op_df.loc[stock_symbol]
    target_year_str = str(int(lookup_year))
    if target_year_str not in stock_data.index: return 'no'
    current_op = stock_data[target_year_str]
    if pd.isna(current_op): return 'no'
    past_years = [str(int(lookup_year) - i) for i in range(1, 6)]
    past_ops = [stock_data[y] for y in past_years if y in stock_data.index and pd.notna(stock_data[y])]
    if not past_ops: return 'no'
    highest_past_op = max(past_ops)
    return 'yes' if current_op > highest_past_op else 'no'

# =========================================================
# STRATEGY 1: CACHED CORE LOGIC
# =========================================================
@st.cache_data(show_spinner=False)
def run_phases_1_to_4(start_month_str, end_month_str, sell_date_fixed):
    DATA_START = "2015-01-01"; LOWER_BAND_PCT = 0.70; PEAK_LOOKBACK = 3; RSI_PERIOD = 14; MIN_BASE_MONTHS = 24
    if os.path.exists(PHASE1_OUTPUT): os.remove(PHASE1_OUTPUT)
    pd.DataFrame(columns=["Month", "Stock", "Buy_Price", "Sell_Price", "Return_%", "Base_Age", "Base_High", "RSI", "Volume"]).to_csv(PHASE1_OUTPUT, index=False)
    
    universe_df = pd.read_csv(UNIVERSE_FILE)
    universe_df.columns = universe_df.columns.str.strip()
    universe_df['Month'] = pd.to_datetime(universe_df['Month'], format='%Y-%m')
    first_app = universe_df.groupby(universe_df['NSE_Symbol'].str.strip().str.upper())['Month'].min().to_dict()
    
    unique_stocks_df = pd.read_csv(UNIQUE_STOCKS_FILE)
    unique_stocks_df.columns = unique_stocks_df.columns.str.strip()
    unique_stocks_list = unique_stocks_df['NSE_Symbol'].unique()
    scan_range = pd.date_range(start_month_str, end_month_str, freq="ME")
    status_text = st.empty()
    
    for i, raw_symbol in enumerate(unique_stocks_list):
        symbol_key = str(raw_symbol).strip().upper()
        norm_symbol = normalize_symbol(raw_symbol)
        if symbol_key not in first_app: continue
        start_tracking_date = first_app[symbol_key]
        status_text.text(f"Scanning Ticker [{i+1}/{len(unique_stocks_list)}]: {norm_symbol}")
        try: df_full = yf.download(norm_symbol, start=DATA_START, auto_adjust=False, progress=False)
        except: continue
        if df_full is None or df_full.empty: continue
        if isinstance(df_full.columns, pd.MultiIndex): df_full.columns = df_full.columns.get_level_values(0)
        try: df_resampled = df_full.resample("ME").agg({"Open": "first", "High": "max", "Low": "min", "Close": "last", "Volume": "sum"}).dropna()
        except: continue
        if len(df_resampled) < MIN_BASE_MONTHS: continue
        df_resampled["RSI"] = compute_rsi(df_resampled["Close"], RSI_PERIOD)
        df_resampled["Turnover"] = df_resampled["Close"] * df_resampled["Volume"]
        
        stock_results = []
        for current_month in scan_range:
            if current_month < start_tracking_date or current_month not in df_resampled.index: continue
            t = df_resampled.index.get_loc(current_month)
            if t < MIN_BASE_MONTHS: continue
            price = df_resampled.iloc[t]["Close"]; high_price = df_resampled.iloc[t]["High"]
            prev_close = df_resampled.iloc[t-1]["Close"]; current_open = df_resampled.iloc[t]["Open"]
            if not (65 < df_resampled.iloc[t]["RSI"] < 87) or df_resampled.iloc[t]["Turnover"] <= 20000000: continue
            peaks = backward_valid_peaks(df_resampled, t, current_open, price, LOWER_BAND_PCT, PEAK_LOOKBACK)
            if len(peaks) < 2: continue
            base_start_idx = min(peaks)
            if (t - base_start_idx) < MIN_BASE_MONTHS: continue
            max_base_close = df_resampled.iloc[base_start_idx:t]["Close"].max()
            if high_price <= max_base_close: continue 
            buy_price = max(df_resampled.iloc[t]["Open"], max_base_close)
            sell_price = np.nan
            try:
                idx_loc = df_full.index.get_indexer([pd.to_datetime(sell_date_fixed)], method='nearest')[0]
                if idx_loc != -1: sell_price = df_full.iloc[idx_loc]["Close"]
            except: pass
            pct_return = ((sell_price / buy_price) - 1) * 100 if not np.isnan(sell_price) else np.nan
            stock_results.append({"Month": current_month.strftime("%Y-%m"), "Stock": norm_symbol, "Buy_Price": buy_price, "Sell_Price": sell_price, "Return_%": pct_return, "Base_Age": t - base_start_idx, "Base_High": max_base_close, "RSI": df_resampled.iloc[t]["RSI"], "Volume": df_resampled.iloc[t]["Volume"]})
        if stock_results: pd.DataFrame(stock_results).to_csv(PHASE1_OUTPUT, mode='a', header=False, index=False)
            
    status_text.empty()
    df = pd.read_csv(PHASE1_OUTPUT)
    if not df.empty and 'Month' in df.columns: df[['Month', 'Stock']].to_csv(PHASE2_OUTPUT, index=False)
    else: pd.DataFrame(columns=['Month', 'Stock']).to_csv(PHASE2_OUTPUT, index=False)

    targets = pd.read_csv(PHASE2_OUTPUT, sep=None, engine="python")
    targets.columns = targets.columns.str.lower().str.strip().str.replace('\ufeff','')
    if targets.empty: return False
    targets["month"] = pd.to_datetime(targets["month"]) + pd.offsets.MonthEnd(0)
    final_results = []
    
    for idx, row in targets.iterrows():
        symbol = normalize_symbol(row["stock"]); month  = row["month"]
        try:
            df_daily = yf.download(symbol, start=DATA_START, auto_adjust=False, progress=False)
            if isinstance(df_daily.columns, pd.MultiIndex): df_daily.columns = df_daily.columns.get_level_values(0)
            df_full = df_daily.resample("ME").agg({"Open": "first", "High": "max", "Low": "min", "Close": "last", "Volume": "sum"}).dropna()
        except: continue
        if df_full.empty or month not in df_full.index: continue
        t0 = df_full.index.get_loc(month)
        if t0 < MIN_BASE_MONTHS: continue
        df_full["RSI"] = compute_rsi(df_full["Close"], RSI_PERIOD)
        df_full["Turnover"] = df_full["Close"] * df_full["Volume"]
        price = df_full.iloc[t0]["Close"]; prev_close = df_full.iloc[t0-1]["Close"]; current_open = df_full.iloc[t0]["Open"]
        peaks = backward_valid_peaks(df_full, t0, current_open, price, LOWER_BAND_PCT, PEAK_LOOKBACK)
        if len(peaks) < 2: continue
        base_age = t0 - min(peaks)
        if not (base_age >= MIN_BASE_MONTHS and 65 < df_full.iloc[t0]["RSI"] < 87 and df_full.iloc[t0]["Turnover"] > 20000000): continue
        buy_t, buy_score = None, None
        for shift in range(0, 4):
            t = t0 + shift
            if t >= len(df_full): break
            score = momentum_score(df_full, t)
            if score is not None and score >= 100:
                buy_t, buy_score = t, score
                break
        if buy_t is None: continue
        buy_month = df_full.index[buy_t]; buy_price = df_full.iloc[buy_t]["Close"]; sell_price = np.nan
        try:
            idx_nearest = df_daily.index.get_indexer([pd.to_datetime(sell_date_fixed)], method='nearest')[0]
            if idx_nearest != -1: sell_price = df_daily.iloc[idx_nearest]["Close"]
        except: pass
        pct_return = (sell_price / buy_price - 1) * 100 if not np.isnan(sell_price) else np.nan
        final_results.append({"Stock": symbol, "Breakout_Month": month.strftime("%Y-%m"), "Buy_Month": buy_month.strftime("%Y-%m"), "Momentum_Score": round(buy_score, 2), "Buy_Price": round(buy_price, 2), "Sell_Price": round(sell_price, 2) if not np.isnan(sell_price) else "N/A", "Return_%": round(pct_return, 2) if not np.isnan(pct_return) else "N/A", "Base_Age_Months": base_age})
    
    pd.DataFrame(final_results).to_csv(PHASE3_OUTPUT, index=False)
    df_p3 = pd.read_csv(PHASE3_OUTPUT)
    if not df_p3.empty:
        df_p3["Return_%"] = pd.to_numeric(df_p3["Return_%"], errors='coerce')
        idx_max = df_p3.groupby("Stock")["Return_%"].idxmax()
        df_p3.loc[idx_max].sort_values("Return_%", ascending=False).to_csv(PHASE4_OUTPUT, index=False)
    return True

def run_phase_5_portfolio(max_stocks, initial_cap, act_thresh, mom_thresh, sim_start_date, sim_end_date):
    TOTAL_LOOKBACK = 35
    if not os.path.exists(PHASE4_OUTPUT): raise FileNotFoundError("Phase 4 output not found. Please run Phases 1-4 first.")
    DOWNLOAD_START = (sim_start_date - pd.DateOffset(months=48)).strftime('%Y-%m-%d')
    DOWNLOAD_END = (sim_end_date + pd.DateOffset(months=2)).strftime('%Y-%m-%d')
    candidates = pd.read_csv(PHASE4_OUTPUT)
    candidates.columns = candidates.columns.str.strip(); candidates["Buy_Month"] = sim_start_date
    tickers = candidates["Stock"].unique().tolist()
    data = yf.download(tickers, start=DOWNLOAD_START, end=DOWNLOAD_END, group_by="ticker", progress=False, auto_adjust=False)
    
    price_history = {}
    for t in tickers:
        try:
            series = data[t]["Close"] if len(tickers) > 1 and "Close" in data[t] else data["Close"] if len(tickers)==1 else None
            if series is not None:
                series = series.resample("ME").last().dropna(); series.index = series.index.tz_localize(None)
                if not series.empty: price_history[t] = series
        except KeyError: pass
    
    slots = [None] * max_stocks; matrix_data = {i: {} for i in range(max_stocks)}
    summary_data = {"TOTAL": {}, "SOLD": {}, "BOUGHT": {}}; highlight_mask = {i: {} for i in range(max_stocks)}
    timeline = pd.date_range(sim_start_date, sim_end_date, freq="ME").tz_localize(None)
    has_started_investing = False
    
    for date in timeline:
        month_str = date.strftime("%Y-%m"); sold_log, bought_log = [], []
        for i in range(max_stocks):
            if slots[i] is not None:
                sym = slots[i]['stock']
                if sym in price_history and date in price_history[sym].index:
                    price = price_history[sym].loc[date]; hist = price_history[sym]; idx = hist.index.get_loc(date)
                    slots[i].update({'price': price, 'value': slots[i]['shares'] * price, 'momentum': get_momentum_sim(hist, idx)})
                else: slots[i]['momentum'] = -999
        
        owned_symbols = [s['stock'] for s in slots if s is not None]; valid_pool = []
        unlocked_universe = candidates[candidates["Buy_Month"] <= date]["Stock"].unique()
        for sym in unlocked_universe:
            if sym in owned_symbols: continue
            if sym in price_history and date in price_history[sym].index:
                hist = price_history[sym]; idx = hist.index.get_loc(date)
                if idx < TOTAL_LOOKBACK: continue
                current_close = hist.iloc[idx]; past_close = hist.iloc[idx - TOTAL_LOOKBACK]; mom = get_momentum_sim(hist, idx)
                if mom > mom_thresh and current_close > past_close: valid_pool.append({'stock': sym, 'momentum': mom, 'price': current_close})
        valid_pool.sort(key=lambda x: x['momentum'], reverse=True)
        
        if not has_started_investing:
            if len(valid_pool) >= act_thresh:
                has_started_investing = True; bought_log.append(f"🟢 ACTIVATED ({len(valid_pool)} found)")
                for i in range(max_stocks):
                    if valid_pool:
                        pick = valid_pool.pop(0)
                        slots[i] = {'stock': pick['stock'], 'shares': initial_cap / pick['price'], 'price': pick['price'], 'value': initial_cap, 'momentum': pick['momentum']}
                        highlight_mask[i][month_str] = True; bought_log.append(f"{pick['stock']} @ {pick['price']:.2f}")
            else: bought_log.append(f"WAITING: {len(valid_pool)}/{act_thresh}")
        else:
            empty_indices = [i for i, s in enumerate(slots) if s is None]
            for i in empty_indices:
                if valid_pool:
                    pick = valid_pool.pop(0)
                    slots[i] = {'stock': pick['stock'], 'shares': initial_cap / pick['price'], 'price': pick['price'], 'value': initial_cap, 'momentum': pick['momentum']}
                    highlight_mask[i][month_str] = True; bought_log.append(f"{pick['stock']} @ {pick['price']:.2f}")
            if valid_pool and all(s is not None for s in slots):
                weakest_idx = min(range(max_stocks), key=lambda i: slots[i]['momentum'])
                if valid_pool[0]['momentum'] > slots[weakest_idx]['momentum']:
                    weakest, best_cand = slots[weakest_idx], valid_pool[0]
                    sold_log.append(f"{weakest['stock']} @ {weakest['price']:.2f}"); cash_from_sale = weakest['value']
                    slots[weakest_idx] = {'stock': best_cand['stock'], 'shares': cash_from_sale / best_cand['price'], 'price': best_cand['price'], 'value': cash_from_sale, 'momentum': best_cand['momentum']}
                    highlight_mask[weakest_idx][month_str] = True; bought_log.append(f"{best_cand['stock']} @ {best_cand['price']:.2f}")
        
        total_val = sum(s['value'] for s in slots if s is not None)
        for i in range(max_stocks):
            if slots[i] is not None:
                s = slots[i]; prefix = "NEW " if highlight_mask[i].get(month_str, False) else ""
                matrix_data[i][month_str] = f"{prefix}{s['stock']} | {s['price']:.2f} | Val: {s['value']:.2f}"
            else: matrix_data[i][month_str] = "-"
        summary_data["TOTAL"][month_str] = total_val; summary_data["SOLD"][month_str] = " ; ".join(sold_log) if sold_log else "-"; summary_data["BOUGHT"][month_str] = " ; ".join(bought_log) if bought_log else "-"
    
    df_rows = []
    for i in range(max_stocks):
        row = matrix_data[i].copy(); row["Label"] = f"Slot_{i+1}"; df_rows.append(row)
    for label in ["PORTFOLIO_TOTAL", "SOLD_THIS_MONTH", "BOUGHT_THIS_MONTH"]:
        key = "TOTAL" if "TOTAL" in label else label.split("_")[0]
        row = summary_data[key].copy(); row["Label"] = label; df_rows.append(row)
    df = pd.DataFrame(df_rows); cols = ["Label"] + [c for c in df.columns if c != "Label"]; df = df[cols]
    
    writer = pd.ExcelWriter(PHASE5_OUTPUT, engine="xlsxwriter"); df.to_excel(writer, sheet_name="Backtest", index=False)
    workbook, worksheet = writer.book, writer.sheets["Backtest"]
    yellow_fmt = workbook.add_format({'bg_color': '#FFFF00', 'border': 1, 'text_wrap': True, 'valign': 'top'})
    normal_fmt = workbook.add_format({'border': 1, 'text_wrap': True, 'valign': 'top'})
    header_fmt = workbook.add_format({'bold': True, 'bg_color': '#D3D3D3', 'border': 1, 'align': 'center'})
    label_fmt  = workbook.add_format({'bold': True, 'bg_color': '#EFEFEF', 'border': 1})
    currency_fmt = workbook.add_format({'num_format': '#,##0.00', 'bold': True, 'bg_color': '#F0F0F0', 'border': 1})
    
    date_columns = df.columns[1:]
    for row_idx, row_data in df.iterrows():
        label = row_data["Label"]
        worksheet.write(row_idx + 1, 0, label, label_fmt)
        for col_idx, date_col in enumerate(date_columns):
            cell_val = row_data[date_col]
            if "Slot" in str(label):
                slot_id = int(label.split("_")[1]) - 1
                is_highlight = highlight_mask[slot_id].get(date_col, False)
                worksheet.write(row_idx + 1, col_idx + 1, cell_val, yellow_fmt if is_highlight else normal_fmt)
            elif label == "PORTFOLIO_TOTAL": worksheet.write(row_idx + 1, col_idx + 1, cell_val, currency_fmt)
            else: worksheet.write(row_idx + 1, col_idx + 1, cell_val, normal_fmt)
                
    for i, col_name in enumerate(df.columns): worksheet.write(0, i, col_name, header_fmt)
    worksheet.set_column(0, 0, 20); worksheet.set_column(1, len(df.columns), 25); worksheet.freeze_panes(1, 1)
    writer.close()
    return PHASE5_OUTPUT

# =========================================================
# STRATEGY 2: FUNDAMENTAL PIPELINE LOGIC
# =========================================================
@st.cache_data(show_spinner=False)
def run_fundamental_pipeline(min_mcap, bt_start, bt_end, fetch_start, fetch_end):
    # Step 1: Prep Historical & Metadata
    df = pd.read_excel(INPUT_BASE_FILE).dropna(subset=['CD_NSE Symbol'])
    for period in TARGET_PERIODS.keys(): df[f'Market_Cap_{period}'] = None
    
    status_text = st.empty()
    if not os.path.exists(INTERMEDIATE_MARKET_CAP_FILE):
        status_text.text("[Step 1] Fetching Market Caps (New Data Needed)...")
        df = pd.read_excel(INPUT_BASE_FILE).dropna(subset=['CD_NSE Symbol'])
        for period in TARGET_PERIODS.keys(): df[f'Market_Cap_{period}'] = None
        
        for index, row in df.iterrows():
            symbol = str(row['CD_NSE Symbol']).strip(); yf_symbol = f"{symbol}.NS"
            try:
                ticker = yf.Ticker(yf_symbol); shares_outstanding = ticker.info.get('sharesOutstanding', None)
                if shares_outstanding:
                    for period_name, (start_date, end_date) in TARGET_PERIODS.items():
                        hist_monthly = ticker.history(start=start_date, end=end_date, interval="1mo")
                        if not hist_monthly.empty:
                            df.at[index, f'Market_Cap_{period_name}'] = round(hist_monthly['Close'].iloc[0] * shares_outstanding, 2)
            except Exception: pass
        
        df_screener = pd.read_csv(INPUT_SCREENER_FILE)[['NSE Code', 'Industry Group', 'Industry']]
        df_tijori = pd.read_excel(INPUT_TIJORI_FILE, header=1)[['bsecode', 'segment']]
        df = pd.merge(df, df_screener, left_on='CD_NSE Symbol', right_on='NSE Code', how='left')
        df = pd.merge(df, df_tijori, left_on='CD_NSE Symbol', right_on='bsecode', how='left').drop(columns=['NSE Code', 'bsecode'])
        df.to_excel(INTERMEDIATE_MARKET_CAP_FILE, index=False)
    else:
        status_text.text("[Step 1] Skipping Market Cap Fetch (Using existing file)...")
    # Step 2: Merge Main
    status_text.text(f"[Step 2] Merging Main Datasets")
    df_main = pd.read_csv(UNIQUE_STOCKS_FILE)
    df_market_caps = pd.read_excel(INTERMEDIATE_MARKET_CAP_FILE)
    cols_to_drop = [col for col in ['Market_Cap_2012-02', 'Market_Cap_2016-06', 'Market_Cap_2020-03', 'Market_Cap_2022-06', 'Market_Cap_2025-02'] if col in df_market_caps.columns]
    df_market_caps = df_market_caps.drop(columns=cols_to_drop)
    merged_df = pd.merge(df_main, df_market_caps, how='left', left_on='NSE_Symbol', right_on='CD_NSE Symbol')
    if 'CD_NSE Symbol' in merged_df.columns: merged_df = merged_df.drop(columns=['CD_NSE Symbol'])
    merged_df.to_csv(MASTER_CSV, index=False)
    
    # Step 3: Fetch & Cache Monthly
    master_df = pd.read_csv(MASTER_CSV).drop_duplicates(subset=['NSE_Symbol'])
    tickers_list = [t.strip().replace(' ', '-') for t in master_df['NSE_Symbol'].dropna().astype(str).tolist()]
    yf_start = (datetime.strptime(fetch_start, "%Y-%m") - relativedelta(months=12)).strftime("%Y-%m-01")
    yf_end = (datetime.strptime(fetch_end, "%Y-%m") + relativedelta(months=1)).strftime("%Y-%m-01")
    yf_tickers = [f"{t}.NS" for t in tickers_list]
    
    close_dict, low_dict, shares_dict = {}, {}, {}
    for i, yf_t in enumerate(yf_tickers, 1):
        status_text.text(f"[Step 3] Fetching Price/Lows [{i}/{len(yf_tickers)}]: {yf_t}")
        try:
            raw_data = yf.download(yf_t, start=yf_start, end=yf_end, interval="1mo", progress=False, auto_adjust=True)
            if not raw_data.empty:
                c_data = raw_data['Close']; l_data = raw_data['Low']
                if isinstance(c_data, pd.DataFrame): c_data = c_data.iloc[:, 0]
                if isinstance(l_data, pd.DataFrame): l_data = l_data.iloc[:, 0]
                close_dict[yf_t] = c_data.squeeze(); low_dict[yf_t] = l_data.squeeze()
        except: pass
    
    close_data = pd.DataFrame(close_dict); low_data = pd.DataFrame(low_dict)
    if not close_data.empty and close_data.index.tz is not None:
        close_data.index = close_data.index.tz_localize(None); low_data.index = low_data.index.tz_localize(None)
    
    actual_columns = {str(col).strip(): col for col in close_data.columns}
    for ticker, split_info in MANUAL_SPLITS.items():
        if ticker in actual_columns:
            actual_col_name = actual_columns[ticker]
            ex_date = pd.to_datetime(split_info['ex_date']); ratio = split_info['ratio']
            mask = close_data.index >= ex_date
            close_data.loc[mask, actual_col_name] = close_data.loc[mask, actual_col_name] / ratio
            low_data.loc[mask, actual_col_name] = low_data.loc[mask, actual_col_name] / ratio
            
    for i, (t, yf_t) in enumerate(zip(tickers_list, yf_tickers), 1):
        status_text.text(f"[Step 3] Fetching Shares [{i}/{len(tickers_list)}]: {t}")
        try: shares_dict[t] = yf.Ticker(yf_t).info.get('sharesOutstanding', 0)
        except: shares_dict[t] = 0
        
    with open(CACHE_FILE, 'wb') as f: pickle.dump({'prices': close_data, 'lows': low_data, 'shares': shares_dict}, f)

    # Step 4: Run Strategy Engine
    status_text.text(f"[Step 4] Executing Final Engine")
    master_df.set_index('NSE_Symbol', inplace=True)
    op_df = pd.read_excel(FUNDAMENTALS_EXCEL)
    symbol_col = next((col for col in op_df.columns if op_df[col].astype(str).str.contains('3MINDIA').any()), None)
    if symbol_col:
        op_df[symbol_col] = op_df[symbol_col].astype(str).str.strip(); op_df.set_index(symbol_col, inplace=True)
    else: op_df.set_index('Unnamed: 1', inplace=True)
    op_df.columns = [str(col).split('.')[0].strip() for col in op_df.columns]
    universe_df = pd.read_csv(UNIVERSE_FILE)
    
    price_df = close_data.copy(); low_df = low_data.copy()
    price_df.columns = [str(c).replace('.NS', '') for c in price_df.columns]
    low_df.columns = [str(c).replace('.NS', '') for c in low_df.columns]
    
    start_dt = datetime.strptime(bt_start, "%Y-%m"); end_dt = datetime.strptime(bt_end, "%Y-%m")
    months_to_run = []; curr = start_dt
    while curr <= end_dt: months_to_run.append(curr.strftime("%Y-%m")); curr += relativedelta(months=1)
    
    all_months_results = []
    for month in months_to_run:
        active_universe = universe_df[universe_df['Month'] == month]['NSE_Symbol'].tolist(); month_data = []
        for ticker in active_universe:
            if ticker not in price_df.columns or ticker not in master_df.index: continue
            try: month_idx = price_df.index.get_loc(pd.to_datetime(month))
            except KeyError: continue
            current_price = price_df[ticker].iloc[month_idx]; current_low = low_df[ticker].iloc[month_idx]
            if pd.isna(current_price): continue
            market_cap = current_price * shares_dict.get(ticker, 0)
            try:
                series = price_df[ticker].dropna(); series_idx = series.index.get_loc(pd.to_datetime(month))
                momentum = get_momentum_sim(series, series_idx)
            except KeyError: momentum = -np.inf
            
            fund_status = check_fundamentals(ticker, get_excel_lookup_year(month), op_df); meta = master_df.loc[ticker]
            month_data.append({'Month': month, 'NSE_Symbol': ticker, 'Price': current_price, 'Low_Price': current_low, 'Momentum': momentum, 'Market_Cap': market_cap, 'Meets_Min_MCap': market_cap >= min_mcap, 'fundamentals': fund_status, 'CD_Industry': meta.get('CD_Industry', 'Unknown'), 'CD_Sub_Industry': meta.get('CD_Sub Industry', 'Unknown'), 'CD_Sector1': meta.get('CD_Sector1', 'Unknown'), 'Industry_Group': meta.get('Industry Group', 'Unknown'), 'Industry': meta.get('Industry', 'Unknown'), 'segment': meta.get('segment', 'Unknown')})
        if not month_data: continue
        month_df = pd.DataFrame(month_data)
        valid_df = month_df[(month_df['Meets_Min_MCap'] == True) & (np.isfinite(month_df['Momentum']))]
        breakout_df = valid_df[(valid_df['Momentum'] > 50) & (valid_df['Momentum'] < 300)]
        
        tot_cd_map = valid_df['CD_Industry'].value_counts().to_dict(); tot_ind_map = valid_df['Industry'].value_counts().to_dict(); tot_seg_map = valid_df['segment'].value_counts().to_dict()
        cd_counts = breakout_df['CD_Industry'].value_counts().to_dict(); ind_counts = breakout_df['Industry'].value_counts().to_dict(); seg_counts = breakout_df['segment'].value_counts().to_dict()
        triggered_cd, triggered_ind, triggered_seg = set(), set(), set()
        for ind, tot_ind in tot_ind_map.items():
            cnt = ind_counts.get(ind, 0)
            if (2 <= tot_ind <= 6 and cnt >= 2) or (tot_ind > 6 and cnt >= (tot_ind * 0.5)): triggered_ind.add(ind)
        for cd_ind, tot_cd in tot_cd_map.items():
            cnt = cd_counts.get(cd_ind, 0)
            if (2 <= tot_cd <= 6 and cnt >= 2) or (tot_cd > 6 and cnt >= (tot_cd * 0.5)): triggered_cd.add(cd_ind)
        for seg, tot_seg in tot_seg_map.items():
            cnt = seg_counts.get(seg, 0)
            if (2 <= tot_seg <= 6 and cnt >= 2) or (6 < tot_seg < 11 and cnt >= (tot_seg * 0.5)): triggered_seg.add(seg)
            
        def get_howBuy(row):
            triggered = []
            if row['Industry'] in triggered_ind: triggered.append('Industry')
            if row['CD_Industry'] in triggered_cd: triggered.append('CD_Industry')
            if row['segment'] in triggered_seg: triggered.append('segment')
            return ', '.join(triggered) if triggered else 'no'
            
        month_df['tot_ind'] = month_df['Industry'].map(tot_ind_map).fillna(0)
        month_df['tot_cd'] = month_df['CD_Industry'].map(tot_cd_map).fillna(0)
        month_df['tot_seg'] = month_df['segment'].map(tot_seg_map).fillna(0)
        month_df['howBuy'] = month_df.apply(get_howBuy, axis=1)
        month_df = month_df.sort_values(by='Momentum', ascending=False).reset_index(drop=True)
        month_df.insert(0, 'Rank', month_df.index + 1)
        all_months_results.append(month_df)
        
    status_text.empty()
    if all_months_results:
        pd.concat(all_months_results, ignore_index=True).to_csv(FINAL_BACKTEST_FILE, index=False)
    return True

# =========================================================
# STRATEGY 2: PORTFOLIO GENERATORS
# =========================================================
def run_fundamental_portfolio(max_stocks, initial_cap, min_buys, sl_pct, cooldown_months, max_ind, use_sl=True):
    OUTPUT_FILE = PORTFOLIO_SL_OUTPUT if use_sl else PORTFOLIO_NO_SL_OUTPUT
    try: df = pd.read_csv(FINAL_BACKTEST_FILE); df['Month'] = pd.to_datetime(df['Month'])
    except Exception: return None
    
    timeline = sorted(df['Month'].unique())
    slots = [None] * max_stocks; slot_capital = [initial_cap] * max_stocks
    matrix_data = {i: {} for i in range(max_stocks)}; summary_data = {"TOTAL": {}, "SOLD": {}, "BOUGHT": {}}
    decision_log, tracking_log, monthly_diagnostics = [], [], []
    highlight_mask = {i: {} for i in range(max_stocks)}; stop_loss_mask = {i: {} for i in range(max_stocks)}
    cooldown_tracker = {}; lifetime_cd, lifetime_ind, lifetime_seg = set(), set(), set()
    has_portfolio_filled = False

    for current_date in timeline:
        # FIX: Correctly unpack the two empty lists here
        month_str = current_date.strftime("%Y-%m"); sold_log, bought_log = [], []; sl_indices = []; bought_symbols = []
        month_df = df[df['Month'] == current_date].set_index('NSE_Symbol')

        # PHASE A: UPDATE HOLDINGS
        for i in range(max_stocks):
            if slots[i] is not None:
                sym = slots[i]['stock']
                if sym not in month_df.index:
                    sold_log.append(f"🛑 DELISTED: {sym}"); decision_log.append({'Month': month_str, 'Phase': 'ANY', 'Action': 'SELL (DELISTED)', 'Stock': sym, 'CD_Industry': slots[i]['CD_Industry'], 'Momentum': 0, 'Reason': "Delisted", 'Price': 0})
                    slot_capital[i] = 0; slots[i] = None; sl_indices.append(i); stop_loss_mask[i][month_str] = True; matrix_data[i][month_str] = "🛑 DELISTED"
                    continue
                
                stock_data = month_df.loc[sym]; cur_p = float(stock_data['Price']); cur_low = float(stock_data['Low_Price']); cur_mom = float(stock_data['Momentum'])
                
                if use_sl:
                    high_c = slots[i]['highest_close']; sl_thresh = high_c * (1 - sl_pct)
                    if cur_low < sl_thresh:
                        proceeds = slots[i]['shares'] * sl_thresh; sold_log.append(f"🛑 SL: {sym}")
                        decision_log.append({'Month': month_str, 'Phase': 'ANY', 'Action': 'SELL (Trailing SL)', 'Stock': sym, 'CD_Industry': slots[i]['CD_Industry'], 'Momentum': cur_mom, 'Reason': "SL Hit", 'Price': sl_thresh})
                        slot_capital[i] = proceeds; cooldown_tracker[sym] = current_date + relativedelta(months=cooldown_months); slots[i] = None; sl_indices.append(i); stop_loss_mask[i][month_str] = True; matrix_data[i][month_str] = f"🛑 SL EXIT | Val: {proceeds:.2f}"
                    else:
                        slots[i].update({'price': cur_p, 'highest_close': max(high_c, cur_p), 'value': slots[i]['shares'] * cur_p, 'momentum': cur_mom}); slot_capital[i] = slots[i]['value']
                else:
                    slots[i].update({'price': cur_p, 'value': slots[i]['shares'] * cur_p, 'momentum': cur_mom}); slot_capital[i] = slots[i]['value']
                    
        owned_symbols = [s['stock'] for s in slots if s is not None]

        # PHASE B: FORCED CHURN
        if has_portfolio_filled:
            active_indices = [i for i, s in enumerate(slots) if s is not None]
            sells_needed = max(0, min_buys - (max_stocks - len(active_indices)))
            if sells_needed > 0:
                active_indices.sort(key=lambda i: slots[i]['momentum'])
                for k in range(sells_needed):
                    w_idx = active_indices[k]; weakest = slots[w_idx]
                    sold_log.append(f"🔄 SWAP OUT: {weakest['stock']}")
                    decision_log.append({'Month': month_str, 'Phase': 'MAINTAIN', 'Action': 'SELL (Force)', 'Stock': weakest['stock'], 'CD_Industry': weakest['CD_Industry'], 'Momentum': weakest['momentum'], 'Reason': "Forced Churn", 'Price': weakest['price']})
                    slot_capital[w_idx] = weakest['value']; slots[w_idx] = None

        # PHASE C/D: CANDIDATE & EXECUTE
        avail_idx = [i for i, s in enumerate(slots) if s is None]
        banned = [s for s, cd in cooldown_tracker.items() if current_date <= cd] if use_sl else []
        valid_df = month_df[(month_df['Meets_Min_MCap'] == True) & (~month_df.index.isin(owned_symbols)) & (~month_df.index.isin(banned))].copy()
        if len(owned_symbols) >= max_stocks: has_portfolio_filled = True

        if not has_portfolio_filled:
            build_pool = valid_df[(valid_df['Momentum'] <= 300) & (valid_df['fundamentals'] == 'yes')].sort_values(by='Momentum', ascending=False)
            for i in avail_idx:
                if not build_pool.empty:
                    sym = build_pool.index[0]; pick = build_pool.loc[sym]; build_pool = build_pool.drop(sym)
                    slots[i] = {'stock': sym, 'shares': slot_capital[i]/pick['Price'], 'price': pick['Price'], 'highest_close': pick['Price'], 'value': slot_capital[i], 'momentum': pick['Momentum'], 'CD_Industry': pick['CD_Industry'], 'Industry': pick['Industry'], 'segment': pick['segment']}
                    lifetime_cd.add(pick['CD_Industry']); lifetime_ind.add(pick['Industry']); lifetime_seg.add(pick['segment'])
                    highlight_mask[i][month_str] = True; bought_log.append(f"{sym} (Build)"); bought_symbols.append(sym)
                    decision_log.append({'Month': month_str, 'Phase': 'BUILD', 'Action': 'BUY (FILL)', 'Stock': sym, 'CD_Industry': pick['CD_Industry'], 'Momentum': pick['Momentum'], 'Reason': 'Pass', 'Price': pick['Price']})
        else:
            maintain_pool = valid_df[(valid_df['Momentum'] > 50) & (valid_df['Momentum'] <= 300) & (valid_df['howBuy'].fillna('no').astype(str).str.strip().str.lower() != 'no')].sort_values(by='Momentum', ascending=False)
            def count_industry(ind): return sum(1 for s in slots if s and s['CD_Industry'] == ind)
            
            holdings_perf = []
            for s in slots:
                if s is not None:
                    sym = s['stock']; past_date = current_date - relativedelta(months=3)
                    try:
                        past_price = df[(df['NSE_Symbol'] == sym) & (df['Month'] == past_date)]['Price'].values[0]
                        ret_3m = (s['price'] / past_price) - 1
                    except: ret_3m = -999
                    holdings_perf.append({'stock': sym, 'ret_3m': ret_3m, 'CD_Industry': s['CD_Industry'], 'Industry': s['Industry'], 'segment': s['segment']})
            holdings_perf.sort(key=lambda x: x['ret_3m'], reverse=True)
            
            picks = []
            for k in range(len(avail_idx)):
                if maintain_pool.empty: break
                cand_sym = None; buy_type = ""; reason = ""; mode = "EXPLORE" if k % 2 == 0 else "EXPLOIT"
                
                if mode == "EXPLORE":
                    for lvl_col, lvl_set, l_name in [('Industry', lifetime_ind, 'industry'), ('CD_Industry', lifetime_cd, 'cd_industry'), ('segment', lifetime_seg, 'segment')]:
                        exp_cands = maintain_pool[(~maintain_pool[lvl_col].isin(lvl_set)) & (maintain_pool['howBuy'].astype(str).str.strip().str.lower().str.contains(l_name))]
                        if not exp_cands.empty: cand_sym = exp_cands.index[0]; buy_type = "EXPLORE"; reason = f"New {lvl_col}"; break
                    if cand_sym is None: mode = "EXPLOIT"
                        
                if mode == "EXPLOIT" and cand_sym is None:
                    for winner in holdings_perf[:5]:
                        for lvl_col, l_name in [('Industry', 'industry'), ('CD_Industry', 'cd_industry'), ('segment', 'segment')]:
                            exp_cands = maintain_pool[(maintain_pool[lvl_col] == winner[lvl_col]) & (maintain_pool['howBuy'].astype(str).str.strip().str.lower().str.contains(l_name)) & (maintain_pool['CD_Industry'].apply(lambda x: count_industry(x) < max_ind))]
                            if not exp_cands.empty: cand_sym = exp_cands.index[0]; buy_type = "EXPLOIT"; reason = f"Reinforcing {winner['stock']}"; break
                        if cand_sym: break
                
                if cand_sym is not None:
                    pick = maintain_pool.loc[cand_sym]; picks.append({'sym': cand_sym, 'data': pick, 'type': buy_type, 'reason': reason}); maintain_pool = maintain_pool.drop(cand_sym)
                    
            for idx, p in enumerate(picks):
                slot_idx = avail_idx[idx]; sym = p['sym']; data = p['data']
                slots[slot_idx] = {'stock': sym, 'shares': slot_capital[slot_idx]/data['Price'], 'price': data['Price'], 'highest_close': data['Price'], 'value': slot_capital[slot_idx], 'momentum': data['Momentum'], 'CD_Industry': data['CD_Industry'], 'Industry': data['Industry'], 'segment': data['segment']}
                lifetime_cd.add(data['CD_Industry']); lifetime_ind.add(data['Industry']); lifetime_seg.add(data['segment'])
                highlight_mask[slot_idx][month_str] = True; bought_log.append(f"{sym} ({p['type']})"); bought_symbols.append(sym)
                decision_log.append({'Month': month_str, 'Phase': 'MAINTAIN', 'Action': f"BUY ({p['type']})", 'Stock': sym, 'CD_Industry': data['CD_Industry'], 'Momentum': data['Momentum'], 'Reason': p['reason'], 'Price': data['Price']})

        # LOGGING & DIAGNOSTICS
        total_val = 0
        for i in range(max_stocks):
            if slots[i] is None:
                total_val += slot_capital[i]; is_sl = stop_loss_mask[i].get(month_str, False)
                matrix_data[i][month_str] = "🛑 SL EXIT" if (use_sl and is_sl) else f"⏳ EMPTY | Cash: {slot_capital[i]:.2f}"
            else:
                total_val += slots[i]['value']; s = slots[i]
                prefix = "🛑 SL -> NEW " if (use_sl and i in sl_indices) else "✨ NEW " if highlight_mask[i].get(month_str, False) else ""
                matrix_data[i][month_str] = f"{prefix}{s['stock']} | {str(s['CD_Industry'])[:15]} | Val: {s['value']:.2f} | Mom: {s['momentum']:.1f}"
        
        summary_data["TOTAL"][month_str] = total_val; summary_data["SOLD"][month_str] = " ; ".join(sold_log) if sold_log else "-"; summary_data["BOUGHT"][month_str] = " ; ".join(bought_log) if bought_log else "-"

    # EXPORT
    df_rows = []
    for i in range(max_stocks): row = matrix_data[i].copy(); row["Label"] = f"Slot_{i+1}"; df_rows.append(row)
    for label in ["PORTFOLIO_TOTAL", "SOLD_THIS_MONTH", "BOUGHT_THIS_MONTH"]:
        key = "TOTAL" if "TOTAL" in label else label.split("_")[0]; row = summary_data[key].copy(); row["Label"] = label; df_rows.append(row)
    
    final_df = pd.DataFrame(df_rows).fillna("-"); cols = ["Label"] + [c for c in final_df.columns if c != "Label"]; final_df = final_df[cols]
    writer = pd.ExcelWriter(OUTPUT_FILE, engine="xlsxwriter", engine_kwargs={"options": {"nan_inf_to_errors": True}})
    final_df.to_excel(writer, sheet_name="Backtest", index=False)
    
    if decision_log:
        df_log = pd.DataFrame(decision_log)
        df_log[[c for c in ['Month', 'Phase', 'Action', 'Stock', 'CD_Industry', 'Momentum', 'Reason', 'Price'] if c in df_log.columns]].to_excel(writer, sheet_name="Decision_Log", index=False)
    writer.close()
    return OUTPUT_FILE

# =========================================================
# STREAMLIT UI COMPONENTS
# =========================================================

# --- SHARED UI HELPERS ---
def draw_stage1_previews():
    st.subheader("📁 Stage 1 Outputs")
    t1, t2, t3, t4 = st.tabs(["Phase 1: Raw", "Phase 2: Target", "Phase 3: Momentum", "Phase 4: Final"])
    def rc(fp, to, fn):
        with to:
            if os.path.exists(fp):
                df = pd.read_csv(fp); st.caption(f"Showing first 100 of {len(df)} rows."); st.dataframe(df.head(100), width='stretch')
                with open(fp, "rb") as f: st.download_button(label=f"⬇️ Download {fn}", data=f, file_name=fn, mime="text/csv", key=f"dl_{fn}")
            else: st.info(f"{fn} not found.")
    rc(PHASE1_OUTPUT, t1, "phase1_raw.csv"); rc(PHASE2_OUTPUT, t2, "phase2_targets.csv"); rc(PHASE3_OUTPUT, t3, "phase3_momentum.csv"); rc(PHASE4_OUTPUT, t4, "phase4_best.csv")
    st.divider()

def draw_stage2_preview(file_path, key_suffix):
    st.subheader("📁 Stage 2 Output (Matrix)")
    if os.path.exists(file_path):
        with st.expander("👀 Preview Excel Matrix", expanded=True):
            try:
                df_p5 = pd.read_excel(file_path)
                
                # FIX: Force the dataframe to strings so PyArrow doesn't crash on mixed types
                st.dataframe(df_p5.astype(str), width='stretch')
                
                with open(file_path, "rb") as f: 
                    st.download_button(
                        label="⬇️ Download Excel", 
                        data=f, 
                        file_name=os.path.basename(file_path), 
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", 
                        key=f"dl_{key_suffix}"
                    )
            except Exception as e: 
                st.error(f"Load error: {e}")
    else: 
        st.info("Matrix not found. Run Stage 2 to generate.")
        
# --- MAIN APP LAYOUT ---
st.title("📈 PortfolioX")

tab_swing, tab_fund = st.tabs(["🎯 Swing & Intraday Strategy", "📊 Fundamental & Momentum Strategy"])

# =========================================================
# TAB 1: SWING STRATEGY
# =========================================================
with tab_swing:
    st.header("Stage 1: Universe Scan (Phases 1-4)")
    with st.form("scan_form"):
        col1, col2, col3 = st.columns(3)
        start_month = col1.text_input("Start Month (YYYY-MM)", value="2020-01")
        end_month = col2.text_input("End Month (YYYY-MM)", value="2023-12")
        sell_date = col3.date_input("Sell Date Fixed", value=pd.to_datetime("2024-01-01"))
        submit_scan = st.form_submit_button("Run Phases 1-4")
    
    stage1_placeholder = st.empty()
    if submit_scan:
        stage1_placeholder.info("⏳ Processing market scan...")
        with st.spinner("Executing Phase 1-4 Scans..."):
            try:
                run_phases_1_to_4(start_month, end_month, sell_date.strftime("%Y-%m-%d")); st.success("✅ Phases 1-4 Complete!")
                stage1_placeholder.empty()
                with stage1_placeholder.container(): draw_stage1_previews()
            except Exception as e: st.error(f"Error: {e}")
    else:
        with stage1_placeholder.container(): draw_stage1_previews()

    st.header("Stage 2: Portfolio Matrix (Phase 5)")
    with st.form("portfolio_form"):
        col1, col2, col3, col4 = st.columns(4)
        max_stks = col1.number_input("Max Stocks", min_value=1, value=8, step=1)
        init_cap = col2.number_input("Initial Cap/Slot", min_value=1.0, value=12.5, step=0.5)
        act_thr = col3.number_input("Activation Threshold", min_value=1, value=8, step=1)
        mom_thr = col4.number_input("Momentum Threshold", min_value=0.0, value=100.0, step=5.0)
        t_col1, t_col2 = st.columns(2)
        sim_start = t_col1.date_input("Sim Start Date", value=pd.to_datetime("2020-01-01"))
        sim_end = t_col2.date_input("Sim End Date", value=pd.to_datetime("2023-12-31"))
        submit_sim = st.form_submit_button("Generate Matrix")

    stage2_placeholder = st.empty()
    if submit_sim:
        stage2_placeholder.info("⏳ Simulating portfolio...")
        with st.spinner("Running Matrix Simulation..."):
            try:
                run_phase_5_portfolio(max_stks, init_cap, act_thr, mom_thr, pd.Timestamp(sim_start), pd.Timestamp(sim_end)); st.success("✅ Simulation Complete!")
                stage2_placeholder.empty()
                with stage2_placeholder.container(): draw_stage2_preview(PHASE5_OUTPUT, "swing")
            except Exception as e: st.error(f"Error: {e}")
    else:
        with stage2_placeholder.container(): draw_stage2_preview(PHASE5_OUTPUT, "swing")

# =========================================================
# TAB 2: FUNDAMENTAL STRATEGY
# =========================================================
with tab_fund:
    st.header("Stage 1: Enriched Data Pipeline")
    with st.form("fund_pipeline_form"):
        col1, col2, col3 = st.columns(3)
        min_mcap = col1.number_input("Min Market Cap", value=5000000000)
        bt_start = col2.text_input("Backtest Start (YYYY-MM)", value="2022-06")
        bt_end = col3.text_input("Backtest End (YYYY-MM)", value="2024-07")
        submit_pipeline = st.form_submit_button("Run Full Pipeline")
        
    fund_stage1_placeholder = st.empty()
    if submit_pipeline:
        fund_stage1_placeholder.info("⏳ Executing enriched pipeline. Check terminal for progress...")
        with st.spinner("Running Data Pipeline..."):
            try:
                bt_dt = datetime.strptime(bt_start, "%Y-%m"); fetch_st = (bt_dt - relativedelta(months=2)).strftime("%Y-%m")
                run_fundamental_pipeline(min_mcap, bt_start, bt_end, fetch_st, bt_end)
                st.success("✅ Pipeline Executed!")
                fund_stage1_placeholder.empty()
                with fund_stage1_placeholder.container():
                    if os.path.exists(FINAL_BACKTEST_FILE):
                        df = pd.read_csv(FINAL_BACKTEST_FILE)
                        st.dataframe(df.head(100), width='stretch')
                        with open(FINAL_BACKTEST_FILE, "rb") as f: st.download_button("⬇️ Download Enriched Backtest CSV", data=f, file_name="fully_enriched_backtest.csv", key="dl_enrich")
            except Exception as e: st.error(f"Error: {e}")
    else:
        with fund_stage1_placeholder.container():
            if os.path.exists(FINAL_BACKTEST_FILE):
                with st.expander("👀 Preview Enriched Backtest Data"):
                    df = pd.read_csv(FINAL_BACKTEST_FILE); st.dataframe(df.head(100), width='stretch')
                    with open(FINAL_BACKTEST_FILE, "rb") as f: st.download_button("⬇️ Download Enriched Backtest CSV", data=f, file_name="fully_enriched_backtest.csv", key="dl_enrich_idle")

    st.divider()

    st.header("Stage 2: Portfolio Matrix")
    port_mode = st.radio("Select Strategy Engine:", ["With Stop Loss", "No Stop Loss"], horizontal=True)
    
    with st.form("fund_port_form"):
        col1, col2, col3 = st.columns(3)
        f_max_stk = col1.number_input("Max Stocks", min_value=1, value=25)
        f_init_cap = col2.number_input("Initial Capital/Slot", value=4.0)
        f_min_buys = col3.number_input("Min Buys/Month", min_value=1, value=2)
        
        col4, col5, col6 = st.columns(3)
        f_max_ind = col4.number_input("Max per Industry", min_value=1, value=5)
        f_sl_pct = col5.number_input("Stop Loss % (SL Mode Only)", value=0.30)
        f_cd_months = col6.number_input("Cooldown Months (SL Mode Only)", min_value=0, value=2)
        submit_fund_port = st.form_submit_button("Generate Portfolio")

    fund_stage2_placeholder = st.empty()
    target_file = PORTFOLIO_SL_OUTPUT if port_mode == "With Stop Loss" else PORTFOLIO_NO_SL_OUTPUT
    
    if submit_fund_port:
        fund_stage2_placeholder.info("⏳ Simulating allocation...")
        with st.spinner("Running Matrix..."):
            try:
                use_sl = (port_mode == "With Stop Loss")
                res_file = run_fundamental_portfolio(f_max_stk, f_init_cap, f_min_buys, f_sl_pct, f_cd_months, f_max_ind, use_sl)
                if res_file:
                    st.success("✅ Portfolio Generated!")
                    fund_stage2_placeholder.empty()
                    with fund_stage2_placeholder.container(): draw_stage2_preview(res_file, f"fund_{use_sl}")
                else: st.error("Error generating portfolio. Did you run the pipeline first?")
            except Exception as e: st.error(f"Error: {e}")
    else:
        with fund_stage2_placeholder.container(): draw_stage2_preview(target_file, f"fund_idle")
        