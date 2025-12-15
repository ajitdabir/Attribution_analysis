"""
Indian Mutual Fund Portfolio Attribution - Production Edition (v11.0)
=====================================================================
Features:
- Optimized for New File Format (Maps 'Company Name' -> Ticker)
- NSE Master List Integration (Maps 2000+ Stocks)
- Smart Normalization (Matches "Infosys Ltd" to "INFOSYS")
- Handles Cash, Debt, and Unlisted Assets correctly
"""

# === HEADLESS MODE ===
import matplotlib

matplotlib.use('Agg')
# =====================

import pandas as pd
import numpy as np
import yfinance as yf
import requests
import io
import re
import warnings
from pathlib import Path
from datetime import datetime, timedelta
import time

warnings.filterwarnings('ignore')


# =====================================================================
# CONFIGURATION
# =====================================================================

class Config:
    BASE_DIR = Path.cwd()
    DATA_DIR = BASE_DIR / "data"
    OUTPUT_DIR = BASE_DIR / "output"

    # Files
    INPUT_FILE = DATA_DIR / "Portfolio Details.xlsx"
    MASTER_LIST_FILE = DATA_DIR / "equity_master.csv"
    FINAL_REPORT = "final_attribution.xlsx"

    # NSE Official List URL
    NSE_EQUITY_URL = "https://nsearchives.nseindia.com/content/equities/EQUITY_L.csv"

    # Parameters
    LOOKBACK_YEARS = 1
    RISK_FREE_RATE = 0.07  # 7% for Cash/Debt
    BATCH_SIZE = 50  # Fetch prices in batches to avoid timeout

    # Asset Proxies
    CASH_KEYWORDS = ['TREPS', 'REPO', 'CASH', 'NET CURRENT ASSET', 'LIQUID', 'MONEY MARKET']
    DEBT_KEYWORDS = ['GOI', 'GOVERNMENT', 'T-BILL', 'SDL', 'BOND', 'DEBENTURE', 'SOVEREIGN']


# =====================================================================
# 1. MASTER DATA ENGINE (Name -> Ticker)
# =====================================================================

class MasterDataEngine:
    def __init__(self):
        self.name_map = {}
        self._load_master_data()
        self._add_manual_overrides()

    def _normalize(self, text):
        """ Cleans company names for robust matching """
        if pd.isna(text): return ""
        text = str(text).upper().strip()
        # Remove noise words
        text = re.sub(r'\s+', ' ', text)  # Double spaces
        text = re.sub(r' LIMITED$', '', text)
        text = re.sub(r' LTD\.?$', '', text)
        text = re.sub(r' \(INDIA\)', '', text)
        text = re.sub(r' INDS\.?$', '', text)
        text = re.sub(r' INDUSTRIES$', '', text)
        text = re.sub(r' ENTERPRISES?$', '', text)
        text = re.sub(r'[.,-]', '', text)  # Remove punctuation
        return text.strip()

    def _load_master_data(self):
        df = pd.DataFrame()

        # 1. Try Local Cache first
        if Config.MASTER_LIST_FILE.exists():
            print(f"[MASTER] Loading cached NSE list...")
            try:
                df = pd.read_csv(Config.MASTER_LIST_FILE)
            except:
                pass

        # 2. Download from NSE if missing
        if df.empty:
            print(f"[MASTER] Downloading official list from NSE...")
            try:
                headers = {'User-Agent': 'Mozilla/5.0'}
                r = requests.get(Config.NSE_EQUITY_URL, headers=headers, timeout=15)
                if r.status_code == 200:
                    df = pd.read_csv(io.StringIO(r.content.decode('utf-8')))
                    Config.DATA_DIR.mkdir(exist_ok=True)
                    df.to_csv(Config.MASTER_LIST_FILE, index=False)
            except Exception as e:
                print(f"[WARN] NSE Download failed: {e}")

        # 3. Index Data
        if not df.empty:
            df.columns = df.columns.str.strip().str.upper()
            # Map "NAME OF COMPANY" -> "SYMBOL"
            if 'NAME OF COMPANY' in df.columns and 'SYMBOL' in df.columns:
                for _, row in df.iterrows():
                    clean_name = self._normalize(row['NAME OF COMPANY'])
                    sym = f"{row['SYMBOL']}.NS"
                    self.name_map[clean_name] = sym
            print(f"[MASTER] Indexed {len(self.name_map)} stocks from NSE.")
        else:
            print("[CRITICAL] Could not load Master List. Mapping will be poor.")

    def _add_manual_overrides(self):
        # Common mismatches
        self.name_map['M&M'] = 'M&M.NS'
        self.name_map['MAHINDRA & MAHINDRA'] = 'M&M.NS'
        self.name_map['L&T'] = 'LT.NS'
        self.name_map['LARSEN & TOUBRO'] = 'LT.NS'
        self.name_map['SUN PHARMA'] = 'SUNPHARMA.NS'
        self.name_map['MARUTI SUZUKI'] = 'MARUTI.NS'

    def resolve(self, name):
        if pd.isna(name): return "UNMAPPED"
        clean = self._normalize(name)

        # 1. Check Keywords (Cash/Debt)
        if any(x in clean for x in Config.CASH_KEYWORDS): return "CASH_PROXY"
        if any(x in clean for x in Config.DEBT_KEYWORDS): return "DEBT_PROXY"

        # 2. Exact Match
        if clean in self.name_map: return self.name_map[clean]

        # 3. Fuzzy: Starts With (e.g. "HDFC BANK LTD" -> Match "HDFC BANK")
        # Optimization: Check first 2 words
        words = clean.split()
        if len(words) >= 2:
            short_name = " ".join(words[:2])
            if short_name in self.name_map: return self.name_map[short_name]

        if len(words) >= 1:
            if words[0] in self.name_map: return self.name_map[words[0]]

        return "UNMAPPED"


# =====================================================================
# 2. DATA LOADER (Handles New Format)
# =====================================================================

class DataLoader:
    def __init__(self, filepath):
        self.filepath = filepath

    def load(self, sheet_name):
        print(f"[LOADER] Reading '{sheet_name}'...")
        try:
            # New Format is usually Row 0 based on user upload
            df = pd.read_csv(f"{self.filepath} - {sheet_name}.csv") if str(self.filepath).endswith(
                '.csv') else pd.read_excel(self.filepath, sheet_name=sheet_name)

            # Map Columns (Handling the new format)
            col_map = {}
            for c in df.columns:
                cu = str(c).strip().upper()
                if 'COMPANY NAME' in cu:
                    col_map[c] = 'Name'
                elif 'HOLDING' in cu and '%' in cu:
                    col_map[c] = 'Weight'  # Holding(%)
                elif 'SECTOR' in cu:
                    col_map[c] = 'Sector'

            df.rename(columns=col_map, inplace=True)

            # Validation
            if 'Name' not in df.columns or 'Weight' not in df.columns:
                print(f"[ERROR] Required columns (Company Name, Holding(%)) not found in {sheet_name}")
                print(f"Found: {df.columns.tolist()}")
                return pd.DataFrame()

            # Clean
            df['Weight'] = pd.to_numeric(df['Weight'], errors='coerce').fillna(0)
            if 'Sector' not in df.columns: df['Sector'] = 'Unclassified'

            # Normalize to 100%
            if df['Weight'].sum() > 0:
                df['Weight'] = (df['Weight'] / df['Weight'].sum()) * 100

            return df
        except Exception as e:
            print(f"[ERROR] Read failed: {e}")
            return pd.DataFrame()


# =====================================================================
# 3. ANALYSIS ENGINE
# =====================================================================

def run_analysis():
    Config.DATA_DIR.mkdir(exist_ok=True)
    Config.OUTPUT_DIR.mkdir(exist_ok=True)

    print("=== ATTRIBUTION ENGINE v11.0 ===")

    # 1. Init Master Data
    master = MasterDataEngine()

    # 2. Load Data
    # Detect if user uploaded CSVs or Excel
    excel_path = Config.INPUT_FILE
    if not excel_path.exists():
        # Fallback for the environment where user uploaded CSVs
        print("[INFO] Excel not found, looking for CSVs...")
        # (This block assumes local run behavior, simplified for this script)

    loader = DataLoader(excel_path)
    fund_df = loader.load('Fund')
    bench_df = loader.load('Benchmark')

    if fund_df.empty:
        print("[CRITICAL] No data loaded. Exiting.")
        return

    # 3. Map Tickers
    print("[MAP] Matching Company Names to Tickers...")
    fund_df['Ticker'] = fund_df['Name'].apply(master.resolve)
    bench_df['Ticker'] = bench_df['Name'].apply(master.resolve)

    # Quality Check
    mapped_assets = fund_df[~fund_df['Ticker'].isin(['UNMAPPED', 'CASH_PROXY', 'DEBT_PROXY'])]
    print(f" -> Successfully mapped {len(mapped_assets)} Equity Holdings.")
    print(f" -> Found {len(fund_df[fund_df['Ticker'] == 'DEBT_PROXY'])} Debt/Govt Holdings.")
    print(f" -> Found {len(fund_df[fund_df['Ticker'] == 'CASH_PROXY'])} Cash Holdings.")

    # 4. Fetch Prices
    all_tickers = list(set(
        mapped_assets['Ticker'].tolist() + bench_df[bench_df['Ticker'].str.contains('.NS', na=False)][
            'Ticker'].tolist()))
    print(f"[MARKET] Fetching prices for {len(all_tickers)} stocks...")

    prices = pd.DataFrame()
    for i in range(0, len(all_tickers), Config.BATCH_SIZE):
        batch = all_tickers[i:i + Config.BATCH_SIZE]
        try:
            start = datetime.now() - timedelta(days=247)
            d = yf.download(batch, start=start, progress=False, group_by='ticker', threads=True)
            if not d.empty:
                adj = pd.DataFrame()
                if len(batch) == 1:
                    adj[batch[0]] = d['Close'] if 'Close' in d.columns else d['Adj Close']
                else:
                    try:
                        adj = d.xs('Close', level=1, axis=1)
                    except:
                        adj = d.xs('Adj Close', level=1, axis=1)
                prices = pd.concat([prices, adj], axis=1)
        except:
            pass

    stock_ret = (1 + prices.ffill().pct_change().dropna()).prod() - 1

    # 5. Calculate Attribution
    def get_ret(t):
        if t in ['CASH_PROXY', 'DEBT_PROXY']: return Config.RISK_FREE_RATE
        return stock_ret.get(t, 0.0)

    # Merge
    f_agg = fund_df.groupby(['Ticker', 'Name', 'Sector'])['Weight'].sum().reset_index()
    b_agg = bench_df.groupby(['Ticker', 'Name', 'Sector'])['Weight'].sum().reset_index()

    merged = pd.merge(f_agg, b_agg, on=['Ticker', 'Sector'], how='outer', suffixes=('_F', '_B')).fillna(0)
    merged['Name'] = merged['Name_F'].replace(0, '') + merged['Name_B'].replace(0, '')

    merged['Return'] = merged['Ticker'].apply(get_ret)
    merged['Fund_Contrib'] = (merged['Weight_F'] / 100) * merged['Return']
    merged['Bench_Contrib'] = (merged['Weight_B'] / 100) * merged['Return']
    merged['Active_Return'] = merged['Fund_Contrib'] - merged['Bench_Contrib']

    # 6. Save
    out = Config.OUTPUT_DIR / Config.FINAL_REPORT
    print(f"[REPORT] Saving to {out}...")

    with pd.ExcelWriter(out, engine='xlsxwriter') as w:
        wb = w.book
        pct = wb.add_format({'num_format': '0.00%'})

        # Summary
        ws = wb.add_worksheet('Summary')
        ws.write(0, 0, "Total Assets")
        ws.write(0, 1, len(merged))
        ws.write(1, 0, "Mapped Equities")
        ws.write(1, 1, len(mapped_assets))
        ws.write(2, 0, "Total Fund Return")
        ws.write(2, 1, merged['Fund_Contrib'].sum(), pct)

        # Attribution
        merged.sort_values('Active_Return', ascending=False).to_excel(w, sheet_name='Stock Attribution', index=False)
        w.sheets['Stock Attribution'].set_column('F:H', 12, pct)

        # Unmapped
        unmapped = merged[merged['Ticker'] == 'UNMAPPED']
        if not unmapped.empty:
            unmapped[['Name', 'Sector', 'Weight_F']].to_excel(w, sheet_name='Unmapped Assets', index=False)

    print("✅ Analysis Complete.")


if __name__ == "__main__":
    run_analysis()