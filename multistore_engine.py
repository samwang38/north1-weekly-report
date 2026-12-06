"""
北一區（多店合併）週報計算引擎 v0.1.0
─────────────────────────────────────────
核心計算邏輯沿用單店週報 v1.1.16 已驗證的規則：
  - NET = 銷售金額(含稅) + 銷退金額
  - SALE_TYPES = {'銷售', '尾款'}
  - SAcare 用價目表 × 數量；價目表為 0 者（iMac / Mac mini 延長保固）改取 NET
  - 主機台數：類別3=3001 或 認證機品牌（881/885/886/888），SALE_TYPES - 銷退
  - 成交筆數：同公司日報 ＝ 銷售單(A)＋訂單出貨(H)－退貨單(E) 張數（posmas），退貨只扣原單同期的

與單店版的差異：
  - 不做 by-店員統計（省去 員工代碼 / 員工名稱 / 等級代碼）
  - 多店用「地點代碼」切分
"""

from __future__ import annotations

import re
from datetime import date, timedelta
from pathlib import Path
import pandas as pd

# ─── 店別對應 ─────────────────────────────────────────────────────────
STORES = {
    '004': '士林門市',
    '005': '微風門市',
    '024': '美麗華門市',
    '046': '阿波羅門市',
    '054': '大葉高島屋門市',
    '057': '羅東門市',
}

# ─── 類別代碼 ─────────────────────────────────────────────────────────
# 主機（用於台數計算）
C4_IPHONE_HOST = {4004.0}
C4_IPAD_HOST   = {4005.0, 4006.0, 4041.0}
C4_WATCH_HOST  = {4038.0}
C4_MAC_HOST    = {4001.0, 4002.0}          # 台數用：4001 桌機 / 4002 筆電（涵蓋所有 Mac 新舊機型）
C6_CPU         = {6001.0, 6002.0, 6007.0, 6008.0, 6342.0}  # 細項拆分用（MacBook Air/Pro/iMac/mini/Studio）

# 認證機品牌（跳過類別3篩選，只要品牌符合都算主機）
CERT_BRANDS = {881.0, 885.0, 886.0, 888.0}

# SA Care 中「金額不在價目表、而在交易資料裡」的類別6。
# iMac(6532) / Mac mini(6546) 的價目表價格是 0，但 銷售金額(含稅) 欄有值，
# 金額要直接取 NET。不要改用「價目表價格 == 0」判斷 —— 價目表另有
# 99903084（iPad Air 13 M2 電商專用）價格也是 0，但它是不該計價，不是自帶金額。
C6_SA_SELF_PRICED = {6532.0, 6546.0}

# SACare 對應的類別6（for 搭售率分母做類別拆分用，這版只用總主機台數）
C6_SA = {
    'cpu':     {6532.0, 6533.0, 6546.0},   # 6532=iMac, 6533=MacBook, 6546=Mac mini
    'ipad':    {6534.0},
    'iphone':  {6535.0},
    'watch':   {6536.0},
    'airpods': {6537.0},
}

# 配件 sheet 類別4 軸
C4_ACCESSORY = [
    (4007.0, 'CPU週邊配件'),
    (4009.0, 'iPhone週邊配件'),
    (4010.0, 'iPad週邊配件'),
    (4012.0, 'CPU/iOS通用週邊配件'),
    (4013.0, 'Speakers'),
    (4014.0, '耳機'),
    (4017.0, '其他週邊配件'),
    (4021.0, '其他收入'),
    (4022.0, 'iOS通用週邊配件'),
    (4026.0, 'SmartA週邊產品'),
    (4039.0, 'Apple Watch週邊配件'),
    (4050.0, '上網卡'),
    (4053.0, '家居'),
    (4069.0, 'AirPods配件'),
]

# 交易類型
SALE_TYPES = {'銷售', '尾款'}

# 抵用券 SKU
COUPON_GIVE   = '99901687'  # 贈出
COUPON_REDEEM = '99901689'  # 抵用


# ─── 會計年度 / 週次 ────────────────────────────────────────────────────
FISCAL_YEAR_START = date(2025, 9, 28)  # FY26 Q1W01 起始日（週日）

def fiscal_week(d: date) -> tuple[int, int]:
    """回傳 (quarter, week_in_quarter)，皆為 1-based"""
    days = (d - FISCAL_YEAR_START).days
    week_idx = days // 7  # 0-based
    return week_idx // 13 + 1, week_idx % 13 + 1


def fiscal_period(d: date) -> tuple[int, int, int, date, date]:
    """回傳 (財年, 季, 季內第幾週, 季起始日, 季結束日)。

    Apple 財年到 9 月最後一個週六為止（fy_end）。季 = 13 個「週日～週六」，
    53 週的財年（如 FY28）Q1 為 14 週，與 fy_week 同規則；任何一週都完整
    落在單一季內，不會出現橫跨兩季的週。
    """
    fy, quarter, week_in_q = fy_week(d)
    week_start = d - timedelta(days=(d.weekday() + 1) % 7)   # 該週週日
    q_start = week_start - timedelta(days=7 * (week_in_q - 1))
    fy_start = fy_end(fy - 1) + timedelta(days=1)
    n_weeks = 14 if quarter == 1 and ((fy_end(fy) - fy_start).days + 1) // 7 == 53 else 13
    q_end = q_start + timedelta(days=7 * n_weeks - 1)
    return fy, quarter, week_in_q, q_start, q_end


def week_range(week_end: date) -> tuple[date, date]:
    """輸入本週結束日（週六），回傳 (本週開始, 本週結束) 的日期區間"""
    return week_end - timedelta(days=6), week_end


def prev_week(week_end: date) -> tuple[date, date]:
    return week_range(week_end - timedelta(days=7))


def month_to_date(week_end: date) -> tuple[date, date]:
    """本月累積：月初 ~ 本週結束日"""
    return date(week_end.year, week_end.month, 1), week_end


def prev_month_same_span(week_end: date) -> tuple[date, date]:
    """上月同期：上月 1 日 ~ 上月同樣天數"""
    days_into_month = week_end.day
    if week_end.month == 1:
        prev_year, prev_month = week_end.year - 1, 12
    else:
        prev_year, prev_month = week_end.year, week_end.month - 1
    start = date(prev_year, prev_month, 1)
    # 上月同天數（若上月沒這天就取月底）
    try:
        end = date(prev_year, prev_month, days_into_month)
    except ValueError:
        # 上月天數較少（例如本月 31 號對上月 30）
        if prev_month == 12:
            next_m = date(prev_year + 1, 1, 1)
        else:
            next_m = date(prev_year, prev_month + 1, 1)
        end = next_m - timedelta(days=1)
    return start, end


def same_week_last_year(week_end: date) -> tuple[date, date]:
    """去年同週（會計年度口徑：回推 52 週）"""
    start, end = week_range(week_end)
    return start - timedelta(weeks=52), end - timedelta(weeks=52)


# ─── 資料載入 ─────────────────────────────────────────────────────────
REQUIRED_COLUMNS = [
    '單據日期', '單據代碼', '存貨代碼', '名稱', '數量',
    '銷售金額(含稅)', '銷退金額', '淨銷售金額(未稅)', '銷退金額(未稅)',
    '單位成本', '折扣',
    '類別1代碼', '類別3代碼', '類別4代碼', '類別6代碼',
    '交易類型', '品牌代碼', '地點代碼',
]


def find_header_row(filepath) -> int:
    for h in range(0, 20):
        try:
            df = pd.read_excel(filepath, header=h, nrows=1)
            cols = {str(c).strip().lstrip('\ufeff') for c in df.columns.tolist()}
            if '單據日期' in cols and '單據代碼' in cols:
                return h
        except Exception:
            pass
    return 8


def load_800ab(filepath: str | Path) -> pd.DataFrame:
    """載入 800AB 合併檔（含所有店資料）。

    大型 Excel（>20 MB）首次載入後會自動快取至 /tmp/<stem>_clean.csv，
    下次執行時直接讀 CSV，速度從 ~90 秒縮短至 ~2 秒。
    若 CSV 比 Excel 舊或不存在，自動重建。
    """
    filepath = Path(filepath)
    cache = Path(f'/tmp/{filepath.stem}_clean.csv')

    # ── CSV 快取路徑 ──
    use_cache = (cache.exists()
                 and cache.stat().st_mtime >= filepath.stat().st_mtime)
    if use_cache:
        print(f'  載入快取 {cache.name}...', flush=True)
        df = pd.read_csv(cache, dtype={'存貨代碼': str, '地點代碼': str},
                         parse_dates=['單據日期'])
        for col in ['品牌代碼', '類別1代碼', '類別3代碼', '類別4代碼', '類別6代碼']:
            df[col] = pd.to_numeric(df[col], errors='coerce')
        print(f'    {len(df):,} 筆（來自快取）, 地點: {sorted(df["地點代碼"].unique().tolist())}',
              flush=True)
        return df

    # ── 從 Excel 讀取 ──
    print(f'  載入 {filepath.name}（首次，將建立快取）...', flush=True)
    hdr = find_header_row(filepath)
    try:
        df = pd.read_excel(filepath, sheet_name='Sheet', header=hdr)
    except Exception:
        df = pd.read_excel(filepath, header=hdr)
    df.columns = [str(c).strip().lstrip('\ufeff') for c in df.columns]

    # 欄位檢查
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise ValueError(f'800AB 檔案缺少必要欄位: {missing}')

    df['單據日期'] = pd.to_datetime(df['單據日期'], errors='coerce')
    for col in ['品牌代碼', '類別1代碼', '類別3代碼', '類別4代碼', '類別6代碼']:
        df[col] = pd.to_numeric(df[col], errors='coerce')
    df['地點代碼'] = df['地點代碼'].astype(str).str.strip().str.zfill(3)
    # 存貨代碼：pandas 全量讀取時可能推斷為 float (e.g. 99902985.0)
    # fillna('') 避免 NaN→'nan' 汙染；再去掉 float 轉換產生的 .0 尾碼
    df['存貨代碼'] = (df['存貨代碼'].fillna('').astype(str).str.strip()
                      .str.replace(r'\.0$', '', regex=True))
    df['交易類型'] = df['交易類型'].astype(str).str.strip()

    # NET 欄位：銷售金額(含稅) + 銷退金額（銷退金額本身為負值）
    df['NET'] = df.get('銷售金額(含稅)', 0).fillna(0) + df.get('銷退金額', 0).fillna(0)

    # 寫入快取
    try:
        df.to_csv(cache, index=False)
        print(f'    → 快取已儲存至 {cache}', flush=True)
    except Exception as e:
        print(f'    ⚠ 快取寫入失敗（{e}），不影響結果', flush=True)

    print(f'    {len(df):,} 筆, 地點: {sorted(df["地點代碼"].unique().tolist())}', flush=True)
    return df


# ── EPB 即時查詢設定 ──────────────────────────────────────────────────────────
_EPB_APP_ROOT = Path(__file__).resolve().parent


def _find_java() -> tuple[str, str]:
    """Auto-detect java/javac. Returns (java_path, javac_path)."""
    import subprocess, glob
    # 1. Check PATH first
    for cmd in ('java', 'java8'):
        try:
            r = subprocess.run(['which', cmd], capture_output=True, text=True)
            if r.returncode == 0 and r.stdout.strip():
                java = r.stdout.strip()
                javac = java.replace('/jre/bin/java', '/bin/javac').replace('/bin/java', '/bin/javac')
                if Path(javac).exists():
                    return java, javac
        except Exception:
            pass
    # 2. Scan macOS JVM folders (prefer 1.8 if multiple found)
    jvm_root = '/Library/Java/JavaVirtualMachines'
    candidates = sorted(glob.glob(f'{jvm_root}/*/Contents/Home/bin/javac'))
    prefer = [c for c in candidates if '1.8' in c or 'jdk8' in c.lower()]
    ordered = prefer + [c for c in candidates if c not in prefer]
    for javac in ordered:
        java = javac.replace('/bin/javac', '/jre/bin/java')
        if not Path(java).exists():
            java = javac.replace('/bin/javac', '/bin/java')
        if Path(java).exists():
            return java, javac
    raise RuntimeError(
        'Java 未找到。請安裝 JDK 1.8（或確認 /Library/Java/JavaVirtualMachines/ 下有 JDK）。'
    )


def _find_epb_lib() -> str:
    """Auto-detect EPBrowser Shell lib path. Returns classpath fragment."""
    import glob
    search_roots = [
        '/Library/EPBrowser',
        str(Path.home() / 'Library' / 'EPBrowser'),
        '/Applications/EPBrowser.app/Contents/Resources',
    ]
    for root in search_roots:
        jars = glob.glob(f'{root}/**/shell.jar', recursive=True)
        if jars:
            lib_dir = str(Path(jars[0]).parent / 'lib' / '*')
            return f"{jars[0]}:{lib_dir}"
    raise RuntimeError(
        'EPBrowser lib 未找到。請確認 EPBrowser 已安裝（搜尋路徑：/Library/EPBrowser）。'
    )


_JAVA, _JAVAC = _find_java()
_EPB_LIB      = _find_epb_lib()
_JAVA_CP      = f"{_EPB_APP_ROOT}:{_EPB_LIB}"

_TRANS_TYPE_MAP = {'A': '銷售', 'E': '銷退', 'G': '訂金', 'H': '尾款', 'J': '退訂'}


def _run_epb_query(sql: str, timeout: int = 1200, max_rows: int = 500_000) -> pd.DataFrame:
    import csv, subprocess
    source = _EPB_APP_ROOT / 'EPBReportQuery.java'
    target = _EPB_APP_ROOT / 'EPBReportQuery.class'
    if not target.exists() or target.stat().st_mtime < source.stat().st_mtime:
        proc = subprocess.run(
            [_JAVAC, '-cp', _JAVA_CP, str(source)],
            cwd=str(_EPB_APP_ROOT), text=True, capture_output=True, timeout=30,
        )
        if proc.returncode != 0:
            raise RuntimeError(f'javac: {proc.stderr.strip()}')
    proc = subprocess.run(
        [_JAVA, '-Dsun.net.client.defaultConnectTimeout=5000',
         '-Dsun.net.client.defaultReadTimeout=120000',
         '-cp', _JAVA_CP, 'EPBReportQuery', sql, str(max_rows)],
        cwd=str(_EPB_APP_ROOT), text=True, capture_output=True, timeout=timeout,
    )
    if proc.returncode != 0:
        raise RuntimeError(f'EPBReportQuery: {(proc.stderr or proc.stdout).strip()}')
    # Java 讀到上限會停下但仍正常結束；資料依門市、日期排序，被切掉的是最後的門市與最近的日子
    if 'MAX_ROWS_REACHED' in (proc.stderr or ''):
        raise RuntimeError(f'EPB 查詢超過 {max_rows:,} 筆上限，資料會不完整，已中止。'
                           '請調高 _run_epb_query 的 max_rows。')
    lines = [ln for ln in proc.stdout.splitlines() if ln.strip()]
    if not lines:
        return pd.DataFrame()
    reader = csv.reader(lines, delimiter='\t')
    rows = list(reader)
    headers = [h.upper() for h in rows[0]]
    records = []
    for row in rows[1:]:
        row = (row + [''] * len(headers))[:len(headers)]
        records.append(dict(zip(headers, row)))
    return pd.DataFrame(records)


def load_from_epb(
    start_date, end_date,
    store_codes: list[str] | None = None,
    org_id: str = '01',
) -> pd.DataFrame:
    """Query EPB WebService directly for multi-store data.

    Returns DataFrame compatible with load_800ab() — same REQUIRED_COLUMNS + NET.
    """
    if store_codes is None:
        store_codes = list(STORES.keys())
    end_excl = end_date + timedelta(days=1)
    shop_in  = ', '.join(f"'{s}'" for s in store_codes)
    sql = (
        f"select l.trans_type, l.doc_date, l.doc_id, l.shop_id,"
        f" l.emp_id1, coalesce(e.name, l.emp_id1) as emp_name,"
        f" l.stk_id, l.name as stk_name, l.stk_qty,"
        f" l.line_total_net, l.line_tax, l.trn_cost_price, l.cost_price,"
        f" l.brand_id, l.cat1_id, l.cat2_id, l.cat3_id, l.cat4_id, l.cat5_id, l.cat6_id, l.disc_num"
        f" from poslinev_bi l"
        f" left join (select emp_id, name from (select emp_id, name,"
        f" row_number() over (partition by emp_id order by lengthb(name) desc) rn"
        f" from ep_emp) where rn=1) e on e.emp_id = l.emp_id1"
        f" where l.org_id = '{org_id}'"
        f" and l.shop_id in ({shop_in})"
        f" and l.doc_date >= to_date('{start_date.isoformat()}', 'yyyy-mm-dd')"
        f" and l.doc_date < to_date('{end_excl.isoformat()}', 'yyyy-mm-dd')"
        f" order by l.shop_id, l.doc_date, l.doc_id"
    )
    print(f'  EPB 查詢 {start_date}~{end_date} ({len(store_codes)} 店)...', flush=True)
    raw = _run_epb_query(sql)
    if raw.empty:
        return pd.DataFrame(columns=REQUIRED_COLUMNS + ['類別2代碼', 'NET'])

    def num(col):
        return pd.to_numeric(raw[col].replace('', '0'), errors='coerce').fillna(0)

    line_total_net = num('LINE_TOTAL_NET')
    line_tax       = num('LINE_TAX')
    trn_cost       = num('TRN_COST_PRICE')
    cost           = num('COST_PRICE')

    df = pd.DataFrame({
        '交易類型':        raw['TRANS_TYPE'].map(_TRANS_TYPE_MAP).fillna(raw['TRANS_TYPE']).astype(str),
        '單據日期':        pd.to_datetime(raw['DOC_DATE'].str[:19], errors='coerce'),
        '單據代碼':        raw['DOC_ID'].astype(str).str.strip(),
        '員工代碼':        raw['EMP_ID1'].astype(str).str.strip(),
        '員工名稱':        raw['EMP_NAME'].astype(str).str.strip(),
        '存貨代碼':        raw['STK_ID'].astype(str).str.strip(),
        '名稱':           raw['STK_NAME'].astype(str).str.strip(),
        '數量':           num('STK_QTY'),
        '銷售金額(含稅)':  line_total_net + line_tax,
        '銷退金額':        0.0,
        '淨銷售金額(未稅)': line_total_net,
        '銷退金額(未稅)':  0.0,
        '單位成本':        trn_cost.where(trn_cost != 0, cost),
        '折扣':           num('DISC_NUM'),
        '類別1代碼':       pd.to_numeric(raw['CAT1_ID'], errors='coerce'),
        # 認證機判定用（cat2=2029）。教育價佔比口徑要排除認證機，
        # 以字串保留（前導零有意義），不要轉數字。
        '類別2代碼':       raw['CAT2_ID'].astype(str).str.strip(),
        '類別3代碼':       pd.to_numeric(raw['CAT3_ID'], errors='coerce'),
        '類別4代碼':       pd.to_numeric(raw['CAT4_ID'], errors='coerce'),
        '類別5代碼':       pd.to_numeric(raw['CAT5_ID'], errors='coerce'),
        '類別6代碼':       pd.to_numeric(raw['CAT6_ID'], errors='coerce'),
        '品牌代碼':        pd.to_numeric(raw['BRAND_ID'], errors='coerce'),
        '地點代碼':        raw['SHOP_ID'].astype(str).str.strip().str.zfill(3),
    })
    df['NET'] = df['銷售金額(含稅)'] + df['銷退金額']
    print(f'    {len(df):,} 筆, 地點: {sorted(df["地點代碼"].unique().tolist())}', flush=True)
    df.attrs['txn'] = load_txn_from_epb(start_date, end_date, store_codes, org_id)
    return df


def load_txn_from_epb(start_date, end_date, store_codes: list[str], org_id: str = '01') -> pd.DataFrame:
    """成交筆數原料（同公司日報 sellcnt，posmas 單頭）：每店每天 A／H／E 張數，E 另帶原單日期。

    原單日期＝ref_doc_id 第 2 個「-」後 8 碼；期間加總時才判斷要不要扣（見 txn_count）。
    """
    end_excl = end_date + timedelta(days=1)
    shop_in  = ', '.join(f"'{s}'" for s in store_codes)
    ref_d = "case when trans_type='E' then substr(ref_doc_id, instr(ref_doc_id,'-',1,2)+1, 8) end"
    sql = (
        f"select loc_id, to_char(doc_date,'YYYY-MM-DD') d, trans_type tt, {ref_d} ref_d, count(*) n"
        f" from posmas where org_id = '{org_id}' and loc_id in ({shop_in})"
        f" and doc_date >= to_date('{start_date.isoformat()}', 'yyyy-mm-dd')"
        f" and doc_date < to_date('{end_excl.isoformat()}', 'yyyy-mm-dd')"
        f" and trans_type in ('A','H','E')"
        f" group by loc_id, to_char(doc_date,'YYYY-MM-DD'), trans_type, {ref_d}"
    )
    raw = _run_epb_query(sql)
    if raw.empty:
        return pd.DataFrame(columns=['地點代碼', '日期', '交易類型', '原單日期', '張數'])
    ref = raw['REF_D'].fillna('').astype(str).str[:8]
    return pd.DataFrame({
        '地點代碼': raw['LOC_ID'].astype(str).str.strip().str.zfill(3),
        '日期':     raw['D'].astype(str).str[:10],
        '交易類型': raw['TT'].astype(str).str.strip(),
        '原單日期': ref.where(ref.str.isdigit(), '').map(
            lambda r: f'{r[:4]}-{r[4:6]}-{r[6:8]}' if r else ''),
        '張數':     pd.to_numeric(raw['N'], errors='coerce').fillna(0).astype(int),
    })


def load_sacare_prices(filepath: str | Path) -> dict[str, float]:
    """載入 SAcare 對應價目表 → {存貨代碼: 價格}"""
    df = pd.read_excel(filepath, header=0)
    prices = {}
    for _, row in df.iterrows():
        if pd.notna(row.iloc[0]) and pd.notna(row.iloc[2]):
            prices[str(row.iloc[0]).strip()] = float(row.iloc[2])
    return prices


# ─── 期間篩選 ─────────────────────────────────────────────────────────
def filter_period(df: pd.DataFrame, start: date, end: date,
                  store_code: str | None = None) -> pd.DataFrame:
    s = pd.Timestamp(start)
    e = pd.Timestamp(f'{end} 23:59:59')
    m = (df['單據日期'] >= s) & (df['單據日期'] <= e)
    if store_code is not None:
        m &= (df['地點代碼'] == store_code)
    return df[m]


# ─── 計算函式 ─────────────────────────────────────────────────────────
def total_revenue_excl_sacare(df: pd.DataFrame, sa_codes: set[str]) -> int:
    """總業績（未加SA Care）= non_sa 的 NET 總和"""
    non_sa = df[~df['存貨代碼'].isin(sa_codes)]
    return int(non_sa['NET'].sum())


def threepp_revenue_excl_sacare(df: pd.DataFrame, sa_codes: set[str]) -> int:
    """3PP（未加SA Care）= 類別3=3003 的 NET（排除 SA SKU）"""
    sub = df[(~df['存貨代碼'].isin(sa_codes)) & (df['類別3代碼'] == 3003.0)]
    return int(sub['NET'].sum())


def sacare_revenue(df: pd.DataFrame, prices: dict[str, float]) -> int:
    """SA Care 金額：
      類別6 ∈ C6_SA_SELF_PRICED（iMac / Mac mini）→ 直接取該列 NET
        （價目表沒給價，金額本來就在交易資料裡；這類會出現訂金／尾款拆單，
         所以只能取 NET，不能乘數量）
      其餘 → 價目表單價 × 數量（只算 SALE_TYPES，扣除銷退）
    """
    sa_rows = df[df['存貨代碼'].isin(prices.keys())].copy()
    if sa_rows.empty:
        return 0
    self_priced = sa_rows['類別6代碼'].isin(C6_SA_SELF_PRICED)
    priced      = sa_rows[~self_priced]
    unpriced    = sa_rows[self_priced]
    sold = priced[priced['交易類型'].isin(SALE_TYPES)]
    ret  = priced[priced['交易類型'] == '銷退']
    sold_amt = (sold['存貨代碼'].map(prices) * sold['數量'].fillna(0)).sum()
    ret_amt  = (ret['存貨代碼'].map(prices) * ret['數量'].abs()).sum()
    return int(sold_amt - ret_amt + unpriced['NET'].sum())


# AC+ 檢測新機（維修換機時補的保固，不算業績）。
# ⚠️ 只能用品名判斷，不能用 類別4=4071：26500252/253/254（iPad Pro M5、MBP 14" M5）
#    品名是正常銷售卻被建檔成 4071，用類別4 排會誤刪正常業績。
ACPP_CHECKNEW_KW = '維修專用檢測新機'


def _acpp_base(df: pd.DataFrame) -> pd.Series:
    """AC+ 共用底：類別3=3032，排除檢測新機"""
    return (df['類別3代碼'] == 3032.0) & \
        ~df['名稱'].astype(str).str.contains(ACPP_CHECKNEW_KW, na=False)


def acpp_plus_revenue(df: pd.DataFrame) -> int:
    """AC+ 金額 = 名稱含「代收保費- AppleCare+」的含稅金額（NET），排除檢測新機"""
    m = df['名稱'].astype(str).str.contains('代收保費', na=False) & \
        df['名稱'].astype(str).str.contains('AppleCare', case=False, na=False) & \
        ~df['名稱'].astype(str).str.contains(ACPP_CHECKNEW_KW, na=False)
    return int(df.loc[m, 'NET'].sum())


def host_units(df: pd.DataFrame, c4_set: set[float] | None = None,
               c6_set: set[float] | None = None) -> int:
    """主機台數：類別3=3001 或 認證機品牌 (881/885/886/888)
    可用 c4_set (iPhone/iPad/Watch) 或 c6_set (Mac) 進一步篩選
    """
    base = (df['類別3代碼'] == 3001.0) | (df['品牌代碼'].isin(CERT_BRANDS))
    if c4_set is not None:
        m = base & df['類別4代碼'].isin(c4_set)
    elif c6_set is not None:
        m = base & df['類別6代碼'].isin(c6_set)
    else:
        m = base
    sale = df.loc[m & df['交易類型'].isin(SALE_TYPES), '數量'].sum()
    ret  = df.loc[m & (df['交易類型'] == '銷退'), '數量'].abs().sum()
    return int(sale - ret)


def mac_host_units_excl_cert(df: pd.DataFrame) -> int:
    """Mac 主機台數，排除認證機：類別3=3001 且 類別4 ∈ C4_MAC_HOST。

    專供「重點項目進度」的 AC+ 搭售佔比分母，與每日追蹤主機報表
    (warranty_report_all.py) 排除認證機的口徑一致。
    ⚠️ 與 cpu_units（host_units，含認證機品牌 881/885/886/888）刻意不同，
       兩者不可互換 —— BY 各表的 CPU 台數仍用含認證機的版本。
    """
    m = (df['類別3代碼'] == 3001.0) & df['類別4代碼'].isin(C4_MAC_HOST)
    sale = df.loc[m & df['交易類型'].isin(SALE_TYPES), '數量'].sum()
    ret  = df.loc[m & (df['交易類型'] == '銷退'), '數量'].abs().sum()
    return int(sale - ret)


def txn_count(txn: pd.DataFrame | None, start: date, end: date, store_code: str | None) -> int:
    """成交筆數（同公司日報）= 銷售單(A)＋訂單出貨(H)－退貨單(E) 張數；
    退貨只扣原單日期也在本期間內的（退前期賣的單不扣）。訂金(G)／退訂(J)不算。"""
    if txn is None or txn.empty:
        return 0
    lo, hi = start.isoformat(), end.isoformat()
    t = txn[(txn['日期'] >= lo) & (txn['日期'] <= hi)]
    if store_code is not None:
        t = t[t['地點代碼'] == store_code]
    sales = t.loc[t['交易類型'] != 'E', '張數'].sum()
    ret = t.loc[(t['交易類型'] == 'E') & (t['原單日期'] >= lo) & (t['原單日期'] <= hi), '張數'].sum()
    return int(sales - ret)


def acpp_units_by_device(df: pd.DataFrame, keyword: str) -> int:
    """ACPP+ 台數（分類別）：類別3=3032 + 名稱含 keyword（mac/ipad/iphone/watch/airpods），扣除銷退"""
    base = _acpp_base(df) & \
        df['名稱'].astype(str).str.lower().str.contains(keyword.lower(), na=False)
    sale = df.loc[base & df['交易類型'].isin(SALE_TYPES), '數量'].sum()
    ret  = df.loc[base & (df['交易類型'] == '銷退'), '數量'].abs().sum()
    return int(sale - ret)


def sacare_units(df: pd.DataFrame, c6_set: set[float], sa_codes: set[str]) -> int:
    """SAcare 台數：類別6 ∈ c6_set 且 存貨代碼 ∈ SA 價目表"""
    m = df['類別6代碼'].isin(c6_set) & df['存貨代碼'].isin(sa_codes)
    sale = df.loc[m & df['交易類型'].isin(SALE_TYPES), '數量'].sum()
    ret  = df.loc[m & (df['交易類型'] == '銷退'), '數量'].abs().sum()
    return int(sale - ret)


def coupon_stats(df: pd.DataFrame) -> tuple[int, int]:
    """抵用券：回傳 (贈出數量, 抵用數量)"""
    def _net(sku):
        sub = df.loc[df['存貨代碼'] == sku]
        sale = sub.loc[sub['交易類型'].isin(SALE_TYPES), '數量'].abs().sum()
        ret  = sub.loc[sub['交易類型'] == '銷退', '數量'].abs().sum()
        return int(sale - ret)
    return _net(COUPON_GIVE), _net(COUPON_REDEEM)


# 禮券（高島屋等百貨禮券折抵）
C6_VOUCHER       = {6884.0, 6888.0, 6889.0}  # 禮券類別6（負值折抵）
VOUCHER_EXCL_C3  = 3027.0                      # 排除類別3
VOUCHER_EXCL_EMP = 'SA999'                     # 排除員工（月底入帳發行，非顧客使用）


def voucher_revenue(df: pd.DataFrame) -> int:
    """禮券金額 = 類別6 ∈ {6884,6888,6889} 的 signed NET 加總後取絕對值。
    排除 emp_id1='SA999'（月底入帳發行）與 cat3=3027。
    """
    m = df['類別6代碼'].isin(C6_VOUCHER) & (df['類別3代碼'] != VOUCHER_EXCL_C3)
    if '員工代碼' in df.columns:
        m &= (df['員工代碼'] != VOUCHER_EXCL_EMP)
    return int(abs(df.loc[m, 'NET'].sum()))


def drop_voucher_refill(df: pd.DataFrame) -> pd.DataFrame:
    """去掉月底禮券回補（SA999 在月底入帳的禮券列，類別6 ∈ C6_VOUCHER）。
    回補會讓含月底那週的總業績灌大數百萬，週對週比較時排除。
    """
    m = (df['員工代碼'] == VOUCHER_EXCL_EMP) & df['類別6代碼'].isin(C6_VOUCHER)
    out = df[~m]
    out.attrs = df.attrs
    return out


def accessory_by_c4(df: pd.DataFrame, sa_codes: set[str]) -> dict[float, int]:
    """配件 sheet 按類別4 加總銷售金額（類別3=3003, 排除 SA SKU）"""
    sub = df[(~df['存貨代碼'].isin(sa_codes)) & (df['類別3代碼'] == 3003.0)]
    result = {}
    for c4, _name in C4_ACCESSORY:
        result[c4] = int(sub.loc[sub['類別4代碼'] == c4, 'NET'].sum())
    return result


# ─── 聚合：單一店 × 單一期間 全部指標 ─────────────────────────────────
def calc_store_metrics(df: pd.DataFrame, start: date, end: date,
                       store_code: str | None, sa_prices: dict) -> dict:
    """計算一店一區間的所有 KPI，回傳 dict"""
    sa_codes = set(sa_prices.keys())
    d = filter_period(df, start, end, store_code)

    total_excl_sa = total_revenue_excl_sacare(d, sa_codes)
    tpp_excl_sa   = threepp_revenue_excl_sacare(d, sa_codes)
    sa_rev        = sacare_revenue(d, sa_prices)

    return {
        'total_excl_sa': total_excl_sa,               # 總業績(未加SA Care)
        'total_rev':     total_excl_sa + sa_rev,       # 總業績
        'tpp_excl_sa':   tpp_excl_sa,                  # 3PP(未加SA Care)
        'tpp_rev':       tpp_excl_sa + sa_rev,         # 3PP
        'sa_rev':        sa_rev,                       # SA Care
        'acpp_plus':     acpp_plus_revenue(d),         # AC+ 金額
        'cpu_units':     host_units(d, c4_set=C4_MAC_HOST),
        'cpu_units_excl_cert': mac_host_units_excl_cert(d),  # 重點項目進度 AC+ 分母用
        'iphone_units':  host_units(d, c4_set=C4_IPHONE_HOST),
        'ipad_units':    host_units(d, c4_set=C4_IPAD_HOST),
        'watch_units':   host_units(d, c4_set=C4_WATCH_HOST),
        'txn_count':     txn_count(df.attrs.get('txn'), start, end, store_code),
        'acpp_mac':      acpp_units_by_device(d, 'mac'),
        'acpp_ipad':     acpp_units_by_device(d, 'ipad'),
        'acpp_iphone':   acpp_units_by_device(d, 'iphone'),
        'acpp_watch':    acpp_units_by_device(d, 'watch'),
        'acpp_airpods':  acpp_units_by_device(d, 'airpods'),
        'sa_cpu':        sacare_units(d, C6_SA['cpu'], sa_codes),
        'sa_ipad':       sacare_units(d, C6_SA['ipad'], sa_codes),
        'sa_iphone':     sacare_units(d, C6_SA['iphone'], sa_codes),
        'sa_watch':      sacare_units(d, C6_SA['watch'], sa_codes),
        'sa_airpods':    sacare_units(d, C6_SA['airpods'], sa_codes),
        'airpods_units': airpods_host_units(d),
        'arpedia_units': arpedia_units(d),     # ARpedia 台數（品牌 496）
        'coupon_rev':    voucher_revenue(d),   # 禮券金額（高島屋禮券：類別6 6884/6888/6889）
    }


# ─── 教育價佔比（EDU）────────────────────────────────────────────────
# 口徑完全比照 ~/工具中心/scripts/warranty_report_all.py 的 query_edu_units()：
#   分子 = 該機種出現在「含教育價 SKU」單據內的淨台數
#   分母 = 該機種全部淨台數
#   共同條件：交易別 A/E/H、排除認證機 cat2=2029
EDU_SKU   = {'99200202', '99200203'}   # 教育價活動 / 教育價單機
CERT_CAT2 = '2029'                      # 認證機

EDU_CATS = ['Mac', 'iPad', 'Watch', 'Pencil']

# Mac/iPad/Watch 用類別4（同 warranty_report_all.py 的 CAT4_EDU）
C4_EDU = {
    'Mac':   {4001.0, 4002.0},
    'iPad':  {4005.0, 4006.0, 4041.0},
    'Watch': {4038.0},
}
# Pencil 沒有專屬 cat4（掛在 4010 配件底下），改用「原廠 Apple Pencil」三件組：
#   品牌 073（Apple 原廠）+ 類別5 5039 + 類別6 6100
# 2026-09-09 對 EPB stkmas 驗證：命中 8 個 SKU，全是 Apple Pencil 本體
#   （07301896 / 07304626 / 07304973 / 07309062 / 07310018 / 07310512 / 07311729 / 07311730）
#   cat6=6093 的是筆尖(Tips)與 DEMO 機，本來就不該計入。
# ⚠️ 用動態條件而非寫死 SKU 清單，新款 Pencil 上市才不會默默漏掉。
EDU_PENCIL_BRAND = 73.0
EDU_PENCIL_CAT5  = 5039.0
EDU_PENCIL_CAT6  = 6100.0

# 教育價佔比不計的門市（北一區排除羅東，同 warranty_report_all.py 的 edu_excl）
EDU_EXCLUDE = {'057'}


def _edu_cat_mask(d: pd.DataFrame, cat: str) -> pd.Series:
    """某 EDU 品類的行遮罩（已排除認證機）"""
    base = d['類別2代碼'] != CERT_CAT2
    if cat == 'Pencil':
        return (base
                & (d['品牌代碼'] == EDU_PENCIL_BRAND)
                & (d['類別5代碼'] == EDU_PENCIL_CAT5)
                & (d['類別6代碼'] == EDU_PENCIL_CAT6))
    return base & d['類別4代碼'].isin(C4_EDU[cat])


def _net_units(d: pd.DataFrame, m: pd.Series) -> int:
    """淨台數 = 銷售 + 尾款 − 銷退（與 host_units 同算法）"""
    sale = d.loc[m & d['交易類型'].isin(SALE_TYPES), '數量'].sum()
    ret  = d.loc[m & (d['交易類型'] == '銷退'), '數量'].abs().sum()
    return int(sale - ret)


def edu_units_all(df: pd.DataFrame, start: date, end: date,
                  store_code: str | None) -> dict[str, tuple[int, int]]:
    """一次算四個品類，回傳 {品類: (教育台數, 總台數)}。

    store_code=None 代表全區合計（此時羅東已由呼叫端排除在 df 之外或另行處理）。
    """
    d = filter_period(df, start, end, store_code)
    if d.empty:
        return {c: (0, 0) for c in EDU_CATS}

    # 教育單據集合：(地點, 單據)。此步刻意不篩交易別／認證機，與現成工具一致。
    edu_docs = set(
        d.loc[d['存貨代碼'].isin(EDU_SKU), ['地點代碼', '單據代碼']]
         .drop_duplicates().itertuples(index=False, name=None))

    in_edu = (pd.Series(list(zip(d['地點代碼'], d['單據代碼'])), index=d.index)
              .isin(edu_docs)) if edu_docs else pd.Series(False, index=d.index)

    out = {}
    for cat in EDU_CATS:
        m = _edu_cat_mask(d, cat)
        out[cat] = (_net_units(d, m & in_edu), _net_units(d, m))
    return out


# ─── AAR 轉單 APR 結教育價 ────────────────────────────────────────────
# AAR 門市不能結教育價，教育價客人由 AAR 店員帶到 APR 門市結帳。
# 判定：主機那行的經手人主掛門市＝AAR ＋ 結帳門市≠該 AAR 本店 ＋ 同單含教育 SKU。
# 不限定主要 APR：實測永和也會去板橋遠百、板橋誠品也會去西門結。
AAR_TO_APR = {'057': '046'}   # AAR 門市 → 主要結帳 APR（無資料時顯示用）
AAR_HOME_DAYS = 90   # 判主掛門市的回看天數（server 載入範圍要涵蓋）


def _edu_doc_mask(d: pd.DataFrame) -> pd.Series:
    """行遮罩：該行所在單據（地點＋單據）含教育價 SKU"""
    docs = set(d.loc[d['存貨代碼'].isin(EDU_SKU), ['地點代碼', '單據代碼']]
                .drop_duplicates().itertuples(index=False, name=None))
    if not docs:
        return pd.Series(False, index=d.index)
    return pd.Series(list(zip(d['地點代碼'], d['單據代碼'])), index=d.index).isin(docs)


def emp_home_store(df: pd.DataFrame, end: date, days: int = AAR_HOME_DAYS) -> dict[str, str]:
    """估每位員工的主掛門市：近 N 天「非教育單」的主機淨台數最多的店，同分比單據數。

    排除教育單是為了避免 AAR 店員在 APR 結的教育單，把他自己算成 APR 的人。
    """
    d = filter_period(df, end - timedelta(days=days - 1), end)
    if d.empty:
        return {}
    d = d[~_edu_doc_mask(d)]
    host = (d['類別3代碼'] == 3001.0) | d['品牌代碼'].isin(CERT_BRANDS)
    sign = (d['交易類型'].isin(SALE_TYPES).astype(int)
            - (d['交易類型'] == '銷退').astype(int))
    h = d[host].assign(u=d.loc[host, '數量'].abs() * sign[host])
    units = h.groupby(['員工代碼', '地點代碼'])['u'].sum()
    docs = d.groupby(['員工代碼', '地點代碼'])['單據代碼'].nunique()
    score = pd.DataFrame({'u': units, 'n': docs}).fillna(0).reset_index()
    score = score.sort_values(['員工代碼', 'u', 'n'], ascending=[True, False, False])
    return dict(score.drop_duplicates('員工代碼')[['員工代碼', '地點代碼']]
                .itertuples(index=False, name=None))


def aar_edu_units(df: pd.DataFrame, start: date, end: date,
                  home: dict[str, str], sa_codes: set[str]) -> dict[str, dict]:
    """回傳 {AAR店: {'iPad': n, 'Mac': n, 'iPad_w': n, 'Mac_w': n,
                     'stores': {結帳店: 台數}, 'emps': {員工: 台數}}}

    iPad_w / Mac_w＝保固台數：同一張轉單（地點＋單據）裡的 ACPP+ ＋ SACare 淨件數，
    品類對應同 calc_store_metrics（ACPP 名稱含 ipad/mac、SACare 用 C6_SA）。
    """
    out = {aar: {'iPad': 0, 'Mac': 0, 'iPad_w': 0, 'Mac_w': 0, 'stores': {}, 'emps': {}}
           for aar in AAR_TO_APR}
    d = filter_period(df, start, end)
    if d.empty:
        return out
    h = d['員工代碼'].map(home)
    base = h.isin(list(AAR_TO_APR)) & (d['地點代碼'] != h) & _edu_doc_mask(d)
    host = _edu_cat_mask(d, 'iPad') | _edu_cat_mask(d, 'Mac')
    for aar, r in out.items():
        m = base & h.eq(aar)
        for c in ('iPad', 'Mac'):
            r[c] = _net_units(d, m & _edu_cat_mask(d, c))
        g = d[m & host]
        docs = set(g[['地點代碼', '單據代碼']].itertuples(index=False, name=None))
        dd = d[pd.Series(list(zip(d['地點代碼'], d['單據代碼'])), index=d.index).isin(docs)]
        r['iPad_w'] = acpp_units_by_device(dd, 'ipad') + sacare_units(dd, C6_SA['ipad'], sa_codes)
        r['Mac_w'] = acpp_units_by_device(dd, 'mac') + sacare_units(dd, C6_SA['cpu'], sa_codes)
        allrows = pd.Series(True, index=g.index)
        r['stores'] = {k: _net_units(x, allrows[x.index]) for k, x in g.groupby('地點代碼')}
        r['emps'] = {k: _net_units(x, allrows[x.index]) for k, x in g.groupby('員工代碼')}
    return out

def calc_accessory_by_c4(df: pd.DataFrame, start: date, end: date,
                          store_code: str | None, sa_codes: set[str]) -> dict[float, int]:
    d = filter_period(df, start, end, store_code)
    return accessory_by_c4(d, sa_codes)


# ─── 本週其他細項：類別代碼常數 ──────────────────────────────────────────
C6_SCREEN_PROT  = {6077.0, 6078.0, 6079.0}          # 保貼（iPhone/iPad 共用）
C6_CASE         = {6053.0, 6054.0, 6055.0, 6056.0}  # 保護殼（iPhone/iPad 共用）
C6_LENS_PROT    = {6081.0}                           # 鏡頭貼（iPhone only）
C6_PENCIL_FIRST = {6100.0}                           # 原廠筆（Apple Pencil）
C6_PENCIL_THIRD = {6093.0}                           # 副廠筆
C6_IPAD_KB      = {6088.0}                           # iPad 鍵盤
C6_WATCH_BAND   = {6506.0}                           # Watch 錶帶
C4_IPAD_ACC     = {4010.0, 4011.0}                  # iPad 配件 類別4

# CPU（Mac）配件：一律限縮在 類別4=4007「CPU週邊配件」底下，避免抓到
# 4012 通用週邊裡大量的 iPhone 充電線／MagSafe。類別6 名稱取自 EPB stkcat6。
C4_CPU_ACC      = 4007.0
C6_CPU_BAG      = {6057.0, 6058.0}   # 保護週邊-內袋 / 手提包（筆電包）
C6_CPU_KBFILM   = {6064.0}           # 保護週邊-鍵盤膜
C6_CPU_ADAPTER  = {6082.0, 6085.0}   # 線材週邊-充電/傳輸 + 其他（不含 6083 影像）
C6_CPU_OFFICE   = {6038.0}           # 軟體-應用軟體（Office / Microsoft 365）
# CPU 保貼沿用 C6_SCREEN_PROT

# ARpedia：品牌代碼 496（與 daily-tracker/arpedia_daily_n2.py 的 query_units 同口徑）
BRAND_ARPEDIA   = 496.0


SACARE_CHECKNEW_CAT5 = 5807.0  # 090CaC SHOPPOSB 類別5：SACare 檢測新機


def sacare_checknew_units(df: pd.DataFrame, c6_set: set[float], sa_codes: set[str]) -> int:
    """SACare 檢測新機台數：cat5=5807 + 類別6 ∈ c6_set + 存貨代碼 ∈ SA 價目表"""
    if '類別5代碼' not in df.columns:
        # 無 cat5 欄位時（例如 800AB 路徑）退回舊邏輯
        return sacare_units(df, c6_set, sa_codes)
    m = ((df['類別5代碼'] == SACARE_CHECKNEW_CAT5) &
         df['類別6代碼'].isin(c6_set) &
         df['存貨代碼'].isin(sa_codes))
    sale = df.loc[m & df['交易類型'].isin(SALE_TYPES), '數量'].sum()
    ret  = df.loc[m & (df['交易類型'] == '銷退'), '數量'].abs().sum()
    return int(sale - ret)


def recycle_units(df: pd.DataFrame, sku: str) -> int:
    """回收件數：環保回收(99200234) / 線材回收(99200251) 等 SKU"""
    m = df['存貨代碼'] == sku
    sale = df.loc[m & df['交易類型'].isin(SALE_TYPES), '數量'].sum()
    ret  = df.loc[m & (df['交易類型'] == '銷退'), '數量'].abs().sum()
    return int(sale - ret)


def speaker_revenue(df: pd.DataFrame, include_momax: bool = True) -> int:
    """喇叭銷售金額：類別4=4013 & 類別3=3003
    include_momax=False 時排除 momax 品牌（品牌代碼=453 或名稱含 momax）
    """
    m = (df['類別4代碼'] == 4013.0) & (df['類別3代碼'] == 3003.0)
    if not include_momax:
        is_momax = (df['品牌代碼'] == 453.0) | \
                   df['名稱'].astype(str).str.lower().str.contains('momax', na=False)
        m = m & ~is_momax
    return int(df.loc[m, 'NET'].sum())


def accessory_units_revenue(df: pd.DataFrame,
                             c4: float | set,
                             c6_set: set[float]) -> tuple[int, int]:
    """配件件數與金額：SALE_TYPES 銷售扣銷退
    c4 可傳 float（單一類別4）或 set（多個類別4）
    回傳 (件數, 金額)
    """
    if isinstance(c4, (set, frozenset)):
        m = df['類別4代碼'].isin(c4) & df['類別6代碼'].isin(c6_set)
    else:
        m = (df['類別4代碼'] == c4) & df['類別6代碼'].isin(c6_set)
    sale_qty = df.loc[m & df['交易類型'].isin(SALE_TYPES), '數量'].sum()
    ret_qty  = df.loc[m & (df['交易類型'] == '銷退'), '數量'].abs().sum()
    units    = int(sale_qty - ret_qty)
    revenue  = int(df.loc[m, 'NET'].sum())
    return units, revenue


def _units_revenue(df: pd.DataFrame, m) -> tuple[int, int]:
    """給定布林遮罩，回傳 (件數, 金額)。
    件數 = SALE_TYPES 銷售 − 銷退；金額 = signed NET 加總（與
    accessory_units_revenue 同口徑，銷退列的 NET 本身就是負值）。
    """
    sale = df.loc[m & df['交易類型'].isin(SALE_TYPES), '數量'].sum()
    ret  = df.loc[m & (df['交易類型'] == '銷退'), '數量'].abs().sum()
    return int(sale - ret), int(df.loc[m, 'NET'].sum())


def ipad_pencil_first_units(df: pd.DataFrame) -> tuple[int, int]:
    """iPad 原廠筆：品牌=073、類別6=6001、名稱含 Pencil、排除名稱含「筆尖」
    回傳 (件數, 金額)"""
    m = (df['品牌代碼'] == 73.0) & \
        df['類別6代碼'].isin(C6_PENCIL_FIRST) & \
        df['名稱'].astype(str).str.contains('Pencil', case=False, na=False) & \
        ~df['名稱'].astype(str).str.contains('筆尖', na=False)
    return _units_revenue(df, m)


def ipad_pencil_third_units(df: pd.DataFrame) -> tuple[int, int]:
    """iPad 副廠筆：類別3=3003、類別6=6093、排除名稱含「筆尖」；回傳 (件數, 金額)"""
    m = (df['類別3代碼'] == 3003.0) & \
        df['類別6代碼'].isin(C6_PENCIL_THIRD) & \
        ~df['名稱'].astype(str).str.contains('筆尖', na=False)
    return _units_revenue(df, m)


def ipad_keyboard_units(df: pd.DataFrame) -> tuple[int, int]:
    """iPad 鍵盤：類別3=3003、類別6=6088；回傳 (件數, 金額)"""
    m = (df['類別3代碼'] == 3003.0) & df['類別6代碼'].isin(C6_IPAD_KB)
    return _units_revenue(df, m)


def watch_screen_prot_units(df: pd.DataFrame) -> tuple[int, int]:
    """Watch 保貼：類別3=3003、類別4=4039、類別6=6077；回傳 (件數, 金額)"""
    m = (df['類別3代碼'] == 3003.0) & (df['類別4代碼'] == 4039.0) & \
        (df['類別6代碼'] == 6077.0)
    return _units_revenue(df, m)


def watch_band_units(df: pd.DataFrame) -> tuple[int, int]:
    """Watch 錶帶：類別3=3003、類別4=4039、類別6=6506；回傳 (件數, 金額)"""
    m = (df['類別3代碼'] == 3003.0) & (df['類別4代碼'] == 4039.0) & \
        df['類別6代碼'].isin(C6_WATCH_BAND)
    return _units_revenue(df, m)


# 服務費（資料轉移/重置系統）：本週其他細項 R/S 欄
SVC_FEE_IOS = '99900948'   # iOS資料轉移/重置系統
SVC_FEE_MAC = '99900947'   # Mac資料轉移/重置系統


def service_fee_units(df: pd.DataFrame, stk_id: str) -> int:
    """服務費件數 = 銷售 + 尾款 − 銷退（不分定價）"""
    m = df['存貨代碼'] == stk_id
    sale = df.loc[m & df['交易類型'].isin(SALE_TYPES), '數量'].sum()
    ret  = df.loc[m & (df['交易類型'] == '銷退'), '數量'].abs().sum()
    return int(sale - ret)


def service_fee_revenue(df: pd.DataFrame, stk_id: str) -> int:
    """服務費金額（含稅）：signed NET 加總，銷退自動扣回（同喇叭金額口徑）"""
    return int(df.loc[df['存貨代碼'] == stk_id, 'NET'].sum())


def calc_misc_metrics(df: pd.DataFrame, start: date, end: date,
                      store_code: str | None, sa_prices: dict) -> dict:
    """BY店 本週其他細項 所需的所有 KPI，回傳 dict"""
    sa_codes = set(sa_prices.keys())
    d = filter_period(df, start, end, store_code)

    # SAcare 檢測新機（按裝置別，使用 cat5=5807 篩選）
    sa_mac     = sacare_checknew_units(d, C6_SA['cpu'],     sa_codes)
    sa_iphone  = sacare_checknew_units(d, C6_SA['iphone'],  sa_codes)
    sa_ipad    = sacare_checknew_units(d, C6_SA['ipad'],    sa_codes)
    sa_watch   = sacare_checknew_units(d, C6_SA['watch'],   sa_codes)
    sa_airpods = sacare_checknew_units(d, C6_SA['airpods'], sa_codes)

    # 活動使用（抵用券贈出/兌換：99901687/99901689；環保/線材回收：99200234/99200251）
    coupon_give, coupon_redeem = coupon_stats(d)
    eco   = recycle_units(d, '99200234')
    cable = recycle_units(d, '99200251')

    # Mysetup（手動填入）：只提供主機總數做分母
    host_total = host_units(d)

    # 喇叭
    spk_with    = speaker_revenue(d, include_momax=True)
    spk_without = speaker_revenue(d, include_momax=False)

    # iPhone 配件
    iphone_host                          = host_units(d, c4_set=C4_IPHONE_HOST)
    iphone_prot_qty, iphone_prot_rev     = accessory_units_revenue(d, 4009.0, C6_SCREEN_PROT)
    iphone_case_qty, iphone_case_rev     = accessory_units_revenue(d, 4009.0, C6_CASE)
    iphone_lens_qty, iphone_lens_rev     = accessory_units_revenue(d, 4009.0, C6_LENS_PROT)

    # iPad 配件
    ipad_host                        = host_units(d, c4_set=C4_IPAD_HOST)
    ipad_pencil1, ipad_pencil1_rev   = ipad_pencil_first_units(d)
    ipad_pencil3, ipad_pencil3_rev   = ipad_pencil_third_units(d)
    ipad_prot_qty, ipad_prot_rev     = accessory_units_revenue(d, C4_IPAD_ACC, C6_SCREEN_PROT)
    ipad_case_qty, ipad_case_rev     = accessory_units_revenue(d, C4_IPAD_ACC, C6_CASE)
    ipad_kb, ipad_kb_rev             = ipad_keyboard_units(d)

    # Watch 配件
    watch_host = host_units(d, c4_set=C4_WATCH_HOST)
    watch_prot, watch_prot_rev = watch_screen_prot_units(d)
    watch_band, watch_band_rev = watch_band_units(d)

    # CPU（Mac）配件 —— 分母用 Mac 主機台數，與 calc_store_metrics 的 cpu_units 同定義
    cpu_host                            = host_units(d, c4_set=C4_MAC_HOST)
    cpu_prot_qty, cpu_prot_rev          = accessory_units_revenue(d, C4_CPU_ACC, C6_SCREEN_PROT)
    cpu_bag_qty, cpu_bag_rev            = accessory_units_revenue(d, C4_CPU_ACC, C6_CPU_BAG)
    cpu_kbfilm_qty, cpu_kbfilm_rev      = accessory_units_revenue(d, C4_CPU_ACC, C6_CPU_KBFILM)
    cpu_adapter_qty, cpu_adapter_rev    = accessory_units_revenue(d, C4_CPU_ACC, C6_CPU_ADAPTER)
    cpu_office_qty, cpu_office_rev      = accessory_units_revenue(d, C4_CPU_ACC, C6_CPU_OFFICE)

    return {
        'sa_mac': sa_mac, 'sa_iphone': sa_iphone, 'sa_ipad': sa_ipad,
        'sa_watch': sa_watch, 'sa_airpods': sa_airpods,
        'sa_total': sa_mac + sa_iphone + sa_ipad + sa_watch + sa_airpods,
        'coupon_give': coupon_give, 'coupon_redeem': coupon_redeem,
        'eco': eco, 'cable': cable, 'host_total': host_total,
        'svc_ios': service_fee_units(d, SVC_FEE_IOS), 'svc_mac': service_fee_units(d, SVC_FEE_MAC),
        'svc_ios_rev': service_fee_revenue(d, SVC_FEE_IOS), 'svc_mac_rev': service_fee_revenue(d, SVC_FEE_MAC),
        'spk_with': spk_with, 'spk_without': spk_without,
        'iphone_host': iphone_host,
        'iphone_prot_qty': iphone_prot_qty, 'iphone_prot_rev': iphone_prot_rev,
        'iphone_case_qty': iphone_case_qty, 'iphone_case_rev': iphone_case_rev,
        'iphone_lens_qty': iphone_lens_qty, 'iphone_lens_rev': iphone_lens_rev,
        'ipad_host': ipad_host,
        'ipad_pencil1': ipad_pencil1, 'ipad_pencil1_rev': ipad_pencil1_rev,
        'ipad_pencil3': ipad_pencil3, 'ipad_pencil3_rev': ipad_pencil3_rev,
        'ipad_prot_qty': ipad_prot_qty, 'ipad_prot_rev': ipad_prot_rev,
        'ipad_case_qty': ipad_case_qty, 'ipad_case_rev': ipad_case_rev,
        'ipad_kb': ipad_kb, 'ipad_kb_rev': ipad_kb_rev,
        'watch_host': watch_host,
        'watch_prot': watch_prot, 'watch_prot_rev': watch_prot_rev,
        'watch_band': watch_band, 'watch_band_rev': watch_band_rev,
        'cpu_host': cpu_host,
        'cpu_prot_qty': cpu_prot_qty,       'cpu_prot_rev': cpu_prot_rev,
        'cpu_bag_qty': cpu_bag_qty,         'cpu_bag_rev': cpu_bag_rev,
        'cpu_kbfilm_qty': cpu_kbfilm_qty,   'cpu_kbfilm_rev': cpu_kbfilm_rev,
        'cpu_adapter_qty': cpu_adapter_qty, 'cpu_adapter_rev': cpu_adapter_rev,
        'cpu_office_qty': cpu_office_qty,   'cpu_office_rev': cpu_office_rev,
    }


# ─── 人員銷售：輔助函式 ────────────────────────────────────────────────
# AirPods 主機：類別4=4014（耳機）扣掉 6070=EarPods，其餘皆為 AirPods
# 改用黑名單制，新機種上市（如 6285 Pro2、6330 Pro3）不會再漏算
C4_AIRPODS_HOST = 4014.0
C6_AIRPODS_EXCL = {6070.0}
C3_AIRPODS_HOST = 3002.0


def airpods_host_units(df: pd.DataFrame) -> int:
    """AirPods 主機台數：類別4=4014 且 類別6∉{6070} 且 類別3=3002（SALE_TYPES 扣銷退）
    與 fill_multistore_excel.py 各 BY店 sheet 的計算邏輯保持一致。
    """
    m = ((df['類別4代碼'] == C4_AIRPODS_HOST)
         & ~df['類別6代碼'].isin(C6_AIRPODS_EXCL)
         & (df['類別3代碼'] == C3_AIRPODS_HOST))
    sale = df.loc[m & df['交易類型'].isin(SALE_TYPES), '數量'].sum()
    ret  = df.loc[m & (df['交易類型'] == '銷退'), '數量'].abs().sum()
    return int(sale - ret)


def arpedia_units(df: pd.DataFrame) -> int:
    """ARpedia 銷售台數：品牌代碼=496（SALE_TYPES 銷售扣銷退）"""
    m = df['品牌代碼'] == BRAND_ARPEDIA
    sale = df.loc[m & df['交易類型'].isin(SALE_TYPES), '數量'].sum()
    ret  = df.loc[m & (df['交易類型'] == '銷退'), '數量'].abs().sum()
    return int(sale - ret)


def airpods_acc_units(df: pd.DataFrame) -> int:
    """AirPods 配件件數：類別4=4069（SALE_TYPES 銷售扣銷退）"""
    m = df['類別4代碼'] == 4069.0
    sale = df.loc[m & df['交易類型'].isin(SALE_TYPES), '數量'].sum()
    ret  = df.loc[m & (df['交易類型'] == '銷退'), '數量'].abs().sum()
    return int(sale - ret)


def calc_person_metrics(df: pd.DataFrame, start: date, end: date,
                        store_code: str | None, sa_prices: dict) -> list[dict]:
    """BY人員銷售：依「員工名稱」分群，回傳每位員工的 KPI list。
    若資料中無「員工名稱」欄位或無資料則回傳空 list。
    每筆 dict 包含：name, iphone_host/acpp_iphone/sa_iphone, ipad_..., watch_...,
    mac_..., airpods_..., iPhone/iPad/Watch配件, airpods_acc, spk_with/without。
    """
    sa_codes = set(sa_prices.keys())
    d = filter_period(df, start, end, store_code)

    if '員工名稱' not in d.columns or d.empty:
        return []

    results = []
    # 依「員工代碼」升冪排序；如欄位不存在則退回依姓名排序
    if '員工代碼' in d.columns:
        pairs = (
            d[['員工代碼', '員工名稱']]
            .dropna(subset=['員工名稱'])
            .drop_duplicates(subset=['員工名稱'])
            .sort_values('員工代碼')
        )
        emp_pairs = list(zip(pairs['員工代碼'].tolist(), pairs['員工名稱'].tolist()))
    else:
        emp_pairs = [('', n) for n in sorted(d['員工名稱'].dropna().unique())]
    for emp_id, emp in emp_pairs:
        ed = d[d['員工名稱'] == emp]

        # ── 主機台數 ──
        iphone_host  = host_units(ed, c4_set=C4_IPHONE_HOST)
        ipad_host    = host_units(ed, c4_set=C4_IPAD_HOST)
        watch_host   = host_units(ed, c4_set=C4_WATCH_HOST)
        mac_host     = host_units(ed, c4_set=C4_MAC_HOST)
        apo_host     = airpods_host_units(ed)

        # ── ACPP+ ──
        acpp_iphone  = acpp_units_by_device(ed, 'iphone')
        acpp_ipad    = acpp_units_by_device(ed, 'ipad')
        acpp_watch   = acpp_units_by_device(ed, 'watch')
        acpp_mac     = acpp_units_by_device(ed, 'mac')
        acpp_airpods = acpp_units_by_device(ed, 'airpods')

        # ── SAcare ──
        sa_iphone  = sacare_units(ed, C6_SA['iphone'],  sa_codes)
        sa_ipad    = sacare_units(ed, C6_SA['ipad'],    sa_codes)
        sa_watch   = sacare_units(ed, C6_SA['watch'],   sa_codes)
        sa_mac     = sacare_units(ed, C6_SA['cpu'],     sa_codes)
        sa_airpods = sacare_units(ed, C6_SA['airpods'], sa_codes)

        # ── iPhone 配件 ──
        iphone_prot, _ = accessory_units_revenue(ed, 4009.0, C6_SCREEN_PROT)
        iphone_case, _ = accessory_units_revenue(ed, 4009.0, C6_CASE)
        iphone_lens, _ = accessory_units_revenue(ed, 4009.0, C6_LENS_PROT)

        # ── iPad 配件 ──
        ipad_pencil1, _ = ipad_pencil_first_units(ed)
        ipad_pencil3, _ = ipad_pencil_third_units(ed)
        ipad_prot, _ = accessory_units_revenue(ed, C4_IPAD_ACC, C6_SCREEN_PROT)
        ipad_case, _ = accessory_units_revenue(ed, C4_IPAD_ACC, C6_CASE)
        ipad_kb,      _ = ipad_keyboard_units(ed)

        # ── Watch 配件 ──
        watch_prot, _ = watch_screen_prot_units(ed)
        watch_band, _ = watch_band_units(ed)

        # ── AirPods 配件 ──
        apo_acc = airpods_acc_units(ed)

        # ── 喇叭 ──
        spk_with    = speaker_revenue(ed, include_momax=True)
        spk_without = speaker_revenue(ed, include_momax=False)

        results.append({
            'emp_id':       emp_id,
            'name':         emp,
            'iphone_host':  iphone_host,  'acpp_iphone':  acpp_iphone,  'sa_iphone':  sa_iphone,
            'ipad_host':    ipad_host,    'acpp_ipad':    acpp_ipad,    'sa_ipad':    sa_ipad,
            'watch_host':   watch_host,   'acpp_watch':   acpp_watch,   'sa_watch':   sa_watch,
            'mac_host':     mac_host,     'acpp_mac':     acpp_mac,     'sa_mac':     sa_mac,
            'airpods_host': apo_host,     'acpp_airpods': acpp_airpods, 'sa_airpods': sa_airpods,
            'iphone_prot':  iphone_prot,  'iphone_case':  iphone_case,  'iphone_lens': iphone_lens,
            'ipad_pencil1': ipad_pencil1, 'ipad_pencil3': ipad_pencil3,
            'ipad_prot':    ipad_prot,    'ipad_case':    ipad_case,    'ipad_kb':    ipad_kb,
            'watch_prot':   watch_prot,   'watch_band':   watch_band,
            'airpods_acc':  apo_acc,
            'spk_with':     spk_with,     'spk_without':  spk_without,
        })
    return results


# ---------------------------------------------------------------------------
# 機種週別台數（Apple 財年週 W01~W13 + 上一季 W13 參考欄）
# ---------------------------------------------------------------------------

def fy_end(year: int) -> date:
    """Apple 財年結束日 = 該年 9 月最後一個週六。"""
    d = date(year, 9, 30)
    return d - timedelta(days=(d.weekday() - 5) % 7)


def fy_week(d: date) -> tuple[int, int, int]:
    """回傳 (財年, 季, 該季第幾週)。53 週的財年 Q1 為 14 週。"""
    fy = d.year if d <= fy_end(d.year) else d.year + 1
    start = fy_end(fy - 1) + timedelta(days=1)
    wk = (d - start).days // 7 + 1
    q1 = 14 if ((fy_end(fy) - start).days + 1) // 7 == 53 else 13
    if wk <= q1:
        return fy, 1, wk
    n = wk - q1
    return fy, (n - 1) // 13 + 2, (n - 1) % 13 + 1


def snap_week_end(d: date) -> date:
    """把任意日期對齊到它所屬那一週（週日~週六）的週六。

    週報的日期欄只是 <input type="date">，沒擋非週六；不對齊的話整組
    財年週界線會跟著歪掉（例如變成週四~週四）而且不會報錯。
    """
    return d + timedelta(days=(5 - d.weekday()) % 7)


def class_week_columns(wk_end: date) -> list[tuple[str, date, date]]:
    """wk_end 所屬財年季的欄位定義：上一季末週參考欄 + 本季 W01~W13。

    回傳 [(標題, 週起, 週迄), ...]，週起=週日、週迄=週六。
    """
    wk_end = snap_week_end(wk_end)
    fy, q, wk = fy_week(wk_end)
    q_w1_end = wk_end - timedelta(days=7 * (wk - 1))          # 本季 W01 的週六
    n_weeks = 14 if (q == 1 and fy_week(q_w1_end + timedelta(days=7 * 13))[2] == 14) else 13
    # 參考欄＝上一季最後一週。53 週財年的 Q1 有 14 週，所以標題不能寫死 W13。
    prev_end = q_w1_end - timedelta(days=7)
    cols = [(f'W{fy_week(prev_end)[2]:02d}', prev_end - timedelta(days=6), prev_end)]
    for i in range(n_weeks):
        end = q_w1_end + timedelta(days=7 * i)
        cols.append((f'W{i + 1:02d}', end - timedelta(days=6), end))
    return cols


def _class_masks(df: pd.DataFrame, mapping: dict):
    """依對照表產生 (群組索引, 標籤, mask) 清單與各群組的 scope mask。"""
    def scope_mask(sc):
        # 認證機一律不計入機種表（與每日追蹤主機報表口徑一致）
        m = ~df['品牌代碼'].isin(CERT_BRANDS)
        if 'cat3' in sc:     m &= df['類別3代碼'] == float(sc['cat3'])
        if 'cat4' in sc:     m &= df['類別4代碼'] == float(sc['cat4'])
        if 'cat4_in' in sc:  m &= df['類別4代碼'].isin([float(x) for x in sc['cat4_in']])
        if 'cat5' in sc:     m &= df['類別5代碼'] == float(sc['cat5'])
        if 'cat5_not_in' in sc: m &= ~df['類別5代碼'].isin([float(x) for x in sc['cat5_not_in']])
        if 'cat4_min' in sc: m &= df['類別4代碼'] >= float(sc['cat4_min'])
        if 'cat4_max' in sc: m &= df['類別4代碼'] <= float(sc['cat4_max'])
        if 'cat6_in' in sc:  m &= df['類別6代碼'].isin([float(x) for x in sc['cat6_in']])
        if 'brand' in sc:    m &= df['品牌代碼'] == float(sc['brand'])
        for kw in sc.get('name_not_like', []):
            m &= ~df['名稱'].str.upper().str.contains(kw.upper(), regex=False, na=False)
        return m

    items, scopes = [], []
    for gi, g in enumerate(mapping['groups']):
        sm = scope_mask(g.get('scope', {}))
        scopes.append(sm)
        for c in g['classes']:
            if 'cat6' in c:
                m = df['類別6代碼'].isin([float(x) for x in c['cat6']])
            else:
                m = df['存貨代碼'].isin(c['stk_id'])
            items.append((gi, c['label'], sm & m))
    return items, scopes


def _cat6_names(ids) -> dict:
    """查 cat6 名稱（給自動成列的新機當顯示名）。查不到就回空、由呼叫端退回品名。"""
    ids = [int(i) for i in ids if i == i]
    if not ids:
        return {}
    try:
        df = _run_epb_query(
            f"select cat6_id, name from stkcat6 where cat6_id in ({','.join(map(str, ids))})")
        return {float(r['CAT6_ID']): r['NAME'] for _, r in df.iterrows()}
    except Exception:
        return {}


def units_by_class_week(df: pd.DataFrame, wk_end: date, mapping: dict):
    """各機種 × 財年週台數。台數 = SALE_TYPES(銷售+尾款) − 銷退，與 host_units 同口徑。

    對照表沒列到的新機不會被漏掉：只要落在群組 scope 內，就自動成為該群組
    最後一列（用 EPB 的 cat6 名稱當暫時 Class Name，標 auto=True 供上色），
    並照常計入群組合計。要完全不計的品項放 mapping['ignore_cat6']。

    回傳 (cols, rows)：
      cols = [(標題, 起, 迄), ...]，第一欄為上一季 W13 參考欄
      rows = [{'group':.., 'label':.., 'units':[...], 'auto':bool}, ...]
    """
    cols = class_week_columns(wk_end)
    d = df['單據日期'].dt.date
    sign = df['數量'].where(df['交易類型'].isin(SALE_TYPES),
                           -df['數量'].abs().where(df['交易類型'] == '銷退', 0))
    sign = sign.where(df['交易類型'].isin(SALE_TYPES | {'銷退'}), 0)
    span = (d >= cols[0][1]) & (d <= min(cols[-1][2], wk_end))

    ignore = [float(x) for x in mapping.get('ignore_cat6', [])]
    if ignore:
        keep = ~df['類別6代碼'].isin(ignore)
        sign = sign.where(keep, 0)

    # 只統計到報表週為止：勾「月累積延伸到月底」時資料會載入到月底，
    # 不設限就會讓「還沒過完的下一週」冒出半週數字，與標題的「截至 Wxx」打架。
    def weeks(mask):
        out = []
        for _, s, e in cols:
            if s > wk_end:
                out.append(0)
            else:
                out.append(int(sign[mask & (d >= s) & (d <= min(e, wk_end))].sum()))
        return out

    items, scopes = _class_masks(df, mapping)
    covered = pd.Series(False, index=df.index)
    for _, _, m in items:
        covered |= m
    by_group = {}
    for gi, label, m in items:
        by_group.setdefault(gi, []).append((label, m))

    # 各群組 scope 內、沒對到任何機種、且該期間有異動的品項 → 自動成列。
    # 分群鍵跟著該群組定義機種的方式走：用 cat6 定義的就依 cat6，
    # 用料號定義的（如 Pencil，全系列共用 cat6 6100）就依料號，
    # 否則不同新機會被擠成同一列、標籤還會是無意義的大類名稱。
    auto_by_group, all_new = {}, set()
    for gi, g in enumerate(mapping['groups']):
        leak = scopes[gi] & ~covered & span & (sign != 0)
        if not leak.any():
            continue
        by_stk = any('stk_id' in c for c in g['classes'])
        key = '存貨代碼' if by_stk else '類別6代碼'
        vals = sorted(x for x in df.loc[leak, key].dropna().unique())
        auto_by_group[gi] = (key, vals)
        if not by_stk:
            all_new.update(vals)
    names = _cat6_names(all_new)

    rows = []
    for gi, g in enumerate(mapping['groups']):
        for label, m in by_group.get(gi, []):
            rows.append({'group': g['name'], 'label': label,
                         'units': weeks(m), 'auto': False})
        key, vals = auto_by_group.get(gi, (None, []))
        for v in vals:
            m = scopes[gi] & ~covered & (df[key] == v)
            stk_name = df.loc[m, '名稱'].iloc[0] if m.any() else ''
            if key == '存貨代碼':
                label = f'{stk_name}（新，料號 {v}）'
            else:
                label = f'{names.get(v, stk_name) or f"cat6 {int(v)}"}（新，cat6 {int(v)}）'
            rows.append({'group': g['name'], 'label': label,
                         'units': weeks(m), 'auto': True})
    return cols, rows


# ─── 首賣比較（新 iPhone 首賣：新品搭售率）──────────────────────────────
# 機型歸屬靠品名：配件/保固品名寫的是「iPhone 18 Pro/Pro Max」「iPhone 17/17 Pro」
# 「S.A CARE … iPhone 16 Pro /16 Pro Max / 17 Pro /17 Pro Max / Air」這類。
# 一個品名可對到多個機型（通用款），每個機型各算一次、合計只算一次。
# 型號字樣後面不可緊接英數或小數點，避免「2.5D」「3D」被當成代數。
_LAUNCH_TOKEN = re.compile(r'\s*([/&]|(?:\d{2}E?|PRO|MAX|PLUS|AIR|MINI)(?![A-Z0-9.]))')


def launch_model_key(s: str) -> str:
    """設定檔的機型字樣 → 比對用 key（大寫、單空白），例 '18 Pro Max' → '18 PRO MAX'"""
    return ' '.join(str(s).upper().split())


def launch_model_keys(name: str) -> set[str]:
    """品名提到的 iPhone 機型 → {'17', '17 PRO', 'AIR', ...}

    規則：以「/」或「&」分段；段內沒寫代數就沿用前一段（「17 Pro / Pro Max」）；
    只有代數、下一段是不同代數且有後綴時共用後綴（「18/17 Pro Max」＝18 Pro Max＋17 Pro Max）；
    Air 沒有代數。
    """
    keys = set()
    for chunk in str(name).upper().split('IPHONE')[1:]:
        toks, pos = [], 0
        while (m := _LAUNCH_TOKEN.match(chunk, pos)):
            toks.append(m.group(1))
            pos = m.end()
        segs, cur = [], []
        for t in toks + ['/']:
            if t in '/&':
                if cur:
                    gen = next((x for x in cur if x[0].isdigit()), None)
                    segs.append((gen, ' '.join(x for x in cur if not x[0].isdigit())))
                cur = []
            else:
                cur.append(t)
        prev_gen = None
        for i, (gen, suf) in enumerate(segs):
            if suf == 'AIR':
                keys.add('AIR')
                continue
            gen = gen or prev_gen
            if gen is None:
                continue
            if not suf and i + 1 < len(segs):
                n_gen, n_suf = segs[i + 1]
                if n_gen and n_gen != gen and n_suf and n_suf != 'AIR':
                    suf = n_suf
            keys.add(f'{gen} {suf}'.strip())
            prev_gen = gen
    return keys


# 機型配件表的項目：(key, 類別6 集合)
LAUNCH_ACC_ITEMS = [('保貼', C6_SCREEN_PROT), ('保護殼', C6_CASE), ('鏡頭貼', C6_LENS_PROT)]


def _gift_mask(d: pd.DataFrame) -> pd.Series:
    """贈品（搭贈）：單價 0 的銷售列與其銷退"""
    return (d['NET'] == 0) & d['交易類型'].isin({'銷售', '銷退'})


def launch_attach(df: pd.DataFrame, start: date, end: date, store_code: str | None,
                  models: list[dict]) -> dict:
    """首賣機型的台數與 iPhone 配件（保貼／保護殼／鏡頭貼）件數、金額。

    models = 設定檔的機型清單 [{'label', 'cat6', '品名'}]
    - 台數：類別3=3001、類別4=4004、類別6=機型 cat6，排除認證機品牌，銷售＋尾款－銷退
    - 配件：類別4=4009，依品名判機型（launch_model_keys）；件數含贈品、金額 signed NET，
      與 accessory_units_revenue 同口徑。通用款（如 17/17 Pro）在每個機型各算一次，
      所以 total 是「對到任一款」的不重複件數，不等於各機型相加。
    回傳 {'models': {label: {'host', '保貼', '保貼_金額', …}}, 'total': {...},
          'acc_other': {item: 對不到機型的件數}}
    """
    d = filter_period(df, start, end, store_code)
    key_to_label = {launch_model_key(m['品名']): m['label'] for m in models}

    host_base = (d['類別3代碼'] == 3001.0) & (d['類別4代碼'] == 4004.0) & \
        ~d['品牌代碼'].isin(CERT_BRANDS)
    acc_base = d['類別4代碼'] == 4009.0
    # 只對配件列解析品名；用 frozenset 避免整欄共用同一個可變物件
    acc_labels = d.loc[acc_base, '名稱'].map(
        lambda s: frozenset(key_to_label[k] for k in launch_model_keys(s) if k in key_to_label))

    def acc_mask(pred) -> pd.Series:
        """配件列中符合 pred(該列對到的機型集合) 的遮罩"""
        m = pd.Series(False, index=d.index)
        if len(acc_labels):
            m.loc[acc_labels.index] = acc_labels.map(pred)
        return m

    res = {'models': {}, 'total': {}, 'acc_other': {}}
    for m in models:
        lab = m['label']
        mine = acc_mask(lambda s, lab=lab: lab in s)
        r = {'host': _units_revenue(d, host_base & (d['類別6代碼'] == float(m['cat6'])))[0]}
        for item, c6 in LAUNCH_ACC_ITEMS:
            r[item], r[f'{item}_金額'] = _units_revenue(d, mine & d['類別6代碼'].isin(c6))
        res['models'][lab] = r

    any_hit, no_hit = acc_mask(bool), acc_mask(lambda s: not s)
    res['total']['host'] = sum(r['host'] for r in res['models'].values())
    for item, c6 in LAUNCH_ACC_ITEMS:
        in_item = d['類別6代碼'].isin(c6)
        res['total'][item], res['total'][f'{item}_金額'] = \
            _units_revenue(d, any_hit & in_item)
        res['acc_other'][item] = _units_revenue(d, no_hit & in_item)[0]
    return res


def launch_acc_ranking(df: pd.DataFrame, start: date, end: date, top: int = 20) -> list[tuple]:
    """iPhone 配件（4009）銷售排名，排除贈品，依金額由大到小 → [(品名, 件數, 金額)]"""
    d = filter_period(df, start, end)
    d = d[(d['類別4代碼'] == 4009.0) & ~_gift_mask(d)]
    rows = []
    for _, g in d.groupby('存貨代碼'):
        u, amt = _units_revenue(g, pd.Series(True, index=g.index))
        name = g.loc[g['NET'].idxmax(), '名稱'] if len(g) else ''
        rows.append((name, u, amt))
    rows.sort(key=lambda x: -x[2])
    return rows[:top]
