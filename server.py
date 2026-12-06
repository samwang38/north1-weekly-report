#!/usr/bin/env python3
"""北一區週報產生器 — 本機 Web 工具"""
import json, os, sys, time, threading, traceback, urllib.parse, uuid
from calendar import monthrange
from datetime import date, datetime, timedelta
from http.server import SimpleHTTPRequestHandler, ThreadingHTTPServer
from io import BytesIO
from pathlib import Path

ROOT         = Path(__file__).resolve().parent
STATIC_ROOT  = ROOT / 'static'
TEMPLATE     = ROOT / 'template' / '北一區週報_優化.xlsx'
REGION_NAME  = '北一區'   # 合計列與結構檢查用；北二版改成 '北二區'
SA_FILE      = ROOT / 'data' / 'SAcare對應價目表.xlsx'
TRAFFIC_FILE = ROOT / 'data' / 'traffic_cache.json'
CLASS_MAP_FILE = ROOT / 'data' / '機種對照.json'
LOCAL_CONFIG = ROOT / 'local_config.json'   # 帳密/編制人數，不上 git

# 保固合計搭售率目標（合計搭售率欄 → 目標%）：未達標轉紅字。
# BY店 各表與首賣比較分頁共用。
WARRANTY_TARGETS = {7: 0.60, 13: 0.40, 19: 0.50, 25: 0.30, 32: 0.35}


def _load_local_config() -> dict:
    try:
        return json.loads(LOCAL_CONFIG.read_text(encoding='utf-8'))
    except Exception:
        return {}


def _save_local_config(cfg: dict):
    LOCAL_CONFIG.write_text(json.dumps(cfg, ensure_ascii=False, indent=2),
                            encoding='utf-8')


sys.path.insert(0, str(ROOT))
import multistore_engine as eng
from openpyxl import load_workbook

JOBS = {}
_LOCK = threading.Lock()


# ─── 人流快取（插件背景推送）─────────────────────────────────
def _load_traffic() -> dict:
    """讀取人流快取 → {storeCode: {'YYYY-MM-DD': visitors}}"""
    try:
        with open(TRAFFIC_FILE, encoding='utf-8') as f:
            return json.load(f).get('stores', {})
    except Exception:
        return {}


_TRAFFIC_LOCK = threading.Lock()   # 插件推送與產報抓取可能同時寫快取


def _save_traffic(stores: dict):
    TRAFFIC_FILE.parent.mkdir(parents=True, exist_ok=True)
    # 先寫暫存檔再換名：直接覆寫時，另一邊剛好讀到寫一半的檔會當成空快取，
    # 合併後寫回就把整份歷史人流蓋掉
    tmp = TRAFFIC_FILE.with_suffix('.tmp')
    with open(tmp, 'w', encoding='utf-8') as f:
        json.dump({'updated': time.strftime('%Y-%m-%d %H:%M:%S'),
                   'stores': stores}, f, ensure_ascii=False)
    os.replace(tmp, TRAFFIC_FILE)


def _merge_traffic(stores: dict):
    """併入 {storeCode: {'YYYY-MM-DD': visitors}}（同店同日覆寫，保留其他日期）"""
    with _TRAFFIC_LOCK:
        cur = _load_traffic()
        for code, days in stores.items():
            cur.setdefault(str(code), {}).update({str(d): int(v) for d, v in days.items()})
        _save_traffic(cur)


def _traffic_fetch_starts(stores: dict, codes, start: date, end: date,
                          refresh_days: int = 14) -> dict:
    """ShopperTrak 每店從哪天抓起：快取裡第一個缺的日期，或最近 refresh_days 天
    （近期數字 ShopperTrak 可能還在補，一律重抓），取較早者。
    店休日 ShopperTrak 會回 0、不會缺列，所以「快取沒有這天」就是真的缺。"""
    recent = date.today() - timedelta(days=refresh_days)
    out = {}
    for code in codes:
        have = stores.get(code, {})
        first_missing = next((start + timedelta(days=i)
                              for i in range((end - start).days + 1)
                              if (start + timedelta(days=i)).isoformat() not in have), None)
        out[code] = max(start, min(first_missing or recent, recent))
    return out


_TRAFFIC_PERIOD_LABEL = {'wk': '本週', 'pw': '上週', 'mtd': '本月', 'pm_same': '上月同期',
                         'lymo': '去年同月', 'ytd_cy': '今年累積', 'ytd_ly': '去年累積'}


def _warn_traffic_gaps(stores: dict, periods: dict, log):
    """有計數器的門市，報表用到的區間缺天數就警告（加總照算 → 人流偏低、提袋率偏高）"""
    import shoppertrak
    today = date.today()
    for code, name in eng.STORES.items():
        if code not in shoppertrak.SITE_IDS:
            continue
        have = stores.get(code, {})
        gaps = []
        for p, label in _TRAFFIC_PERIOD_LABEL.items():
            _df, s, e = periods[p]
            e = min(e, today - timedelta(days=1))   # 今天還沒過完、延伸到月底的未來日都不算缺
            n = sum((s + timedelta(days=i)).isoformat() not in have
                    for i in range((e - s).days + 1))
            if n:
                gaps.append(f'{label}缺 {n} 天')
        if gaps:
            log(f'⚠️ 人流資料不齊：{name} {"、".join(gaps)}（人流偏低、提袋率偏高）')


def _traffic_sum(stores: dict, code: str, start: date, end: date) -> int:
    """加總某店在 [start, end] 區間的每日人流"""
    days = stores.get(code, {})
    s, e = start.isoformat(), end.isoformat()
    return int(sum(v for d, v in days.items() if s <= d <= e))


# ─── 預設本週結束日（最近一個週六）─────────────────────────────
def _last_saturday() -> date:
    today = date.today()
    days = (today.weekday() + 2) % 7   # Sat→0, Sun→1, Mon→2, …
    return today - timedelta(days=days if days else 7)


# ─── 由本週結束日推算各區間（供自訂模式預先帶入）───────────────
def _compute_periods(wk_end: date, use_full_month: bool = False) -> dict:
    WK_START = wk_end - timedelta(days=6)
    PW_END   = WK_START - timedelta(days=1)
    PW_START = PW_END - timedelta(days=6)
    if WK_START.month != wk_end.month:
        MTD_START = date(WK_START.year, WK_START.month, 1)
        MTD_END   = date(WK_START.year, WK_START.month,
                         monthrange(WK_START.year, WK_START.month)[1])
    else:
        MTD_START = date(wk_end.year, wk_end.month, 1)
        MTD_END   = (date(wk_end.year, wk_end.month,
                          monthrange(wk_end.year, wk_end.month)[1])
                     if use_full_month else wk_end)
    _pm_y = MTD_START.year if MTD_START.month > 1 else MTD_START.year - 1
    _pm_m = MTD_START.month - 1 if MTD_START.month > 1 else 12
    PM_START = date(_pm_y, _pm_m, 1)
    PM_END   = date(_pm_y, _pm_m, min(MTD_END.day, monthrange(_pm_y, _pm_m)[1]))  # 上月同期
    LYMO_START = date(MTD_START.year - 1, MTD_START.month, 1)
    LYMO_END   = date(LYMO_START.year, LYMO_START.month,
                      min(MTD_END.day, monthrange(LYMO_START.year, LYMO_START.month)[1]))
    return {
        'wk':     (WK_START.isoformat(),   wk_end.isoformat()),
        'pw':     (PW_START.isoformat(),   PW_END.isoformat()),
        'mtd':    (MTD_START.isoformat(),  MTD_END.isoformat()),
        'pm':     (PM_START.isoformat(),   PM_END.isoformat()),
        'lymo':   (LYMO_START.isoformat(), LYMO_END.isoformat()),
        'ytd_cy': (date(MTD_END.year, 1, 1).isoformat(),  MTD_END.isoformat()),
        'ytd_ly': (date(LYMO_END.year, 1, 1).isoformat(), LYMO_END.isoformat()),
    }


# ─── 核心填充邏輯 ─────────────────────────────────────────────
def _fill_workbook(wk_end: date, log, use_full_month: bool = False,
                   custom_periods: dict = None) -> bytes:
    from openpyxl import load_workbook as _lw
    from openpyxl.utils import get_column_letter as _gcl
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import Font as _Font

    _RED_FONT = _Font(color='FFFF0000')

    WK_START = wk_end - timedelta(days=6)
    PW_END   = WK_START - timedelta(days=1)
    PW_START = PW_END - timedelta(days=6)

    # MTD（跨月時用 WK_START 那個月；use_full_month 時延伸到月底）
    if WK_START.month != wk_end.month:
        MTD_START = date(WK_START.year, WK_START.month, 1)
        MTD_END   = date(WK_START.year, WK_START.month,
                         monthrange(WK_START.year, WK_START.month)[1])
    else:
        MTD_START = date(wk_end.year, wk_end.month, 1)
        if use_full_month:
            MTD_END = date(wk_end.year, wk_end.month,
                           monthrange(wk_end.year, wk_end.month)[1])
        else:
            MTD_END = wk_end

    _pm_y  = MTD_START.year if MTD_START.month > 1 else MTD_START.year - 1
    _pm_m  = MTD_START.month - 1 if MTD_START.month > 1 else 12
    PM_SAME_START = date(_pm_y, _pm_m, 1)
    PM_SAME_END   = date(_pm_y, _pm_m, min(MTD_END.day, monthrange(_pm_y, _pm_m)[1]))
    PM_START = PM_SAME_START
    PM_END   = date(_pm_y, _pm_m, monthrange(_pm_y, _pm_m)[1])

    LYMO_START = date(MTD_START.year - 1, MTD_START.month, 1)
    LYMO_END   = date(LYMO_START.year, LYMO_START.month,
                      min(MTD_END.day, monthrange(LYMO_START.year, LYMO_START.month)[1]))

    LYW_START = WK_START - timedelta(weeks=52)
    LYW_END   = wk_end   - timedelta(weeks=52)
    YTD_S_CY  = date(MTD_END.year, 1, 1);  YTD_E_CY = MTD_END
    YTD_S_LY  = date(LYMO_END.year, 1, 1); YTD_E_LY = LYMO_END

    # 自訂模式：每組區間直接採用使用者輸入（上月同期=上月整月=使用者填的上月）
    if custom_periods:
        cp = custom_periods
        WK_START, wk_end          = cp['wk']
        PW_START, PW_END          = cp['pw']
        MTD_START, MTD_END        = cp['mtd']
        PM_START, PM_END          = cp['pm']
        PM_SAME_START, PM_SAME_END = cp['pm']
        LYMO_START, LYMO_END      = cp['lymo']
        YTD_S_CY, YTD_E_CY        = cp['ytd_cy']
        YTD_S_LY, YTD_E_LY        = cp['ytd_ly']
        LYW_START = WK_START - timedelta(weeks=52)
        LYW_END   = wk_end   - timedelta(weeks=52)

    # 季累積（QTD）：財年季起始日 ~ 本週結束日。
    # 季 = 13 個「週日～週六」（53 週財年的 Q1 為 14 週），任何一週都完整落在單一季內。
    # 刻意不受 use_full_month 影響 —— 那會把還沒發生的日子算進搭售佔比。
    FY, FQ, FQW, QTD_START, _Q_END = eng.fiscal_period(wk_end)
    QTD_END = wk_end

    STORE_CODES = list(eng.STORES.keys())

    log(f'本週: {WK_START} ~ {wk_end}  |  上週: {PW_START} ~ {PW_END}')
    log(f'MTD: {MTD_START}~{MTD_END}  PM_SAME: {PM_SAME_START}~{PM_SAME_END}')
    log(f'LYMO: {LYMO_START}~{LYMO_END}')

    log('載入今年銷售資料（EPB）…')
    # 跨月週(如 6/28~7/4)時 YTD_E_CY=MTD_END=6/30，載入須延伸到 wk_end 才不會漏本週的 7 月資料
    LAUNCH = _launch_periods(wk_end)
    cy_end = max(wk_end, MTD_END, YTD_E_CY)
    if LAUNCH:
        cy_end = max(cy_end, LAUNCH['p3'][0][1], LAUNCH['cum'][0][1])
    # 1 月的週報「上週/上月/上月同期」落在去年 12 月，起始日也要往前延伸才不會整欄變 0
    # QTD_START 必須納入：跨年的季（如 FY27 Q2 起於 2026-12-27）會早於 YTD_S_CY，
    # 漏掉就是「1 月週報缺料」那類截斷 bug 的翻版。
    # 機種週別台數要多帶「上一季 W13」參考欄，比 QTD_START 還早一週
    CLS_COLS  = eng.class_week_columns(wk_end)
    CLS_START = CLS_COLS[0][1]
    # AAR 轉單：判員工主掛門市要回看 wk_end 前 N 天，1 月時會跨到去年
    HOME_START = wk_end - timedelta(days=eng.AAR_HOME_DAYS - 1)
    cy_start = min(YTD_S_CY, WK_START, PW_START, MTD_START, PM_START, PM_SAME_START,
                   QTD_START, CLS_START, HOME_START)
    # 首賣比較：今年首賣日可能早於 1/1（年初的週報），去年累積會超過 LYMO_END
    if LAUNCH:
        cy_start = min(cy_start, LAUNCH['cum'][0][0])
    df_cy = eng.load_from_epb(cy_start, cy_end, store_codes=STORE_CODES)
    log(f'  今年資料：{len(df_cy):,} 筆')

    ly_end = max(LYW_END, LYMO_END, YTD_E_LY)
    ly_start = min(YTD_S_LY, LYW_START, LYMO_START)
    if LAUNCH:
        # 首三天窗是固定 3 天，可能比累積窗還晚結束（週報結束日在首賣後第 1~2 天時），
        # 兩個窗都要算進載入範圍，否則去年的第 3 天會被截掉
        ly_start = min(ly_start, LAUNCH['cum'][1][0], LAUNCH['p3'][1][0])
        ly_end = max(ly_end, LAUNCH['cum'][1][1], LAUNCH['p3'][1][1])
    log('載入去年銷售資料（EPB）…')
    df_ly = eng.load_from_epb(ly_start, ly_end, store_codes=STORE_CODES)
    log(f'  去年資料：{len(df_ly):,} 筆')

    sa_prices = eng.load_sacare_prices(str(SA_FILE))
    sa_codes  = set(sa_prices.keys())

    log('計算各期指標…')

    def rate(num, den):
        return round(num / den, 4) if den else 0.0

    def pct(new, old):
        return round((new - old) / abs(old), 4) if old else 0.0

    # 週區間（本週／上週／去年同週）排除月底禮券回補，週對週才看得出真實差異
    df_cy_wk = eng.drop_voucher_refill(df_cy)
    df_ly_wk = eng.drop_voucher_refill(df_ly)
    PERIODS = {
        'wk':      (df_cy_wk, WK_START,      wk_end),
        'pw':      (df_cy_wk, PW_START,      PW_END),
        'mtd':     (df_cy, MTD_START,     MTD_END),
        'pm_same': (df_cy, PM_SAME_START, PM_SAME_END),
        'pm':      (df_cy, PM_START,      PM_END),
        'lyw':     (df_ly_wk, LYW_START,     LYW_END),
        'lymo':    (df_ly, LYMO_START,    LYMO_END),
        'qtd':     (df_cy, QTD_START,     QTD_END),
        'ytd_cy':  (df_cy, YTD_S_CY,      YTD_E_CY),
        'ytd_ly':  (df_ly, YTD_S_LY,      YTD_E_LY),
    }
    M = {}; A = {}
    rows_stores = STORE_CODES + ['ALL']
    for period, (df, s, e) in PERIODS.items():
        M[period] = {}; A[period] = {}
        for code in rows_stores:
            sc = None if code == 'ALL' else code
            M[period][code] = eng.calc_store_metrics(df, s, e, sc, sa_prices)
            A[period][code] = eng.calc_accessory_by_c4(df, s, e, sc, sa_codes)

    MISC_WK = {}; MISC_PW = {}; MISC_MTD = {}
    for code in rows_stores:
        sc = None if code == 'ALL' else code
        MISC_WK[code]  = eng.calc_misc_metrics(df_cy_wk, WK_START, wk_end,    sc, sa_prices)
        MISC_PW[code]  = eng.calc_misc_metrics(df_cy_wk, PW_START, PW_END,    sc, sa_prices)
        MISC_MTD[code] = eng.calc_misc_metrics(df_cy, MTD_START, MTD_END,  sc, sa_prices)

    # 來客數：嘗試用 Playwright 自動登入 ShopperTrak 抓最新每日來客數，灌進快取
    # （任何一步失敗都只記 log 略過，改用既有快取/留白，週報其餘照常產生）
    _st_cfg = _load_local_config().get('shoppertrak', {})
    if _st_cfg.get('username') and _st_cfg.get('password'):
        try:
            import shoppertrak
            codes = [c for c in STORE_CODES if c in shoppertrak.SITE_IDS]
            # 只抓快取缺的日期＋最近兩週（快取齊全時從近 22 個月縮成約 14 天）
            starts = _traffic_fetch_starts(_load_traffic(), codes, YTD_S_LY, cy_end)
            log('登入 ShopperTrak 抓取來客數…')
            fetched = shoppertrak.fetch_all(codes, YTD_S_LY, cy_end,
                                            _st_cfg['username'], _st_cfg['password'], log,
                                            starts=starts)
            if fetched:
                _merge_traffic(fetched)
                log(f'來客數已更新：{len(fetched)} 店')
        except Exception as e:
            log(f'（來客數自動抓取略過：{e}）')
    else:
        log('（未設定 ShopperTrak 帳密，略過自動抓來客數）')

    # 人流：依期間加總每店每日人流（羅東無計數器，維持公式不填）
    _traffic = _load_traffic()
    TRAFFIC = {}
    for period, (df, s, e) in PERIODS.items():
        TRAFFIC[period] = {c: _traffic_sum(_traffic, c, s, e) for c in STORE_CODES}
    if _traffic:
        log(f'人流快取：{len(_traffic)} 店有資料')
        _warn_traffic_gaps(_traffic, PERIODS, log)
    else:
        log('人流快取：無（人流欄留空，可由插件背景推送）')

    log('指標計算完成，載入範本…')
    wb = _lw(str(TEMPLATE))

    # ── 格式輔助 ──────────────────────────────────────────────────
    FMT_INT = '#,##0'
    FMT_PCT = '0.00%'

    def _set(ws, r, c, val, fmt=FMT_INT):
        cell = ws.cell(r, c)
        cell.value = val
        cell.number_format = fmt

    def _fml_diff(ws, r, c_new, c_old, r_ref=None):
        """差值公式：=NEW-OLD，整數格式"""
        rr = r_ref or r
        cell = ws.cell(r, c_new + 1 if False else c_new)
        # 直接用 offset 計算 formula col
        new_ref = f'{_gcl(c_new)}{rr}'
        old_ref = f'{_gcl(c_old)}{rr}'
        ws.cell(r, c_new).value = f'={new_ref}-{old_ref}'
        ws.cell(r, c_new).number_format = FMT_INT

    def _fml_pct(ws, r, c_out, c_new, c_old):
        """百分比公式：=(NEW-OLD)/ABS(OLD)，百分比格式"""
        new_ref = f'{_gcl(c_new)}{r}'
        old_ref = f'{_gcl(c_old)}{r}'
        ws.cell(r, c_out).value = f'=IF({old_ref}=0,0,({new_ref}-{old_ref})/ABS({old_ref}))'
        ws.cell(r, c_out).number_format = FMT_PCT

    def _fml_rate(ws, r, c_out, c_num, c_den):
        """比率公式：=NUM/DEN，百分比格式"""
        num_ref = f'{_gcl(c_num)}{r}'
        den_ref = f'{_gcl(c_den)}{r}'
        ws.cell(r, c_out).value = f'=IF({den_ref}=0,0,{num_ref}/{den_ref})'
        ws.cell(r, c_out).number_format = FMT_PCT

    def _fml_sum(ws, r_total, c, r_start, r_end):
        """SUM 公式：加總 r_start~r_end 列，整數格式"""
        col_l = _gcl(c)
        ws.cell(r_total, c).value = f'=SUM({col_l}{r_start}:{col_l}{r_end})'
        ws.cell(r_total, c).number_format = FMT_INT

    def _total_sums(ws, row_start, cols):
        """Total 列（rows_stores 最後一筆 ALL）的加總欄改用 SUM 公式。"""
        tot = row_start + len(rows_stores) - 1   # Total 列
        for c in cols:
            _fml_sum(ws, tot, c, row_start, tot - 1)

    # ── helpers ──────────────────────────────────────────────────
    def fill_acc_section(ws, row_start, col_offset, code):
        n = len(eng.C4_ACCESSORY)
        for i, (c4, _) in enumerate(eng.C4_ACCESSORY):
            r = row_start + i
            o = col_offset  # shorthand
            _set(ws, r, o+3,  A['pw'][code].get(c4, 0))
            _set(ws, r, o+4,  A['wk'][code].get(c4, 0))
            _set(ws, r, o+7,  A['mtd'][code].get(c4, 0))
            _set(ws, r, o+8,  A['pm_same'][code].get(c4, 0))
            _set(ws, r, o+11, A['lymo'][code].get(c4, 0))   # 去年同期=去年同月累積
            _set(ws, r, o+14, A['ytd_ly'][code].get(c4, 0))
            _set(ws, r, o+15, A['ytd_cy'][code].get(c4, 0))
            # 差值與百分比→公式
            ws.cell(r, o+5).value = f'={_gcl(o+4)}{r}-{_gcl(o+3)}{r}'
            ws.cell(r, o+5).number_format = FMT_INT
            _fml_pct(ws, r, o+6,  o+4, o+3)
            ws.cell(r, o+9).value = f'={_gcl(o+7)}{r}-{_gcl(o+8)}{r}'
            ws.cell(r, o+9).number_format = FMT_INT
            _fml_pct(ws, r, o+10, o+7, o+8)
            ws.cell(r, o+12).value = f'={_gcl(o+7)}{r}-{_gcl(o+11)}{r}'   # 本月MTD - 去年同月
            ws.cell(r, o+12).number_format = FMT_INT
            _fml_pct(ws, r, o+13, o+7, o+11)
            ws.cell(r, o+16).value = f'={_gcl(o+15)}{r}-{_gcl(o+14)}{r}'
            ws.cell(r, o+16).number_format = FMT_INT
            _fml_pct(ws, r, o+17, o+15, o+14)

        total_r = row_start + n
        r_s = row_start; r_e = row_start + n - 1
        for off in [3, 4, 7, 8, 11, 14, 15]:
            _fml_sum(ws, total_r, col_offset+off, r_s, r_e)
        o = col_offset
        ws.cell(total_r, o+5).value = f'={_gcl(o+4)}{total_r}-{_gcl(o+3)}{total_r}'
        ws.cell(total_r, o+5).number_format = FMT_INT
        _fml_pct(ws, total_r, o+6,  o+4, o+3)
        ws.cell(total_r, o+9).value = f'={_gcl(o+7)}{total_r}-{_gcl(o+8)}{total_r}'
        ws.cell(total_r, o+9).number_format = FMT_INT
        _fml_pct(ws, total_r, o+10, o+7, o+8)
        ws.cell(total_r, o+12).value = f'={_gcl(o+7)}{total_r}-{_gcl(o+11)}{total_r}'
        ws.cell(total_r, o+12).number_format = FMT_INT
        _fml_pct(ws, total_r, o+13, o+7, o+11)
        ws.cell(total_r, o+16).value = f'={_gcl(o+15)}{total_r}-{_gcl(o+14)}{total_r}'
        ws.cell(total_r, o+16).number_format = FMT_INT
        _fml_pct(ws, total_r, o+17, o+15, o+14)

    def fill_acpp(ws, row_start, period):
        for ri, code in enumerate(rows_stores):
            r = row_start + ri
            m = M[period][code]
            ws.cell(r, 1).value = eng.STORES.get(code, 'Total')
            _set(ws, r,  2, m['cpu_units'])
            _set(ws, r,  3, m['acpp_mac'])
            _fml_rate(ws, r,  4, 3, 2)
            _set(ws, r,  5, m['sa_cpu'])
            _fml_rate(ws, r,  6, 5, 2)
            # col7: (ACPP+SA)/cpu = (col3+col5)/col2
            ws.cell(r, 7).value = f'=IF(B{r}=0,0,(C{r}+E{r})/B{r})'
            ws.cell(r, 7).number_format = FMT_PCT
            _set(ws, r,  8, m['watch_units'])
            _set(ws, r,  9, m['acpp_watch'])
            _fml_rate(ws, r, 10, 9, 8)
            _set(ws, r, 11, m['sa_watch'])
            _fml_rate(ws, r, 12, 11, 8)
            ws.cell(r,13).value = f'=IF(H{r}=0,0,(I{r}+K{r})/H{r})'
            ws.cell(r,13).number_format = FMT_PCT
            _set(ws, r, 14, m['ipad_units'])
            _set(ws, r, 15, m['acpp_ipad'])
            _fml_rate(ws, r, 16, 15, 14)
            _set(ws, r, 17, m['sa_ipad'])
            _fml_rate(ws, r, 18, 17, 14)
            ws.cell(r,19).value = f'=IF(N{r}=0,0,(O{r}+Q{r})/N{r})'
            ws.cell(r,19).number_format = FMT_PCT
            _set(ws, r, 20, m['iphone_units'])
            _set(ws, r, 21, m['acpp_iphone'])
            _fml_rate(ws, r, 22, 21, 20)
            _set(ws, r, 23, m['sa_iphone'])
            _fml_rate(ws, r, 24, 23, 20)
            ws.cell(r,25).value = f'=IF(T{r}=0,0,(U{r}+W{r})/T{r})'
            ws.cell(r,25).number_format = FMT_PCT
            # col26: iOS搭售率 = (iPhone+iPad ACPP+SA) / (iPhone+iPad台數)
            ws.cell(r,26).value = f'=IF(T{r}+N{r}=0,0,(U{r}+W{r}+O{r}+Q{r})/(T{r}+N{r}))'
            ws.cell(r,26).number_format = FMT_PCT
            _set(ws, r, 27, m['airpods_units'])
            _set(ws, r, 28, m['acpp_airpods'])
            _fml_rate(ws, r, 29, 28, 27)
            _set(ws, r, 30, m['sa_airpods'])
            _fml_rate(ws, r, 31, 30, 27)
            ws.cell(r,32).value = f'=IF(AA{r}=0,0,(AB{r}+AD{r})/AA{r})'
            ws.cell(r,32).number_format = FMT_PCT
        _total_sums(ws, row_start, [2,3,5,8,9,11,14,15,17,20,21,23,27,28,30])
        # 合計搭售率未達目標 → 紅字（條件式格式，依儲存格值動態套用）
        r_end = row_start + len(rows_stores) - 1
        for col, tgt in WARRANTY_TARGETS.items():
            col_l = _gcl(col)
            ws.conditional_formatting.add(
                f'{col_l}{row_start}:{col_l}{r_end}',
                CellIsRule(operator='lessThan', formula=[str(tgt)], font=_RED_FONT))

    def fill_units(ws, row_start, pa, pb):
        for ri, code in enumerate(rows_stores):
            r = row_start + ri
            ma = M[pa][code]; mb = M[pb][code]
            ws.cell(r, 1).value = eng.STORES.get(code, 'Total')
            _set(ws, r,  2, ma['cpu_units'])
            _set(ws, r,  3, mb['cpu_units'])
            _fml_pct(ws, r, 4, 3, 2)
            _set(ws, r,  5, ma['ipad_units'])
            _set(ws, r,  6, mb['ipad_units'])
            _fml_pct(ws, r, 7, 6, 5)
            _set(ws, r,  8, ma['iphone_units'])
            _set(ws, r,  9, mb['iphone_units'])
            _fml_pct(ws, r, 10, 9, 8)
            _set(ws, r, 11, ma['watch_units'])
            _set(ws, r, 12, mb['watch_units'])
            _fml_pct(ws, r, 13, 12, 11)
            _set(ws, r, 14, ma['airpods_units'])
            _set(ws, r, 15, mb['airpods_units'])
            _fml_pct(ws, r, 16, 15, 14)
            _set(ws, r, 18, ma['txn_count'])     # 成交筆數 上期 (R)
            _set(ws, r, 21, mb['txn_count'])     # 成交筆數 本期 (U)
            # ── 人流 (S=上期, V=本期) ──
            store_last = row_start + len(rows_stores) - 2   # 最後一個門市列（羅東）
            if code == '057':
                # 羅東無計數器：人流 = 成交筆數 × 0.85 / 0.3（去小數）
                ws.cell(r, 19).value = f'=ROUND(R{r}*0.85/0.3,0)'
                ws.cell(r, 19).number_format = FMT_INT
                ws.cell(r, 22).value = f'=ROUND(U{r}*0.85/0.3,0)'
                ws.cell(r, 22).number_format = FMT_INT
            elif code == 'ALL':
                # Total：人流加總
                _fml_sum(ws, r, 19, row_start, store_last)
                _fml_sum(ws, r, 22, row_start, store_last)
            else:
                # 5 店：有人流快取就填，沒有就留空白（手填）
                ta = TRAFFIC[pa].get(code, 0)
                tb = TRAFFIC[pb].get(code, 0)
                if ta: _set(ws, r, 19, ta)
                if tb: _set(ws, r, 22, tb)
            # 提袋率 = 成交筆數 / 人流
            _fml_rate(ws, r, 20, 18, 19)         # T = R/S
            _fml_rate(ws, r, 23, 21, 22)         # W = U/V
            # 差異人流 = 本期人流 - 上期人流
            ws.cell(r, 24).value = f'=V{r}-S{r}'
            ws.cell(r, 24).number_format = FMT_INT
            # 較上期比 = (本期-上期)/上期
            _fml_pct(ws, r, 25, 22, 19)          # Y = (V-S)/S
            # ── 平均單價 = 業績/筆數 ──
            avg_a = rate(ma['total_excl_sa'], ma['txn_count'])
            avg_b = rate(mb['total_excl_sa'], mb['txn_count'])
            _set(ws, r, 26, round(avg_a))
            _set(ws, r, 27, round(avg_b))
            ws.cell(r, 28).value = f'={_gcl(27)}{r}-{_gcl(26)}{r}'
            ws.cell(r, 28).number_format = FMT_INT
            _fml_pct(ws, r, 29, 27, 26)
        _total_sums(ws, row_start, [2,3,5,6,8,9,11,12,14,15,18,21])

    def fill_biz(ws, row_start, pa, pb):
        for ri, code in enumerate(rows_stores):
            r = row_start + ri
            a = M[pa][code]; b = M[pb][code]
            ws.cell(r, 1).value = eng.STORES.get(code, 'Total')
            _set(ws, r,  2, a['total_excl_sa'])
            _set(ws, r,  3, b['total_excl_sa'])
            _fml_pct(ws, r,  4, 3, 2)
            _set(ws, r,  5, a['tpp_excl_sa'])
            _set(ws, r,  6, b['tpp_excl_sa'])
            _fml_pct(ws, r,  7, 6, 5)
            _set(ws, r,  8, a['sa_rev'])
            _set(ws, r,  9, b['sa_rev'])
            _fml_pct(ws, r, 10, 9, 8)
            _set(ws, r, 11, a['acpp_plus'])
            _set(ws, r, 12, b['acpp_plus'])
            _fml_pct(ws, r, 13, 12, 11)
            _set(ws, r, 14, a['total_rev'])
            _set(ws, r, 15, b['total_rev'])
            _fml_pct(ws, r, 16, 15, 14)
            # 2026-12-06 使用者要求：原「3PP(含SA Care)」欄改成 SA Care＋AC 金額比較
            _set(ws, r, 17, a['sa_rev'] + a['acpp_plus'])
            _set(ws, r, 18, b['sa_rev'] + b['acpp_plus'])
            _fml_pct(ws, r, 19, 18, 17)
            _fml_rate(ws, r, 20, 5, 14)
            _fml_rate(ws, r, 21, 6, 15)
            _fml_rate(ws, r, 22, 8, 14)
            _fml_rate(ws, r, 23, 9, 15)
            _fml_rate(ws, r, 24, 11, 14)                             # AC搭售率=AC/總業績(含SA)
            _fml_rate(ws, r, 25, 12, 15)
            _set(ws, r, 26, a['coupon_rev'])
            _set(ws, r, 27, b['coupon_rev'])
            _fml_pct(ws, r, 28, 27, 26)
            ws.cell(r, 29).value = f'={_gcl(15)}{r}-{_gcl(14)}{r}'   # 總業績差異=O-N(含SA)
            ws.cell(r, 29).number_format = FMT_INT
            ws.cell(r, 30).value = f'={_gcl(6)}{r}-{_gcl(5)}{r}'
            ws.cell(r, 30).number_format = FMT_INT
            ws.cell(r, 31).value = f'={_gcl(9)}{r}-{_gcl(8)}{r}'
            ws.cell(r, 31).number_format = FMT_INT
            ws.cell(r, 32).value = f'={_gcl(12)}{r}-{_gcl(11)}{r}'
            ws.cell(r, 32).number_format = FMT_INT
        _total_sums(ws, row_start, [2,3,5,6,8,9,11,12,14,15,17,18,26,27])

    def fill_biz_mo(ws, row_start, pa, pb):
        """月累積版（多兩個手動欄 col2-3）"""
        for ri, code in enumerate(rows_stores):
            r = row_start + ri
            a = M[pa][code]; b = M[pb][code]
            ws.cell(r, 1).value = eng.STORES.get(code, 'Total')
            _set(ws, r,  4, a['total_excl_sa'])
            _set(ws, r,  5, b['total_excl_sa'])
            _fml_pct(ws, r,  6, 5, 4)
            _set(ws, r,  7, a['tpp_excl_sa'])
            _set(ws, r,  8, b['tpp_excl_sa'])
            _fml_pct(ws, r,  9, 8, 7)
            _set(ws, r, 10, a['sa_rev'])
            _set(ws, r, 11, b['sa_rev'])
            _fml_pct(ws, r, 12, 11, 10)
            _set(ws, r, 13, a['acpp_plus'])
            _set(ws, r, 14, b['acpp_plus'])
            _fml_pct(ws, r, 15, 14, 13)
            _set(ws, r, 16, a['total_rev'])
            _set(ws, r, 17, b['total_rev'])
            _fml_pct(ws, r, 18, 17, 16)
            # 2026-12-06 使用者要求：原「3PP(含SA Care)」欄改成 SA Care＋AC 金額比較
            _set(ws, r, 19, a['sa_rev'] + a['acpp_plus'])
            _set(ws, r, 20, b['sa_rev'] + b['acpp_plus'])
            _fml_pct(ws, r, 21, 20, 19)
            # 達成率 = 本月總業績 / 本月目標 (Q/B)
            _fml_rate(ws, r, 3, 17, 2)
            _fml_rate(ws, r, 22, 7, 16)
            _fml_rate(ws, r, 23, 8, 17)
            _fml_rate(ws, r, 24, 10, 16)
            _fml_rate(ws, r, 25, 11, 17)
            _fml_rate(ws, r, 26, 13, 16)                             # AC搭售率=AC/總業績(含SA)
            _fml_rate(ws, r, 27, 14, 17)
            _set(ws, r, 28, a['coupon_rev'])
            _set(ws, r, 29, b['coupon_rev'])
            _fml_pct(ws, r, 30, 29, 28)
            ws.cell(r, 31).value = f'={_gcl(17)}{r}-{_gcl(16)}{r}'   # 總業績差異=Q-P(含SA)
            ws.cell(r, 31).number_format = FMT_INT
            ws.cell(r, 32).value = f'={_gcl(8)}{r}-{_gcl(7)}{r}'
            ws.cell(r, 32).number_format = FMT_INT
            # SA Care差異 = 本月 - 上月 (K-J)
            ws.cell(r, 33).value = f'={_gcl(11)}{r}-{_gcl(10)}{r}'
            ws.cell(r, 33).number_format = FMT_INT
            # AC差異 = 本月 - 上月 (N-M)
            ws.cell(r, 34).value = f'={_gcl(14)}{r}-{_gcl(13)}{r}'
            ws.cell(r, 34).number_format = FMT_INT
        _total_sums(ws, row_start, [4,5,7,8,10,11,13,14,16,17,19,20,28,29])

    # ── 配件 sheets ──────────────────────────────────────────────
    log('填入配件 sheets…')
    fill_acc_section(wb['配件-北一區'], 4, 0, 'ALL')
    for code, sname in [('004','配件 - 士林門市'), ('005','配件 - 微風門市'),
                        ('024','配件 - 美麗華門市'), ('046','配件 - 阿波羅門市'),
                        ('054','配件 - 大葉高島屋門市'), ('057','配件 - 羅東門市')]:
        fill_acc_section(wb[sname], 4, 0, code)

    # ── BY店 本週比較 ─────────────────────────────────────────────
    log('填入 BY店 本週比較…')
    ws_wk = wb['BY店 本週比較']
    def _rename_sa_ac(ws, c0):
        """範本的「3PP」(含SA Care) 欄表頭改成「SA Care+AC」（日期標籤之後才會補上）"""
        if ws.cell(2, c0).value == '3PP':
            ws.cell(2, c0).value = 'SA Care+AC'
        for c in (c0, c0 + 1):
            v = ws.cell(3, c).value
            if isinstance(v, str) and v.startswith('3PP\n'):
                ws.cell(3, c).value = 'SA Care+AC' + v[3:]
    for _sn, _c0 in (('BY店 本週比較', 17), ('BY店 月累積', 19),
                     ('BY店 去年同期', 17), ('BY店 整年同期', 17)):
        _rename_sa_ac(wb[_sn], _c0)

    fill_biz(ws_wk, 4, 'pw', 'wk')
    fill_units(ws_wk, 14, 'pw', 'wk')
    fill_acpp(ws_wk, 23, 'wk');  fill_acpp(ws_wk, 32, 'pw')

    # ── BY店 月累積 ───────────────────────────────────────────────
    log('填入 BY店 月累積…')
    ws_mo = wb['BY店 月累積']
    fill_biz_mo(ws_mo, 4, 'pm_same', 'mtd')
    fill_units(ws_mo, 14, 'pm_same', 'mtd')
    fill_acpp(ws_mo, 23, 'mtd');  fill_acpp(ws_mo, 32, 'pm_same')

    # ── BY店 去年同期 ─────────────────────────────────────────────
    log('填入 BY店 去年同期…')
    ws_ly = wb['BY店 去年同期']
    fill_biz(ws_ly, 4, 'lymo', 'mtd')
    fill_units(ws_ly, 14, 'lymo', 'mtd')
    fill_acpp(ws_ly, 23, 'mtd');  fill_acpp(ws_ly, 32, 'lymo')

    # ── BY店 整年同期 ─────────────────────────────────────────────
    log('填入 BY店 整年同期…')
    ws_yoy = wb['BY店 整年同期']
    fill_biz(ws_yoy, 4, 'ytd_ly', 'ytd_cy')
    fill_units(ws_yoy, 14, 'ytd_ly', 'ytd_cy')
    fill_acpp(ws_yoy, 23, 'ytd_cy');  fill_acpp(ws_yoy, 32, 'ytd_ly')

    # ── BY店 本週其他細項 ─────────────────────────────────────────
    log('填入 BY店 本週其他細項…')
    ws_misc = wb['BY店 本週其他細項']
    for ri, code in enumerate(rows_stores):
        r = 3 + ri; m = MISC_WK[code]
        ws_misc.cell(r,  2).value = m['sa_mac'];      ws_misc.cell(r,  3).value = m['sa_iphone']
        ws_misc.cell(r,  4).value = m['sa_ipad'];     ws_misc.cell(r,  5).value = m['sa_watch']
        ws_misc.cell(r,  6).value = m['sa_airpods'];  ws_misc.cell(r,  7).value = m['sa_total']
        ws_misc.cell(r, 10).value = m['coupon_give']; ws_misc.cell(r, 11).value = m['coupon_redeem']
        ws_misc.cell(r, 12).value = rate(m['coupon_redeem'], m['coupon_give'])
        ws_misc.cell(r, 13).value = m['eco'];         ws_misc.cell(r, 14).value = m['cable']
        ws_misc.cell(r, 17).value = m['host_total']
        # R~U 欄：服務費 iOS / Mac 件數＋金額（R/S 原為 Mysetup 手填欄）
        from copy import copy as _copy
        for _c in (18, 19, 20, 21):
            ws_misc.cell(r, _c)._style = _copy(ws_misc.cell(r, 17)._style)
        if code == 'ALL':
            ws_misc.cell(r, 18).value = f'=SUM(R3:R{r - 1})'
            ws_misc.cell(r, 19).value = f'=SUM(S3:S{r - 1})'
            ws_misc.cell(r, 20).value = f'=SUM(T3:T{r - 1})'
            ws_misc.cell(r, 21).value = f'=SUM(U3:U{r - 1})'
            ws_misc.cell(2, 16).value = '服務費'
            ws_misc.cell(2, 18).value = '服務費 iOS'
            ws_misc.cell(2, 19).value = '服務費 Mac'
            ws_misc.cell(2, 20).value = '服務費金額 iOS'
            ws_misc.cell(2, 21).value = '服務費金額 Mac'
            for _c in (20, 21):
                ws_misc.cell(2, _c)._style = _copy(ws_misc.cell(2, 19)._style)
        else:
            ws_misc.cell(r, 18).value = m['svc_ios']
            ws_misc.cell(r, 19).value = m['svc_mac']
            ws_misc.cell(r, 20).value = m['svc_ios_rev']
            ws_misc.cell(r, 21).value = m['svc_mac_rev']
    for ri, code in enumerate(rows_stores):
        r = 13 + ri; pw_m = MISC_PW[code]; wk_m = MISC_WK[code]
        ws_misc.cell(r, 2).value = pw_m['spk_with'];   ws_misc.cell(r, 3).value = wk_m['spk_with']
        ws_misc.cell(r, 4).value = pct(wk_m['spk_with'], pw_m['spk_with'])
        ws_misc.cell(r, 5).value = wk_m['spk_with'] - pw_m['spk_with']
        ws_misc.cell(r, 6).value = pw_m['spk_without']; ws_misc.cell(r, 7).value = wk_m['spk_without']
        ws_misc.cell(r, 8).value = pct(wk_m['spk_without'], pw_m['spk_without'])
        ws_misc.cell(r, 9).value = wk_m['spk_without'] - pw_m['spk_without']

    # AAR 轉單 APR 結教育價主機（喇叭表右邊 K~X 欄）
    from copy import copy as _copy
    SPK_ROW = 13                       # 喇叭表第一個門市列
    AAR_COL = 11
    aar_home = eng.emp_home_store(df_cy, wk_end)
    aar_wk  = eng.aar_edu_units(df_cy, WK_START, wk_end, aar_home, sa_codes)
    aar_mtd = eng.aar_edu_units(df_cy, MTD_START, MTD_END, aar_home, sa_codes)
    # 年累積：逐月用「該月底往前 90 天」判主掛門市再加總，年中調店的人才不會整年算錯店
    aar_ytd = {a: {'iPad': 0, 'Mac': 0, 'iPad_w': 0, 'Mac_w': 0, 'stores': {}, 'emps': {}}
               for a in eng.AAR_TO_APR}
    _ms = YTD_S_CY
    while _ms <= YTD_E_CY:
        _me = min(date(_ms.year + _ms.month // 12, _ms.month % 12 + 1, 1) - timedelta(days=1), YTD_E_CY)
        _res = eng.aar_edu_units(df_cy, _ms, _me, eng.emp_home_store(df_cy, _me), sa_codes)
        for a, v in _res.items():
            for k in ('iPad', 'Mac', 'iPad_w', 'Mac_w'):
                aar_ytd[a][k] += v[k]
            for k in ('stores', 'emps'):
                for _s, _n in v[k].items():
                    aar_ytd[a][k][_s] = aar_ytd[a][k].get(_s, 0) + _n
        _ms = _me + timedelta(days=1)
    AAR_PERIODS = [('本週', aar_wk), ('月累積', aar_mtd), ('年累積', aar_ytd)]
    # 欄位：門市2欄＋台數(iPad×3、Mac×3)＋保固率(iPad×3、Mac×3)
    AAR_UNIT_COLS = [(dev, lab, res) for dev in ('iPad', 'Mac') for lab, res in AAR_PERIODS]
    NU = len(AAR_UNIT_COLS)

    def _aar_cell(r, c, value, style_rc):
        cell = ws_misc.cell(r, c)
        cell.value = value
        src = ws_misc.cell(*style_rc)
        cell._style = _copy(src._style)

    _aar_cell(SPK_ROW - 2, AAR_COL, 'AAR轉單教育價主機', (SPK_ROW - 2, 1))
    ws_misc.merge_cells(start_row=SPK_ROW - 2, start_column=AAR_COL,
                        end_row=SPK_ROW - 2, end_column=AAR_COL + 1 + 2 * NU)
    _heads = (['AAR門市', '結帳門市']
              + [f'{dev} {lab}' for dev, lab, _ in AAR_UNIT_COLS]
              + [f'{dev} 保固率 {lab}' for dev, lab, _ in AAR_UNIT_COLS])
    for i, h in enumerate(_heads):
        _aar_cell(SPK_ROW - 1, AAR_COL + i, h, (SPK_ROW - 1, 2))
    ws_misc.row_dimensions[SPK_ROW - 1].height = 32   # 「iPad 保固率 月累積」等標題會換兩行，原列高 17 會切掉
    aar_rows = list(eng.AAR_TO_APR.items())
    for i, (aar, apr) in enumerate(aar_rows):
        rr = SPK_ROW + i
        _aar_cell(rr, AAR_COL,     eng.STORES[aar], (SPK_ROW, 1))
        _cnt = {}
        for _lab, _r in AAR_PERIODS:
            for _s, _n in _r[aar]['stores'].items():
                _cnt[_s] = _cnt.get(_s, 0) + _n
        _names = [eng.STORES[_s] for _s in sorted(_cnt, key=lambda k: -_cnt[k]) if _cnt[_s]]
        _aar_cell(rr, AAR_COL + 1, '、'.join(_names) or eng.STORES[apr], (SPK_ROW, 1))
        for j, (dev, lab, res) in enumerate(AAR_UNIT_COLS):
            _aar_cell(rr, AAR_COL + 2 + j, res[aar][dev], (SPK_ROW, 2))
            # 保固搭售率＝同張轉單的 ACPP+＋SACare 件數 ÷ 對應台數格（公式，分子寫在公式裡）
            c = AAR_COL + 2 + NU + j
            _aar_cell(rr, c, f'=IFERROR({res[aar][dev + "_w"]}/{_gcl(AAR_COL + 2 + j)}{rr},"-")',
                      (SPK_ROW, 2))
            ws_misc.cell(rr, c).number_format = '0%'
        for lab, res in AAR_PERIODS:
            log(f'  AAR {eng.STORES[aar]} {lab}：iPad {res[aar]["iPad"]}（保固 {res[aar]["iPad_w"]}）'
                f' Mac {res[aar]["Mac"]}（保固 {res[aar]["Mac_w"]}）'
                f'｜經手人 {res[aar]["emps"] or "無"} 結帳店 {res[aar]["stores"] or "無"}')
    tr = SPK_ROW + len(aar_rows)
    tot_style = (SPK_ROW + len(STORE_CODES), 2)
    _aar_cell(tr, AAR_COL, 'Total', (SPK_ROW + len(STORE_CODES), 1))
    _aar_cell(tr, AAR_COL + 1, None, tot_style)
    for j, (dev, lab, res) in enumerate(AAR_UNIT_COLS):
        c = AAR_COL + 2 + j; L = _gcl(c)
        _aar_cell(tr, c, f'=SUM({L}{SPK_ROW}:{L}{tr - 1})', tot_style)
        num = '+'.join(str(res[a][dev + '_w']) for a, _ in aar_rows)
        _aar_cell(tr, c + NU, f'=IFERROR(({num})/{L}{tr},"-")', tot_style)
        ws_misc.cell(tr, c + NU).number_format = '0%'
    for ri, code in enumerate(rows_stores):
        r = 23 + ri; pw_m = MISC_PW[code]; wk_m = MISC_WK[code]
        ws_misc.cell(r,  2).value = pw_m['iphone_host'];     ws_misc.cell(r, 12).value = wk_m['iphone_host']
        ws_misc.cell(r,  3).value = pw_m['iphone_prot_qty']; ws_misc.cell(r, 13).value = wk_m['iphone_prot_qty']
        ws_misc.cell(r,  4).value = pw_m['iphone_case_qty']; ws_misc.cell(r, 14).value = wk_m['iphone_case_qty']
        ws_misc.cell(r,  5).value = pw_m['iphone_lens_qty']; ws_misc.cell(r, 15).value = wk_m['iphone_lens_qty']
        ws_misc.cell(r,  6).value = pw_m['iphone_prot_rev']; ws_misc.cell(r, 16).value = wk_m['iphone_prot_rev']
        ws_misc.cell(r,  7).value = pw_m['iphone_case_rev']; ws_misc.cell(r, 17).value = wk_m['iphone_case_rev']
        ws_misc.cell(r,  8).value = pw_m['iphone_lens_rev']; ws_misc.cell(r, 18).value = wk_m['iphone_lens_rev']
        ws_misc.cell(r,  9).value = rate(pw_m['iphone_prot_qty'], pw_m['iphone_host'])
        ws_misc.cell(r, 10).value = rate(pw_m['iphone_case_qty'], pw_m['iphone_host'])
        ws_misc.cell(r, 11).value = rate(pw_m['iphone_lens_qty'], pw_m['iphone_host'])
        ws_misc.cell(r, 19).value = rate(wk_m['iphone_prot_qty'], wk_m['iphone_host'])
        ws_misc.cell(r, 20).value = rate(wk_m['iphone_case_qty'], wk_m['iphone_host'])
        ws_misc.cell(r, 21).value = rate(wk_m['iphone_lens_qty'], wk_m['iphone_host'])
        ws_misc.cell(r, 22).value = wk_m['iphone_prot_qty']-pw_m['iphone_prot_qty']
        ws_misc.cell(r, 23).value = wk_m['iphone_case_qty']-pw_m['iphone_case_qty']
        ws_misc.cell(r, 24).value = wk_m['iphone_lens_qty']-pw_m['iphone_lens_qty']
        ws_misc.cell(r, 25).value = wk_m['iphone_prot_rev']-pw_m['iphone_prot_rev']
        ws_misc.cell(r, 26).value = wk_m['iphone_case_rev']-pw_m['iphone_case_rev']
        ws_misc.cell(r, 27).value = wk_m['iphone_lens_rev']-pw_m['iphone_lens_rev']
    def _fill_misc_acc(row_start, host_key, items):
        """填 iPad / Watch / CPU 配件子表（版面比照 iPhone 子表）。

        每期間 1+3N 欄：台數、N 個數量、N 個金額、N 個佔比；之後 N 欄差異數量、
        N 欄差異金額。佔比與差異在範本裡已是 Excel 公式，這裡只寫台數/數量/金額。
        items = [(數量 key, 金額 key), ...]
        """
        N = len(items)
        per = 1 + 3 * N
        # 只填門市列，Total 列留給範本裡的 SUM 公式（衍生格一律用公式）
        for ri, code in enumerate(STORE_CODES):
            r = row_start + ri
            for base, m in ((2, MISC_PW[code]), (2 + per, MISC_WK[code])):
                ws_misc.cell(r, base).value = m[host_key]
                for i, (q_key, rev_key) in enumerate(items):
                    ws_misc.cell(r, base + 1 + i).value = m[q_key]
                    ws_misc.cell(r, base + 1 + N + i).value = m[rev_key]

    _fill_misc_acc(33, 'ipad_host', [
        ('ipad_pencil1', 'ipad_pencil1_rev'), ('ipad_pencil3', 'ipad_pencil3_rev'),
        ('ipad_prot_qty', 'ipad_prot_rev'),   ('ipad_case_qty', 'ipad_case_rev'),
        ('ipad_kb', 'ipad_kb_rev')])
    _fill_misc_acc(43, 'watch_host', [
        ('watch_prot', 'watch_prot_rev'), ('watch_band', 'watch_band_rev')])
    _fill_misc_acc(53, 'cpu_host', [
        ('cpu_prot_qty', 'cpu_prot_rev'),       ('cpu_bag_qty', 'cpu_bag_rev'),
        ('cpu_kbfilm_qty', 'cpu_kbfilm_rev'),   ('cpu_adapter_qty', 'cpu_adapter_rev'),
        ('cpu_office_qty', 'cpu_office_rev')])

    # ── BY店 人員銷售 ─────────────────────────────────────────────
    log('填入 BY店 人員銷售…')
    from copy import copy as _copy
    from openpyxl.utils import get_column_letter as _gcl
    from openpyxl.worksheet.cell_range import CellRange as _CellRange
    ws_staff = wb['BY店 人員銷售']
    STAFF_BLOCKS = [('004',1),('005',23),('024',44),('046',67),('054',93),('057',116)]

    def _insert_rows_fix(ws, idx, amount):
        merges = []
        for mr in list(ws.merged_cells.ranges):
            if mr.min_row >= idx:
                merges.append((mr.min_row, mr.max_row, mr.min_col, mr.max_col))
        heights = {}
        for r in range(idx, ws.max_row + 1):
            rd = ws.row_dimensions.get(r)
            if rd and rd.height:
                heights[r] = rd.height
        ws.insert_rows(idx, amount)
        for (min_r, max_r, min_c, max_c) in merges:
            try:
                ws.merged_cells.remove(
                    _CellRange(f'{_gcl(min_c)}{min_r}:{_gcl(max_c)}{max_r}'))
            except Exception:
                pass
        for (min_r, max_r, min_c, max_c) in merges:
            ws.merge_cells(start_row=min_r+amount, start_column=min_c,
                           end_row=max_r+amount, end_column=max_c)
        for r in heights:
            ws.row_dimensions[r].height = None
        for r, h in heights.items():
            ws.row_dimensions[r + amount].height = h

    _SKIP_LABELS = {
        '員工代碼', '員工名稱', '本週', '月累積', '小計',
        'iPhone台數', 'iPad台數', 'Watch台數', 'Mac台數', 'AirPods台數',
        'iPhone', 'iPad', 'Watch', 'Mac', 'AirPods', 'ACPP+', 'SAcare', '合計率',
    }

    def _find_blank_sec(ws, ds):
        slots, sub = [], None
        for r in range(ds, ds + 50):
            v1 = str(ws.cell(r, 1).value or '').strip()
            v2 = str(ws.cell(r, 2).value or '').strip()
            c3  = ws.cell(r, 3).value
            if v1 == '小計' or v2 == '小計':
                sub = r; break
            if v1 in _SKIP_LABELS or v2 in _SKIP_LABELS:
                continue
            if isinstance(c3, str) and c3.strip():   # 機型/欄位標頭行
                continue
            slots.append(r)
        return slots, sub

    def _copy_row_format(ws, src, dst):
        """將 src 列的格式複製到 dst 列（不複製值）。"""
        for c in range(1, ws.max_column + 1):
            sc_ = ws.cell(src, c); dc = ws.cell(dst, c)
            if sc_.has_style:
                dc.font        = _copy(sc_.font)
                dc.fill        = _copy(sc_.fill)
                dc.alignment   = _copy(sc_.alignment)
                dc.border      = _copy(sc_.border)
                dc.number_format = sc_.number_format
            dc.value = None
        src_h = ws.row_dimensions.get(src)
        if src_h and src_h.height:
            ws.row_dimensions[dst].height = src_h.height

    def _fill_person(ws, r, p):
        # col1=員工代碼  col2=員工名稱  col3~46=資料（新範本欄位佈局）
        ws.cell(r, 1).value = p.get('emp_id', '')
        ws.cell(r, 2).value = p.get('name', '')
        g = p.get
        # iPhone
        ws.cell(r, 3).value = g('iphone_host',0)
        ws.cell(r, 4).value = g('acpp_iphone',0)
        ws.cell(r, 5).value = g('sa_iphone',0)
        ws.cell(r, 6).value = rate(g('acpp_iphone',0)+g('sa_iphone',0), g('iphone_host',0))
        # iPad
        ws.cell(r, 7).value = g('ipad_host',0)
        ws.cell(r, 8).value = g('acpp_ipad',0)
        ws.cell(r, 9).value = g('sa_ipad',0)
        ws.cell(r,10).value = rate(g('acpp_ipad',0)+g('sa_ipad',0), g('ipad_host',0))
        # Watch
        ws.cell(r,11).value = g('watch_host',0)
        ws.cell(r,12).value = g('acpp_watch',0)
        ws.cell(r,13).value = g('sa_watch',0)
        ws.cell(r,14).value = rate(g('acpp_watch',0)+g('sa_watch',0), g('watch_host',0))
        # Mac
        ws.cell(r,15).value = g('mac_host',0)
        ws.cell(r,16).value = g('acpp_mac',0)
        ws.cell(r,17).value = g('sa_mac',0)
        ws.cell(r,18).value = rate(g('acpp_mac',0)+g('sa_mac',0), g('mac_host',0))
        # AirPods
        ws.cell(r,19).value = g('airpods_host',0)
        ws.cell(r,20).value = g('acpp_airpods',0)
        ws.cell(r,21).value = g('sa_airpods',0)
        ws.cell(r,22).value = rate(g('acpp_airpods',0)+g('sa_airpods',0), g('airpods_host',0))
        # iPhone 配件
        ws.cell(r,23).value = g('iphone_prot',0)
        ws.cell(r,24).value = g('iphone_case',0)
        ws.cell(r,25).value = g('iphone_lens',0)
        ws.cell(r,26).value = rate(g('iphone_prot',0), g('iphone_host',0))
        ws.cell(r,27).value = rate(g('iphone_case',0), g('iphone_host',0))
        ws.cell(r,28).value = rate(g('iphone_lens',0), g('iphone_host',0))
        # iPad 配件
        ws.cell(r,29).value = g('ipad_pencil1',0)
        ws.cell(r,30).value = g('ipad_pencil3',0)
        ws.cell(r,31).value = g('ipad_prot',0)
        ws.cell(r,32).value = g('ipad_case',0)
        ws.cell(r,33).value = g('ipad_kb',0)
        ws.cell(r,34).value = rate(g('ipad_pencil1',0), g('ipad_host',0))
        ws.cell(r,35).value = rate(g('ipad_pencil3',0), g('ipad_host',0))
        ws.cell(r,36).value = rate(g('ipad_prot',0),    g('ipad_host',0))
        ws.cell(r,37).value = rate(g('ipad_case',0),    g('ipad_host',0))
        ws.cell(r,38).value = rate(g('ipad_kb',0),      g('ipad_host',0))
        # Watch 配件
        ws.cell(r,39).value = g('watch_prot',0)
        ws.cell(r,40).value = g('watch_band',0)
        ws.cell(r,41).value = rate(g('watch_prot',0), g('watch_host',0))
        ws.cell(r,42).value = rate(g('watch_band',0), g('watch_host',0))
        # AirPods 配件
        ws.cell(r,43).value = g('airpods_acc',0)
        ws.cell(r,44).value = rate(g('airpods_acc',0), g('airpods_host',0))
        # 喇叭
        ws.cell(r,45).value = g('spk_with',0)
        ws.cell(r,46).value = g('spk_without',0)

    def _fill_sub(ws, r, m, misc):
        def g(k): return m.get(k) or 0
        ws.cell(r, 3).value = g('iphone_units')
        ws.cell(r, 4).value = g('acpp_iphone')
        ws.cell(r, 5).value = g('sa_iphone')
        ws.cell(r, 6).value = rate(g('acpp_iphone')+g('sa_iphone'), g('iphone_units'))
        ws.cell(r, 7).value = g('ipad_units')
        ws.cell(r, 8).value = g('acpp_ipad')
        ws.cell(r, 9).value = g('sa_ipad')
        ws.cell(r,10).value = rate(g('acpp_ipad')+g('sa_ipad'), g('ipad_units'))
        ws.cell(r,11).value = g('watch_units')
        ws.cell(r,12).value = g('acpp_watch')
        ws.cell(r,13).value = g('sa_watch')
        ws.cell(r,14).value = rate(g('acpp_watch')+g('sa_watch'), g('watch_units'))
        ws.cell(r,15).value = g('cpu_units')
        ws.cell(r,16).value = g('acpp_mac')
        ws.cell(r,17).value = g('sa_cpu')
        ws.cell(r,18).value = rate(g('acpp_mac')+g('sa_cpu'), g('cpu_units'))
        ws.cell(r,19).value = g('airpods_units')
        ws.cell(r,20).value = g('acpp_airpods')
        ws.cell(r,21).value = g('sa_airpods')
        ws.cell(r,22).value = rate(g('acpp_airpods')+g('sa_airpods'), g('airpods_units'))
        ws.cell(r,23).value = misc['iphone_prot_qty']
        ws.cell(r,24).value = misc['iphone_case_qty']
        ws.cell(r,25).value = misc['iphone_lens_qty']
        ws.cell(r,26).value = rate(misc['iphone_prot_qty'], m['iphone_units'])
        ws.cell(r,27).value = rate(misc['iphone_case_qty'], m['iphone_units'])
        ws.cell(r,28).value = rate(misc['iphone_lens_qty'], m['iphone_units'])
        ws.cell(r,29).value = misc['ipad_pencil1']
        ws.cell(r,30).value = misc['ipad_pencil3']
        ws.cell(r,31).value = misc['ipad_prot_qty']
        ws.cell(r,32).value = misc['ipad_case_qty']
        ws.cell(r,33).value = misc['ipad_kb']
        ws.cell(r,34).value = rate(misc['ipad_pencil1'],  m['ipad_units'])
        ws.cell(r,35).value = rate(misc['ipad_pencil3'],  m['ipad_units'])
        ws.cell(r,36).value = rate(misc['ipad_prot_qty'], m['ipad_units'])
        ws.cell(r,37).value = rate(misc['ipad_case_qty'], m['ipad_units'])
        ws.cell(r,38).value = rate(misc['ipad_kb'],       m['ipad_units'])
        ws.cell(r,39).value = misc['watch_prot']
        ws.cell(r,40).value = misc['watch_band']
        ws.cell(r,41).value = rate(misc['watch_prot'], m['watch_units'])
        ws.cell(r,42).value = rate(misc['watch_band'], m['watch_units'])
        ws.cell(r,45).value = misc.get('spk_with', 0)
        ws.cell(r,46).value = misc.get('spk_without', 0)

    def _fill_section(ws, ds, persons, m, misc):
        """填一個區段（本週或月累積）。回傳 (插入列數, 小計列號)。"""
        slots, sub = _find_blank_sec(ws, ds)
        if sub is None:
            return 0, ds
        inserted = 0
        if len(persons) > len(slots):
            n_extra = len(persons) - len(slots)
            ref = slots[-1] if slots else ds
            _insert_rows_fix(ws, sub, n_extra)
            for i in range(n_extra):
                _copy_row_format(ws, ref, sub + i)
                slots.append(sub + i)
            sub += n_extra
            inserted = n_extra
        for i, p in enumerate(persons):
            if i < len(slots):
                _fill_person(ws, slots[i], p)
        for r in slots[len(persons):]:
            for c in range(1, 47):
                ws.cell(r, c).value = None
        _fill_sub(ws, sub, m, misc)
        return inserted, sub

    row_offset = 0
    for sc, bs in STAFF_BLOCKS:
        actual_bs = bs + row_offset
        wk_persons  = eng.calc_person_metrics(df_cy, WK_START, wk_end,   sc, sa_prices)
        mtd_persons = eng.calc_person_metrics(df_cy, MTD_START, MTD_END, sc, sa_prices)
        log(f'  [{sc}] 本週 {len(wk_persons)} 人 / 月累積 {len(mtd_persons)} 人')
        ins_wk,  wk_sub  = _fill_section(ws_staff, actual_bs + 1, wk_persons,  M['wk'][sc],  MISC_WK[sc])
        ins_mtd, mtd_sub = _fill_section(ws_staff, wk_sub + 1,    mtd_persons, M['mtd'][sc], MISC_MTD[sc])
        row_offset += ins_wk + ins_mtd

    # ── 日期標題 ──────────────────────────────────────────────────
    log('更新日期標題…')

    def _d(d): return f'{d.month:02d}/{d.day:02d}'

    # ── 重點項目進度（季累積 AC+ 搭售佔比 + ARpedia）────────────────
    log('填入 重點項目進度…')
    ws_prog = wb['重點項目進度']
    # CPU 分母排除認證機（與每日追蹤主機報表同口徑）；其餘品類無認證機問題
    _prog_cats = [('CPU', 'acpp_mac', 'cpu_units_excl_cert'), ('iPad', 'acpp_ipad', 'ipad_units'),
                  ('iPhone', 'acpp_iphone', 'iphone_units'), ('Watch', 'acpp_watch', 'watch_units'),
                  ('AirPods', 'acpp_airpods', 'airpods_units')]
    ws_prog.cell(1, 1).value = (f'{str(FY)[2:]}Q{FQ}  AC+ 搭售佔比  ·  '
                                f'{QTD_START.year}/{_d(QTD_START)} ~ {_d(QTD_END)}')
    ws_prog.cell(9, 1).value = f'Q{FQ}W{FQW:02d} 重點項目進度'
    # 佔比本身是公式，這裡只寫下方明細區的分子（AC+ 台數 r17~21）與分母（主機台數 r24~28）
    for i, (_cat, acpp_key, host_key) in enumerate(_prog_cats):
        for ci, code in enumerate(rows_stores):
            m = M['qtd'][code]
            ws_prog.cell(17 + i, 2 + ci).value = m[acpp_key]
            ws_prog.cell(24 + i, 2 + ci).value = m[host_key]
    # ARpedia：本週 / 本月 / 年度（只列門市，不含全區合計）
    for i, period in enumerate(['wk', 'mtd', 'ytd_cy']):
        for ci, code in enumerate(STORE_CODES):
            ws_prog.cell(11 + i, 2 + ci).value = M[period][code]['arpedia_units']

    def _set_acc_dates(ws, off):
        ws.cell(3, off+3).value  = f'{_d(PW_START)}~{_d(PW_END)}'
        ws.cell(3, off+4).value  = f'{_d(WK_START)}~{_d(wk_end)}'
        ws.cell(3, off+7).value  = f'{_d(MTD_START)}~{_d(MTD_END)}'
        ws.cell(3, off+8).value  = f'{_d(PM_START)}~{_d(PM_SAME_END)}'
        ws.cell(3, off+11).value = f'{LYMO_START.year}/{_d(LYMO_START)}~{_d(LYMO_END)}'
        ws.cell(3, off+14).value = f'{YTD_S_LY.year}/{_d(YTD_S_LY)}~{_d(YTD_E_LY)}'
        ws.cell(3, off+15).value = f'{YTD_S_CY.year}/{_d(YTD_S_CY)}~{_d(YTD_E_CY)}'

    for sname, label in [('配件-北一區','北一區'),
                          ('配件 - 士林門市','士林門市'), ('配件 - 微風門市','微風門市'),
                          ('配件 - 美麗華門市','美麗華門市'), ('配件 - 阿波羅門市','阿波羅門市'),
                          ('配件 - 大葉高島屋門市','大葉高島屋門市'), ('配件 - 羅東門市','羅東門市')]:
        if sname not in wb.sheetnames: continue
        ws_d = wb[sname]
        ws_d.cell(1,1).value = f'配件銷售分析  ·  {label}  ·  {WK_START.year}/{_d(WK_START)} ~ {_d(wk_end)}'
        _set_acc_dates(ws_d, 0)

    ws_misc.cell(1,1).value = f'本週其他細項  ·  本週 {_d(WK_START)}~{_d(wk_end)}  |  對照 上週 {_d(PW_START)}~{_d(PW_END)}'

    # 配件區塊小標題（iPhone/iPad/Watch）：上週/本週日期
    _misc_pw = f'上週 {_d(PW_START)}~{_d(PW_END)}'
    _misc_wk = f'本週 {_d(WK_START)}~{_d(wk_end)}'
    # (標題列, 上週起始欄, 本週起始欄) —— 本週欄 = 2 + (1+3×品項數)
    for _r, _c_pw, _c_wk in [(21, 2, 12), (31, 2, 18), (41, 2, 9), (51, 2, 18)]:
        ws_misc.cell(_r, _c_pw).value = _misc_pw
        ws_misc.cell(_r, _c_wk).value = _misc_wk

    def _rep_w(ws, row, la, lb):
        cnt = 0
        for c in range(1, ws.max_column+1):
            v = ws.cell(row, c).value
            if isinstance(v, str) and len(v) >= 2 and v[0]=='W' and v[1:].isdigit():
                cnt += 1
                ws.cell(row, c).value = la if cnt%2==1 else lb

    pw_lbl = f'{_d(PW_START)}~{_d(PW_END)}';  wk_lbl = f'{_d(WK_START)}~{_d(wk_end)}'
    _rep_w(ws_wk, 3, pw_lbl, wk_lbl);  _rep_w(ws_wk, 13, pw_lbl, wk_lbl)
    ws_wk.cell(22,1).value = wk_lbl;   ws_wk.cell(31,1).value = pw_lbl

    pm_s_lbl = f'{_d(PM_SAME_START)}~{_d(PM_SAME_END)}';  mtd_lbl = f'{_d(MTD_START)}~{_d(MTD_END)}'
    ws_mo.cell(1,1).value = f'月累積對照  ·  {MTD_START.year}/{mtd_lbl}  vs  {PM_SAME_START.year}/{pm_s_lbl}'
    for c in range(1, ws_mo.max_column+1):
        v = ws_mo.cell(3, c).value
        if not isinstance(v, str) or '\n' not in v: continue
        base = v.rsplit('\n', 1)[0]
        if c in {4,7,10,13,16,19}:   ws_mo.cell(3,c).value = base+'\n'+pm_s_lbl
        elif c in {5,8,11,14,17,20}: ws_mo.cell(3,c).value = base+'\n'+mtd_lbl
    pm_s_ymd=f'{PM_SAME_START.year}\n{pm_s_lbl}'; mtd_ymd=f'{MTD_START.year}\n{mtd_lbl}'
    for c in range(1, ws_mo.max_column+1):
        if ws_mo.cell(13,c).value is None: continue
        # 26/27 = 平均單價的對照期/本期，早期漏列導致日期永遠停在範本殘值
        if c in {2,5,8,11,14,26}:  ws_mo.cell(13,c).value = pm_s_ymd
        elif c in {3,6,9,12,15,27}: ws_mo.cell(13,c).value = mtd_ymd
    ws_mo.cell(22,1).value = f'{MTD_START.year}\n{mtd_lbl}'
    ws_mo.cell(31,1).value = f'{PM_SAME_START.year}\n{pm_s_lbl}'

    ly_lbl = f'{_d(LYMO_START)}~{_d(LYMO_END)}'
    ws_ly.cell(1,1).value = f'去年同期對照  ·  本月 {MTD_START.year}/{mtd_lbl}  vs  去年同期 {LYMO_START.year}/{ly_lbl}'
    for c in range(1, ws_ly.max_column+1):
        v = ws_ly.cell(3,c).value
        if not isinstance(v, str) or '\n' not in v: continue
        parts = v.split('\n')
        if len(parts) >= 3:
            base = '\n'.join(parts[:-2])
            if c in {2,5,8,11,14,17}:   ws_ly.cell(3,c).value = f'{base}\n{LYMO_START.year}\n{ly_lbl}'
            elif c in {3,6,9,12,15,18}: ws_ly.cell(3,c).value = f'{base}\n{MTD_START.year}\n{mtd_lbl}'
    ly_ymd=f'{LYMO_START.year}\n{ly_lbl}'; cy_ymd=f'{MTD_START.year}\n{mtd_lbl}'
    for c in range(1, ws_ly.max_column+1):
        if ws_ly.cell(13,c).value is None: continue
        # 26/27 = 平均單價的對照期/本期，早期漏列導致日期永遠停在範本殘值
        if c in {2,5,8,11,14,26}:  ws_ly.cell(13,c).value = ly_ymd
        elif c in {3,6,9,12,15,27}: ws_ly.cell(13,c).value = cy_ymd
    ws_ly.cell(22,1).value = f'{MTD_START.year}\n{mtd_lbl}'
    ws_ly.cell(31,1).value = f'{LYMO_START.year}\n{ly_lbl}'
    # 第3列右半（3PP/SA Care/AC搭售率、禮券金額）年份標籤：20/22/24/26=去年, 21/23/25/27=今年
    for c in (20, 22, 24, 26): ws_ly.cell(3, c).value = ly_ymd
    for c in (21, 23, 25, 27): ws_ly.cell(3, c).value = cy_ymd

    ytd_ly_lbl=f'{_d(YTD_S_LY)}~{_d(YTD_E_LY)}'; ytd_cy_lbl=f'{_d(YTD_S_CY)}~{_d(YTD_E_CY)}'
    for c in range(1, ws_yoy.max_column+1):
        v = ws_yoy.cell(3,c).value
        if not isinstance(v, str) or '\n' not in v: continue
        parts = v.split('\n')
        if len(parts) >= 3:
            base = '\n'.join(parts[:-2])
            if c in {2,5,8,11,14,17}:   ws_yoy.cell(3,c).value = f'{base}\n{YTD_S_LY.year}\n{ytd_ly_lbl}'
            elif c in {3,6,9,12,15,18}: ws_yoy.cell(3,c).value = f'{base}\n{YTD_S_CY.year}\n{ytd_cy_lbl}'
    ws_yoy.cell(1,1).value = (f'整年同期對照  ·  {YTD_S_CY.year}/{ytd_cy_lbl}'
                              f'  vs  {YTD_S_LY.year}/{ytd_ly_lbl}')
    ytd_ly_ymd=f'{YTD_S_LY.year}\n{ytd_ly_lbl}'; ytd_cy_ymd=f'{YTD_S_CY.year}\n{ytd_cy_lbl}'
    for c in range(1, ws_yoy.max_column+1):
        if ws_yoy.cell(13,c).value is None: continue
        # 26/27 = 平均單價的對照期/本期，早期漏列導致日期永遠停在範本殘值
        if c in {2,5,8,11,14,26}:  ws_yoy.cell(13,c).value = ytd_ly_ymd
        elif c in {3,6,9,12,15,27}: ws_yoy.cell(13,c).value = ytd_cy_ymd
    ws_yoy.cell(22,1).value = f'{YTD_S_CY.year}\n{ytd_cy_lbl}'
    ws_yoy.cell(31,1).value = f'{YTD_S_LY.year}\n{ytd_ly_lbl}'
    # 第3列右半（3PP/SA Care/AC搭售率、禮券金額）年份標籤：20/22/24/26=去年, 21/23/25/27=今年
    for c in (20, 22, 24, 26): ws_yoy.cell(3, c).value = ytd_ly_ymd
    for c in (21, 23, 25, 27): ws_yoy.cell(3, c).value = ytd_cy_ymd

    # ── 機種週別台數 ──
    _fill_class_weeks(wb, df_cy, wk_end, log)

    # ── 首賣比較（新 iPhone 首賣後 LAUNCH_SHOW_DAYS 天內才有）──
    if LAUNCH:
        _fill_launch_compare(wb, df_cy, df_ly, LAUNCH, sa_prices, log)

    # ── 月進度（本月快照 + 1月至今逐月趨勢）──
    log('產生月進度分頁…')
    _months = []
    for _m in range(1, MTD_START.month + 1):
        _s = date(MTD_START.year, _m, 1)
        _e = (MTD_END if _m == MTD_START.month
              else date(MTD_START.year, _m, monthrange(MTD_START.year, _m)[1]))
        _months.append((MTD_START.year, _m, _s, _e))
    try:
        import google_target
        _targets, _dup_months = google_target.read_targets_range(
            [(y, m) for y, m, _s, _e in _months], STORE_CODES, log)
    except Exception as _e:
        log(f'  ⚠️ 月目標讀取整段失敗，達成率將留白：{_e}')
        _targets, _dup_months = {}, set()
    _fill_month_progress(wb, df_cy, _targets, _months, sa_prices, _dup_months, log)

    # ── 分頁排序：配件七張移到最後（其餘維持原順序）──
    # list.sort 是穩定排序，兩群各自的相對順序都不會變
    wb._sheets.sort(key=lambda w: w.title.startswith('配件'))
    log(f'分頁順序：{" / ".join(wb.sheetnames)}')

    # ── 結構自我檢查（抓「填錯格子 / 範本跑版」這類默默出錯）──
    _verify_structure(wb, rows_stores, log)

    log('儲存 Excel…')
    buf = BytesIO()
    wb.save(buf)
    return buf.getvalue()



MONTH_SHEET = '月進度'


def _fill_month_progress(wb, df_cy, targets, months, sa_prices, dup_months, log):
    """產生「月進度」分頁：本月快照 + 1月至今的逐月趨勢。

    版面三段（由上而下）：
      A. 本月快照   —— 六店＋北一區 × 五組指標，全部是公式
      B. 逐月趨勢   —— 七張小表（達成率／3PP／SACare／EDU×4），門市 × 月份
      C. 明細區     —— 唯一寫死數字的地方；A、B 兩段都只是引用它
    改明細區的數字，上面兩段會自動重算（「輸出 Excel 一律保留公式」）。

    months: [(year, month, start_date, end_date), ...] 1月~本月，本月為 MTD 區間
    targets: {'YYYY-MM': {store_code: {'revenue','tpp','sac'}}}，缺月就沒有該鍵
    dup_months: 目標與前月一字不差的可疑月份，會在趨勢表的月份欄加 ⚠️ 標記
    """
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.utils import get_column_letter as gcl

    if MONTH_SHEET in wb.sheetnames:
        del wb[MONTH_SHEET]
    ws = wb.create_sheet(MONTH_SHEET)

    HEAD = PatternFill('solid', fgColor='FF1B6FD4')
    SUBT = PatternFill('solid', fgColor='FF2E86E0')
    TOTF = PatternFill('solid', fgColor='FFDCE9F7')
    GREY = PatternFill('solid', fgColor='FFF2F2F2')
    WHITE = Font(bold=True, color='FFFFFFFF')
    THIN = Side(style='thin', color='FFBFBFBF')
    BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
    FMT_INT, FMT_PCT = '#,##0', '0.0%'
    RED = Font(color='FFFF0000')

    stores = list(eng.STORES.items())          # [(code, name)] 六店
    n_st = len(stores)
    rows_all = stores + [('ALL', REGION_NAME)]
    edu_stores = [(c, n) for c, n in stores if c not in eng.EDU_EXCLUDE]

    # ── C. 明細區（先算位置，A/B 才有得引用）──────────────────────
    # 每月一區塊，區塊內七列（六店 + 北一區）
    DET_HDR = 3 + 9 + 1 + 7 * (len(months) + 2) + 2   # A 段 + B 段之後
    # A 段固定 9 列、B 段每張表 (2 + 7) 列共 7 張 + 表間空列
    A_START = 4
    B_START = A_START + len(rows_all) + 3
    B_TABLE_H = len(rows_all) + 3                     # 標題 + 表頭 + 七列 + 空列
    N_TREND = 7
    DET_START = B_START + N_TREND * B_TABLE_H + 2

    def det_row(mi, si):
        return DET_START + 2 + mi * len(rows_all) + si

    DET_COLS = ['月份', '門市', '月目標(含稅)', '總業績(含Care)', '3PP金額(不含Care)',
                'SA Care金額', '3PP目標金額', 'SA Care目標金額',
                'Mac教育', 'Mac總', 'iPad教育', 'iPad總',
                'Watch教育', 'Watch總', 'Pencil教育', 'Pencil總']
    # 欄號：C=3 目標, D=4 業績, E=5 3PP, F=6 SACare, G=7 3PP目標, H=8 SACare目標
    #       I/J=Mac, K/L=iPad, M/N=Watch, O/P=Pencil
    C_TGT, C_REV, C_TPP, C_SAC, C_TTGT, C_STGT = 3, 4, 5, 6, 7, 8
    EDU_COL = {'Mac': 9, 'iPad': 11, 'Watch': 13, 'Pencil': 15}

    ws.cell(DET_START, 1).value = 'C. 明細區（唯一寫死的數字；上面兩段都是引用這裡的公式）'
    ws.cell(DET_START, 1).font = Font(bold=True, size=12)
    for i, lab in enumerate(DET_COLS):
        c = ws.cell(DET_START + 1, i + 1)
        c.value = lab; c.fill = SUBT; c.font = WHITE
        c.alignment = CENTER; c.border = BORDER

    log(f'  計算 {len(months)} 個月 × {len(rows_all)} 列的月度指標…')
    for mi, (yy, mm, m_s, m_e) in enumerate(months):
        ym = f'{yy}-{mm:02d}'
        tgt = targets.get(ym, {})
        for si, (code, name) in enumerate(rows_all):
            r = det_row(mi, si)
            sc = None if code == 'ALL' else code
            ws.cell(r, 1).value = f'{mm}月'
            ws.cell(r, 2).value = name
            m = eng.calc_store_metrics(df_cy, m_s, m_e, sc, sa_prices)
            ws.cell(r, C_REV).value = m['total_rev']
            ws.cell(r, C_TPP).value = m['tpp_excl_sa']
            ws.cell(r, C_SAC).value = m['sa_rev']
            if code == 'ALL':
                # 目標：六店加總用公式
                for col in (C_TGT, C_TTGT, C_STGT):
                    a, b = det_row(mi, 0), det_row(mi, n_st - 1)
                    ws.cell(r, col).value = f'=SUM({gcl(col)}{a}:{gcl(col)}{b})'
                # EDU：⚠️ 只加總「不排除」的門市（羅東不計）
                for cat, col in EDU_COL.items():
                    refs = '+'.join(
                        f'{gcl(col)}{det_row(mi, stores.index((c, n)))}'
                        for c, n in edu_stores)
                    ws.cell(r, col).value = f'={refs}'
                    refs2 = '+'.join(
                        f'{gcl(col + 1)}{det_row(mi, stores.index((c, n)))}'
                        for c, n in edu_stores)
                    ws.cell(r, col + 1).value = f'={refs2}'
            else:
                t = tgt.get(code)
                if t:
                    ws.cell(r, C_TGT).value  = int(round(t['revenue']))
                    ws.cell(r, C_TTGT).value = int(round(t['tpp']))
                    ws.cell(r, C_STGT).value = int(round(t['sac']))
                edu = eng.edu_units_all(df_cy, m_s, m_e, code)
                for cat, col in EDU_COL.items():
                    ws.cell(r, col).value     = edu[cat][0]
                    ws.cell(r, col + 1).value = edu[cat][1]
            for c in range(1, len(DET_COLS) + 1):
                ws.cell(r, c).border = BORDER
                ws.cell(r, c).number_format = FMT_INT if c >= 3 else 'General'
                if code == 'ALL':
                    ws.cell(r, c).fill = TOTF
                    ws.cell(r, c).font = Font(bold=True)

    cur_mi = len(months) - 1
    cur = months[cur_mi]
    days_passed = (cur[3] - cur[2]).days + 1
    days_total = monthrange(cur[0], cur[1])[1]
    pace = days_passed / days_total

    # ── A. 本月快照 ──────────────────────────────────────────────
    ws.cell(1, 1).value = (f'月進度  ·  {cur[0]}/{cur[1]:02d}  '
                           f'({cur[2]:%m/%d}~{cur[3]:%m/%d})  ·  '
                           f'月經過 {days_passed}/{days_total} 天 = {pace:.0%}')
    ws.cell(1, 1).font = Font(bold=True, size=14)
    if not targets.get(f'{cur[0]}-{cur[1]:02d}'):
        ws.cell(2, 1).value = '⚠️ 本月目標未取得（線上目標表讀取失敗），達成率欄留白'
        ws.cell(2, 1).font = Font(bold=True, color='FFC00000')

    A_HDR = ['門市', '月目標', '本月業績', '達成率', f'月經過({pace:.0%})', '缺口金額',
             '3PP搭售率', '3PP目標率', 'SACare搭售率', 'SACare目標率',
             'EDU-Mac', 'EDU-iPad', 'EDU-Watch', 'EDU-Pencil']
    ws.cell(A_START - 1, 1).value = 'A. 本月快照'
    ws.cell(A_START - 1, 1).font = Font(bold=True, size=12)
    for i, lab in enumerate(A_HDR):
        c = ws.cell(A_START, i + 1)
        c.value = lab; c.fill = HEAD; c.font = WHITE
        c.alignment = CENTER; c.border = BORDER

    for si, (code, name) in enumerate(rows_all):
        r = A_START + 1 + si
        d = det_row(cur_mi, si)
        ws.cell(r, 1).value = name
        ws.cell(r, 2).value = f'={gcl(C_TGT)}{d}'
        ws.cell(r, 3).value = f'={gcl(C_REV)}{d}'
        ws.cell(r, 4).value = f'=IF(B{r}=0,"",C{r}/B{r})'
        ws.cell(r, 5).value = pace
        ws.cell(r, 6).value = f'=IF(B{r}=0,"",C{r}-B{r})'
        ws.cell(r, 7).value = f'=IF(C{r}=0,"",{gcl(C_TPP)}{d}/C{r})'
        ws.cell(r, 8).value = f'=IF(B{r}=0,"",{gcl(C_TTGT)}{d}/B{r})'
        ws.cell(r, 9).value = f'=IF(C{r}=0,"",{gcl(C_SAC)}{d}/C{r})'
        ws.cell(r, 10).value = f'=IF(B{r}=0,"",{gcl(C_STGT)}{d}/B{r})'
        for j, (cat, col) in enumerate(EDU_COL.items()):
            cell = ws.cell(r, 11 + j)
            if code in eng.EDU_EXCLUDE:
                cell.value = '—'          # 教育價佔比不計此店（同每日追蹤主機口徑）
                cell.alignment = Alignment(horizontal='center')
            else:
                cell.value = (f'=IF({gcl(col + 1)}{d}=0,"",'
                              f'{gcl(col)}{d}/{gcl(col + 1)}{d})')
            cell.number_format = FMT_PCT
        for c in (2, 3, 6):
            ws.cell(r, c).number_format = FMT_INT
        for c in (4, 5, 7, 8, 9, 10):
            ws.cell(r, c).number_format = FMT_PCT
        for c in range(1, len(A_HDR) + 1):
            ws.cell(r, c).border = BORDER
            if code == 'ALL':
                ws.cell(r, c).fill = TOTF
                ws.cell(r, c).font = Font(bold=True)

    a_lo, a_hi = A_START + 1, A_START + len(rows_all)
    # 達成率未達 100% → 紅字（不上底色）
    ws.conditional_formatting.add(
        f'D{a_lo}:D{a_hi}',
        CellIsRule(operator='lessThan', formula=['1'], font=RED))

    # ── B. 逐月趨勢 ──────────────────────────────────────────────
    # (標題, 公式產生器) —— 每張表都是 門市 × 月份
    def f_rate(num_col, den_col):
        return lambda d: f'=IF({gcl(den_col)}{d}=0,"",{gcl(num_col)}{d}/{gcl(den_col)}{d})'

    trends = [
        ('B1. 業績達成率（本月業績 ÷ 月目標）', f_rate(C_REV, C_TGT), False),
        ('B2. 3PP 搭售率（不含 SA Care，金額口徑）', f_rate(C_TPP, C_REV), False),
        ('B3. SA Care 搭售率（金額口徑）', f_rate(C_SAC, C_REV), False),
        ('B4. EDU 佔比 — Mac', f_rate(EDU_COL['Mac'], EDU_COL['Mac'] + 1), True),
        ('B5. EDU 佔比 — iPad', f_rate(EDU_COL['iPad'], EDU_COL['iPad'] + 1), True),
        ('B6. EDU 佔比 — Watch', f_rate(EDU_COL['Watch'], EDU_COL['Watch'] + 1), True),
        ('B7. EDU 佔比 — Pencil', f_rate(EDU_COL['Pencil'], EDU_COL['Pencil'] + 1), True),
    ]

    for ti, (title, fml, is_edu) in enumerate(trends):
        top = B_START + ti * B_TABLE_H
        ws.cell(top, 1).value = title
        ws.cell(top, 1).font = Font(bold=True, size=12)
        h = ws.cell(top + 1, 1)
        h.value = '門市'; h.fill = SUBT; h.font = WHITE
        h.alignment = CENTER; h.border = BORDER
        for mi, (yy, mm, _s, _e) in enumerate(months):
            c = ws.cell(top + 1, 2 + mi)
            ym = f'{yy}-{mm:02d}'
            c.value = (f'{mm}月' + ('*' if mi == cur_mi else '')
                       + ('⚠️' if ym in dup_months else ''))
            c.fill = SUBT; c.font = WHITE
            c.alignment = CENTER; c.border = BORDER
        for si, (code, name) in enumerate(rows_all):
            r = top + 2 + si
            ws.cell(r, 1).value = name
            ws.cell(r, 1).border = BORDER
            for mi in range(len(months)):
                cell = ws.cell(r, 2 + mi)
                if is_edu and code in eng.EDU_EXCLUDE:
                    cell.value = '—'
                    cell.alignment = Alignment(horizontal='center')
                else:
                    cell.value = fml(det_row(mi, si))
                cell.number_format = FMT_PCT
                cell.border = BORDER
                if code == 'ALL':
                    cell.fill = TOTF
                    cell.font = Font(bold=True)
            if code == 'ALL':
                ws.cell(r, 1).fill = TOTF
                ws.cell(r, 1).font = Font(bold=True)
        # 只有達成率做標示：未達 100% 紅字。其餘表格不上色，避免整片色塊。
        if ti == 0:
            rng = f'B{top + 2}:{gcl(1 + len(months))}{top + 1 + len(rows_all)}'
            ws.conditional_formatting.add(
                rng, CellIsRule(operator='lessThan', formula=['1'], font=RED))

    ws.cell(B_START + N_TREND * B_TABLE_H, 1).value = (
        '* = 本月（未過完，僅到報表日）。'
        '⚠️ = 該月目標與前一個月完全相同，線上目標表該月分頁可能忘了更新，達成率僅供參考。'
        ' EDU 佔比排除部分門市，口徑同「每日追蹤主機」報表。')
    ws.cell(B_START + N_TREND * B_TABLE_H, 1).font = Font(size=9, color='FF808080')

    ws.column_dimensions['A'].width = 16
    for i in range(2, max(len(months) + 2, len(DET_COLS) + 1)):
        ws.column_dimensions[gcl(i)].width = 13
    ws.freeze_panes = 'B5'

    # 移到「重點項目進度」之後
    names = wb.sheetnames
    if '重點項目進度' in names:
        want = names.index('重點項目進度') + 1
        wb.move_sheet(MONTH_SHEET, offset=want - names.index(MONTH_SHEET))
    log(f'月進度分頁完成（{len(months)} 個月 × {len(rows_all)} 列）')


CLASS_SHEET = '機種週別台數'


def _fill_class_weeks(wb, df, wk_end: date, log):
    """產生「機種週別台數」分頁：各機種 × Apple 財年週 W01~W13（+上一季 W13 參考欄）。

    列是依 data/機種對照.json 動態產生的，不吃範本寫死的列位置；
    Total 與各群組合計都用 Excel 公式，改數字會自動重算。
    """
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

    mapping = json.loads(CLASS_MAP_FILE.read_text(encoding='utf-8'))
    cols, rows = eng.units_by_class_week(df, wk_end, mapping)
    fy, q, wk = eng.fy_week(eng.snap_week_end(wk_end))

    if CLASS_SHEET in wb.sheetnames:
        del wb[CLASS_SHEET]
    ws = wb.create_sheet(CLASS_SHEET)

    HEAD = PatternFill('solid', fgColor='FF1B6FD4')
    SUBT = PatternFill('solid', fgColor='FF2E86E0')
    TOTF = PatternFill('solid', fgColor='FF5AA9EE')
    WHITE = Font(bold=True, color='FFFFFFFF')
    AUTO = PatternFill('solid', fgColor='FFFFF2CC')   # 對照表沒列到的新機
    THIN = Side(style='thin', color='FFBFBFBF')
    BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
    CENTER = Alignment(horizontal='center', vertical='center')
    n_col = len(cols)                       # 參考欄 + 本季各週
    last_c = n_col + 2                      # A=機種名, 末欄=Total

    ws.cell(1, 1).value = (f'Apple 主機銷售台數  ·  FY{fy} Q{q}  '
                           f'({cols[1][1]:%m/%d}~{cols[-1][2]:%m/%d})  ·  截至 W{wk:02d}')
    ws.cell(1, 1).font = Font(bold=True, size=13)

    ws.cell(2, 1).value = 'Class Name'
    for i, (label, s_d, e_d) in enumerate(cols):
        c = ws.cell(2, i + 2)
        c.value = label
        c.comment = None
        ws.cell(3, i + 2).value = f'{s_d:%m/%d}~{e_d:%m/%d}'
    ws.cell(2, last_c).value = 'Total'
    ws.cell(3, 1).value = '（首欄 W13 為上一季末週參考，不計入 Total）'
    for c in range(1, last_c + 1):
        h = ws.cell(2, c)
        h.fill, h.font, h.alignment, h.border = HEAD, WHITE, CENTER, BORDER
        ws.cell(3, c).alignment = CENTER
        ws.cell(3, c).font = Font(size=8, color='FF808080')

    r = 4
    group_rows = {}
    for row in rows:
        group_rows.setdefault(row['group'], []).append(row)

    for group, members in group_rows.items():
        first = r
        for member in members:
            ws.cell(r, 1).value = member['label']
            for i, u in enumerate(member['units']):
                cell = ws.cell(r, i + 2)
                cell.value = u if u else None
                cell.alignment, cell.border = CENTER, BORDER
                if member['auto']:
                    cell.fill = AUTO
            if member['auto']:
                ws.cell(r, 1).fill = AUTO
                ws.cell(r, last_c).fill = AUTO
            ws.cell(r, last_c).value = f'=SUM(C{r}:{chr(64 + n_col + 1)}{r})'
            ws.cell(r, last_c).alignment = CENTER
            ws.cell(r, 1).border = BORDER
            ws.cell(r, last_c).border = BORDER
            r += 1
        ws.cell(r, 1).value = group
        for c in range(2, last_c + 1):
            col = chr(64 + c)
            ws.cell(r, c).value = f'=SUM({col}{first}:{col}{r - 1})'
        for c in range(1, last_c + 1):
            cell = ws.cell(r, c)
            cell.fill = TOTF if c == last_c else SUBT
            cell.font, cell.alignment, cell.border = WHITE, CENTER, BORDER
        ws.cell(r, 1).alignment = Alignment(horizontal='left', vertical='center')
        r += 1

    ws.column_dimensions['A'].width = 22
    for c in range(2, last_c + 1):
        ws.column_dimensions[chr(64 + c)].width = 7.5
    ws.freeze_panes = 'B4'

    autos = [x['label'] for x in rows if x['auto']]
    if autos:
        r += 1
        ws.cell(r, 1).value = ('黃底 = 對照表沒列到的新機，已用 EPB 分類名稱暫代並計入合計。'
                               '要正名或改不計，改 data/機種對照.json。')
        ws.cell(r, 1).font = Font(bold=True, color='FFBF8F00')
        log(f'  ⚠️ 機種表有 {len(autos)} 個新機種自動成列：{"、".join(autos)}')

    log(f'機種週別台數：FY{fy} Q{q} W01~W{len(cols) - 1:02d}，{len(rows)} 個機種')


LAUNCH_FILE      = ROOT / 'data' / '首賣設定.json'
LAUNCH_SHEET     = '首賣比較'
LAUNCH_SHOW_DAYS = 90   # 首賣後幾天內的週報才產生「首賣比較」分頁


def _launch_periods(wk_end: date, today: date = None):
    """首賣比較的期間（今年, 去年）。週報結束日不在首賣後 LAUNCH_SHOW_DAYS 天內 → None。

    首三天：固定首賣日起 3 天（今年 首賣日~+2、去年 首賣日~+2），不被週報結束日截掉；
      第 3 天還沒過完時，今年那幾欄就只有已發生的天數（表上會註明）。
    累積：今年首賣日 ~ **匯出前一天**。首賣數字每天都在累加，所以截點跟著匯出日走、
      不是週報結束日（否則週一產上週的報表看不到週末之後的累積）；收在前一天是因為
      匯出當天還沒營業完，半天拿去比去年一整天不對等。去年對齊同樣天數。
    """
    if not LAUNCH_FILE.exists():
        return None
    cfg = json.loads(LAUNCH_FILE.read_text(encoding='utf-8'))
    cy_l = date.fromisoformat(cfg['今年']['首賣日'])
    ly_l = date.fromisoformat(cfg['去年']['首賣日'])
    if not (0 <= (wk_end - cy_l).days < LAUNCH_SHOW_DAYS):
        return None
    today = today or date.today()
    # 匯出前一天；首賣當天就匯出時前一天還在首賣前，只能收在首賣日本身
    cum_end = max(cy_l, today - timedelta(days=1))
    days = (cum_end - cy_l).days + 1
    p3_end = cy_l + timedelta(days=2)
    return {
        'cfg': cfg, 'days': days, 'p3_end': p3_end,
        'p3_ready': p3_end < today, 'cum_end': cum_end,
        'p3':  ((cy_l, p3_end), (ly_l, ly_l + timedelta(days=2))),
        'cum': ((cy_l, cum_end), (ly_l, ly_l + timedelta(days=days - 1))),
    }


def _fill_launch_compare(wb, df_cy, df_ly, lp: dict, sa_prices: dict, log):
    """產生「首賣比較」分頁：首三天與累積各一組，版面與樣式都照公版。

    一、門市業績比較 —— 照「BY店 本週比較」，上週/本週換成去年/今年，
        並在 SA Care 搭售率後面加 AC 搭售率。
    二、機型配件比較 —— 照「BY店 本週其他細項」的 iPhone 配件件數表，
        18 Pro／17 Pro、18 Pro Max／17 Pro Max、Total 三列。
    三、配件銷售排名 Top 20（累積期間）。
    樣式（字型、底色、框線、數字格式）逐格從公版分頁複製，所以和 BY店 各表一致。
    """
    from copy import copy as _copy
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter as L

    cfg = lp['cfg']
    models = (cfg['今年']['機型'], cfg['去年']['機型'])   # 0=今年, 1=去年
    dfs = (df_cy, df_ly)
    codes = list(eng.STORES)
    tpl_biz, tpl_misc = wb['BY店 本週比較'], wb['BY店 本週其他細項']
    tpl_yoy = wb['BY店 去年同期']          # 台數表與保固搭售率表的樣式來源
    _traffic_cache = _load_traffic()

    if LAUNCH_SHEET in wb.sheetnames:
        del wb[LAUNCH_SHEET]
    ws = wb.create_sheet(LAUNCH_SHEET)

    # 公版樣式來源列：群組表頭／子表頭／資料列／Total 列。
    # 依店數推算，北一（6 店）北二（7 店）共用同一份程式碼：
    # 本週比較 資料列從 4 起、Total 緊接在各店之後；
    # 其他細項的 iPhone 配件件數子表起始列兩區不同（北一 21、北二 23），用 A 欄標題找。
    _misc_head = next((r for r in range(1, tpl_misc.max_row + 1)
                       if str(tpl_misc.cell(r, 1).value or '').startswith('iPhone 配件件數')), None)
    if _misc_head is None:
        raise ValueError('範本「BY店 本週其他細項」找不到「iPhone 配件件數」子表，無法取樣式')
    # 台數表（上月/本月那張）與保固搭售率表（iOS搭售率那張）在「BY店 去年同期」的列位
    _unit_head = next((r for r in range(1, tpl_yoy.max_row + 1)
                       if tpl_yoy.cell(r, 18).value == '上月'), None)
    _acpp_head = next((r for r in range(1, tpl_yoy.max_row + 1)
                       if tpl_yoy.cell(r, 26).value == 'iOS搭售率'), None)
    if _unit_head is None or _acpp_head is None:
        raise ValueError('範本「BY店 去年同期」找不到台數表或保固搭售率表，無法取樣式')
    UNIT_ROWS = {'head': _unit_head, 'sub': _unit_head + 1, 'data': _unit_head + 2,
                 'total': _unit_head + 2 + len(codes)}
    ACPP_ROWS = {'head': _acpp_head, 'data': _acpp_head + 1,
                 'total': _acpp_head + 1 + len(codes)}
    BIZ_ROWS  = {'head': 2, 'sub': 3, 'data': 4, 'total': 4 + len(codes)}
    MISC_ROWS = {'head': _misc_head, 'sub': _misc_head + 1, 'data': _misc_head + 2,
                 'total': _misc_head + 2 + len(codes)}
    # 我的欄 → 公版欄（公版差異四欄已移到最後：搭售率 T~Y、禮券 Z~AB、差異 AC~AF）
    BIZ_COLS = {**{c: c for c in range(1, 20)},
                20: 29, 21: 30, 22: 31, 23: 32,
                **{c: c - 4 for c in range(24, 33)}}
    MISC_COLS = {c: c for c in range(1, 28)}

    def styled(src_ws, src_r, r, c, src_c, v=None):
        x = ws.cell(r, c)
        if v is not None:
            x.value = v
        x._style = _copy(src_ws.cell(src_r, src_c)._style)
        return x

    def title(r, text, size=12):
        ws.cell(r, 1).value = text
        ws.cell(r, 1).font = Font(name='Microsoft JhengHei', bold=True, size=size,
                                  color='FF1F3864')

    def note(r, text):
        ws.cell(r, 1).value = text
        ws.cell(r, 1).font = Font(name='Microsoft JhengHei', size=9, color='FF808080')

    # ── 一、門市業績比較（照 BY店 本週比較）──
    def biz_table(r, per):
        (cy_s, cy_e), (ly_s, ly_e) = lp[per]
        M = {yi: {c: eng.calc_store_metrics(dfs[yi], *lp[per][yi], c, sa_prices) for c in codes}
             for yi in (0, 1)}
        ly_lbl, cy_lbl = f'去年\n{ly_s:%m/%d}~{ly_e:%m/%d}', f'今年\n{cy_s:%m/%d}~{cy_e:%m/%d}'
        heads = {2: '總業績(未加SA Care)', 5: '3PP(未加SA Care)', 8: 'SA Care',
                 11: 'AC', 14: '總業績', 17: '3PP', 20: '總業績差異',
                 21: '3PP(未加SA Care)差異', 22: 'SA Care差異', 23: 'AC差異',
                 24: '3PP搭售率(未加Care)', 26: 'SA Care搭售率', 28: 'AC搭售率', 30: '禮券金額'}
        subs = {1: '門市'}
        for c0 in (2, 5, 8, 11, 14, 17, 30):            # 去年／今年／成長%
            subs.update({c0: ly_lbl, c0 + 1: cy_lbl, c0 + 2: '成長%'})
        for c0 in (24, 26, 28):                          # 搭售率只有去年／今年
            subs.update({c0: ly_lbl, c0 + 1: cy_lbl})
        for c in range(1, 33):
            styled(tpl_biz, BIZ_ROWS['head'], r, c, BIZ_COLS[c], heads.get(c))
            styled(tpl_biz, BIZ_ROWS['sub'], r + 1, c, BIZ_COLS[c], subs.get(c))
        # 不合併儲存格：公版「BY店 本週比較」的群組標題也是靠文字溢出顯示，
        # 而且 openpyxl 存檔時會把合併範圍內非左上格的樣式丟掉（底色、框線會缺一塊）
        ws.row_dimensions[r].height = 36
        ws.row_dimensions[r + 1].height = 42

        r0 = r + 2
        rt = r0 + len(codes)
        keys = [(2, 'total_excl_sa'), (5, 'tpp_excl_sa'), (8, 'sa_rev'), (11, 'acpp_plus'),
                (14, 'total_rev'), (17, 'tpp_rev'), (30, 'coupon_rev')]
        for i, code in enumerate(codes + ['ALL']):
            rr, last = r0 + i, code == 'ALL'
            src_r = BIZ_ROWS['total'] if last else BIZ_ROWS['data'] + i
            for c in range(1, 33):
                styled(tpl_biz, src_r, rr, c, BIZ_COLS[c])
            ws.cell(rr, 1).value = eng.STORES.get(code, 'Total')
            ws.row_dimensions[rr].height = 20
            for c0, key in keys:
                if last:
                    for c in (c0, c0 + 1):
                        ws.cell(rr, c).value = f'=SUM({L(c)}{r0}:{L(c)}{rt - 1})'
                else:
                    ws.cell(rr, c0).value = M[1][code][key]
                    ws.cell(rr, c0 + 1).value = M[0][code][key]
                old, nw = f'{L(c0)}{rr}', f'{L(c0 + 1)}{rr}'
                ws.cell(rr, c0 + 2).value = f'=IF({old}=0,0,({nw}-{old})/ABS({old}))'
            # 差異：總業績（含SA，O−N）／3PP(未加SA)／SA Care／AC
            for c_out, c0 in ((20, 14), (21, 5), (22, 8), (23, 11)):
                ws.cell(rr, c_out).value = f'={L(c0 + 1)}{rr}-{L(c0)}{rr}'
            # 搭售率：分子÷總業績(含SA)，去年用 N 欄、今年用 O 欄
            for c_out, c_num in ((24, 5), (26, 8), (28, 11)):
                for k in (0, 1):
                    den = f'{L(14 + k)}{rr}'
                    ws.cell(rr, c_out + k).value = f'=IF({den}=0,0,{L(c_num + k)}{rr}/{den})'
        return rt + 2

    # ── 二、台數表（照 BY店 去年同期 上半的台數/人流/平均單價表）──
    def units_table(r, per):
        (cy_s, cy_e), (ly_s, ly_e) = lp[per]
        M = {yi: {c: eng.calc_store_metrics(dfs[yi], *lp[per][yi], c, sa_prices)
                  for c in codes + [None]} for yi in (0, 1)}   # None = 全區（平均單價用）
        T = {yi: {c: _traffic_sum(_traffic_cache, c, *lp[per][yi]) for c in codes}
             for yi in (0, 1)}
        ly_lbl, cy_lbl = f'去年\n{ly_s:%m/%d}~{ly_e:%m/%d}', f'今年\n{cy_s:%m/%d}~{cy_e:%m/%d}'
        title(r, '主機台數 · 成交筆數 · 人流 · 平均單價', size=11)
        r += 1
        heads = {2: 'CPU', 5: 'iPad', 8: 'iPhone', 11: 'Watch', 14: 'AirPods',
                 18: '去年', 21: '今年', 26: '平均單價'}
        subs = {1: '門市', 18: '成交筆數', 19: '人流', 20: '提袋率',
                21: '成交筆數', 22: '人流', 23: '提袋率', 24: '差異人流', 25: '成長%',
                26: ly_lbl, 27: cy_lbl, 28: '差異金額', 29: '成長%'}
        for c0 in (2, 5, 8, 11, 14):
            subs.update({c0: ly_lbl, c0 + 1: cy_lbl, c0 + 2: '成長%'})
        for c in range(1, 30):
            styled(tpl_yoy, UNIT_ROWS['head'], r, c, c, heads.get(c))
            styled(tpl_yoy, UNIT_ROWS['sub'], r + 1, c, c, subs.get(c))
        ws.row_dimensions[r].height = 20
        ws.row_dimensions[r + 1].height = 32

        r0 = r + 2
        rt = r0 + len(codes)
        units = [(2, 'cpu_units'), (5, 'ipad_units'), (8, 'iphone_units'),
                 (11, 'watch_units'), (14, 'airpods_units')]
        for i, code in enumerate(codes + ['ALL']):
            rr, last = r0 + i, code == 'ALL'
            for c in range(1, 30):
                styled(tpl_yoy, UNIT_ROWS['total'] if last else UNIT_ROWS['data'] + i, rr, c, c)
            ws.cell(rr, 1).value = eng.STORES.get(code, 'Total')
            for c0, key in units + [(18, 'txn_count')]:
                cols = (c0, c0 + 1) if c0 != 18 else (18, 21)
                for k, c in enumerate(cols):
                    yi = 1 - k                        # 先去年後今年
                    ws.cell(rr, c).value = (f'=SUM({L(c)}{r0}:{L(c)}{rt - 1})' if last
                                            else M[yi][code][key])
                if c0 != 18:
                    old_, new_ = f'{L(c0)}{rr}', f'{L(c0 + 1)}{rr}'
                    ws.cell(rr, c0 + 2).value = f'=IF({old_}=0,0,({new_}-{old_})/ABS({old_}))'
            # 人流：無計數器門市用公式估（同公版）、Total 加總、其餘吃快取
            for c_txn, c_traf, yi in ((18, 19, 1), (21, 22, 0)):
                if last:
                    ws.cell(rr, c_traf).value = f'=SUM({L(c_traf)}{r0}:{L(c_traf)}{rt - 1})'
                elif not T[yi].get(code):
                    ws.cell(rr, c_traf).value = f'=ROUND({L(c_txn)}{rr}*0.85/0.3,0)'
                else:
                    ws.cell(rr, c_traf).value = T[yi][code]
                den = f'{L(c_traf)}{rr}'
                ws.cell(rr, c_traf + 1).value = f'=IF({den}=0,0,{L(c_txn)}{rr}/{den})'
            ws.cell(rr, 24).value = f'=V{rr}-S{rr}'
            ws.cell(rr, 25).value = f'=IF(S{rr}=0,0,(V{rr}-S{rr})/ABS(S{rr}))'
            for yi_, c in ((1, 26), (0, 27)):    # 平均單價＝業績/筆數（Total 用全區值，同公版）
                m = M[yi_][None if last else code]
                ws.cell(rr, c).value = (round(m['total_excl_sa'] / m['txn_count'])
                                        if m['txn_count'] else 0)
            ws.cell(rr, 28).value = f'=AA{rr}-Z{rr}'
            ws.cell(rr, 29).value = f'=IF(Z{rr}=0,0,(AA{rr}-Z{rr})/ABS(Z{rr}))'
        return rt + 2

    # ── 三、保固搭售率表（照 BY店 去年同期 下半，今年一張、去年一張）──
    def warranty_tables(r, per):
        from openpyxl.formatting.rule import CellIsRule
        from openpyxl.styles import Font as _F
        RED = _F(color='FFFF0000')
        M = {yi: {c: eng.calc_store_metrics(dfs[yi], *lp[per][yi], c, sa_prices) for c in codes}
             for yi in (0, 1)}
        cats = [(2, 'cpu_units', 'acpp_mac', 'sa_cpu'), (8, 'watch_units', 'acpp_watch', 'sa_watch'),
                (14, 'ipad_units', 'acpp_ipad', 'sa_ipad'),
                (20, 'iphone_units', 'acpp_iphone', 'sa_iphone'),
                (27, 'airpods_units', 'acpp_airpods', 'sa_airpods')]
        heads = {2: 'CPU', 3: 'Mac ACPP+', 4: 'ACPP+搭售率', 5: 'Mac SACare', 6: 'SACare搭售率',
                 7: '合計搭售率', 8: 'Watch', 9: 'Watch ACPP+', 10: 'ACPP+搭售率',
                 11: 'Watch SACare', 12: 'SACare搭售率', 13: '合計搭售率',
                 14: 'iPad', 15: 'iPad ACPP+', 16: 'ACPP+搭售率', 17: 'iPad SACare',
                 18: 'SACare搭售率', 19: '合計搭售率', 20: 'iPhone', 21: 'iPhone ACPP+',
                 22: 'ACPP+搭售率', 23: 'iPhone SACare', 24: 'SACare搭售率', 25: '合計搭售率',
                 26: 'iOS搭售率', 27: 'Airpods', 28: 'ACPP+', 29: 'ACPP+搭售率',
                 30: 'SACare', 31: 'SACare搭售率', 32: '合計搭售率'}
        for yi in (1, 0):                                   # 先去年、再今年
            s, e = lp[per][yi]
            tag = '今年' if yi == 0 else '去年'
            title(r, f'保固搭售率（{tag} {s:%m/%d}~{e:%m/%d}）', size=11)
            r += 1
            for c in range(1, 33):
                styled(tpl_yoy, ACPP_ROWS['head'], r, c, c,
                       f'{tag}\n{s:%m/%d}~{e:%m/%d}' if c == 1 else heads.get(c))
            ws.row_dimensions[r].height = 32
            r0 = r + 1
            rt = r0 + len(codes)
            for i, code in enumerate(codes + ['ALL']):
                rr, last = r0 + i, code == 'ALL'
                for c in range(1, 33):
                    styled(tpl_yoy, ACPP_ROWS['total'] if last else ACPP_ROWS['data'] + i, rr, c, c)
                ws.cell(rr, 1).value = eng.STORES.get(code, 'Total')
                m = None if last else M[yi][code]
                for c0, u_key, a_key, s_key in cats:
                    for c, key in ((c0, u_key), (c0 + 1, a_key), (c0 + 3, s_key)):
                        ws.cell(rr, c).value = (f'=SUM({L(c)}{r0}:{L(c)}{rt - 1})' if last
                                                else m[key])
                    den = f'{L(c0)}{rr}'
                    ws.cell(rr, c0 + 2).value = f'=IF({den}=0,0,{L(c0 + 1)}{rr}/{den})'
                    ws.cell(rr, c0 + 4).value = f'=IF({den}=0,0,{L(c0 + 3)}{rr}/{den})'
                    ws.cell(rr, c0 + 5).value = \
                        f'=IF({den}=0,0,({L(c0 + 1)}{rr}+{L(c0 + 3)}{rr})/{den})'
                # iOS 搭售率＝(iPhone+iPad 的 ACPP+ 與 SACare)/(iPhone+iPad 台數)
                ws.cell(rr, 26).value = (f'=IF(T{rr}+N{rr}=0,0,'
                                         f'(U{rr}+W{rr}+O{rr}+Q{rr})/(T{rr}+N{rr}))')
            # 合計搭售率未達目標轉紅字（同公版 WARRANTY_TARGETS）
            for col, tgt in WARRANTY_TARGETS.items():
                ws.conditional_formatting.add(
                    f'{L(col)}{r0}:{L(col)}{rt}',
                    CellIsRule(operator='lessThan', formula=[str(tgt)], font=RED))
            r = rt + 2
        return r

    # ── 二、機型配件比較（照 BY店 本週其他細項 的 iPhone 配件件數表，分門市）──
    def model_tables(r, per):
        """每個機型一張表 + 兩機型合計一張，列都是各店＋Total"""
        (cy_s, cy_e), (ly_s, ly_e) = lp[per]
        pairs = cfg['機型對照']                          # [[今年 label, 去年 label], …]
        by_label = ({m['label']: m for m in models[0]}, {m['label']: m for m in models[1]})
        for x in pairs:                                  # 設定檔打錯字要講清楚
            for yi, lab in enumerate(x):
                if lab not in by_label[yi]:
                    raise ValueError(
                        f'首賣設定.json 的「機型對照」寫了 {lab!r}，'
                        f'但{"今年" if yi == 0 else "去年"}機型清單只有 {list(by_label[yi])}')
        tbl = ([by_label[0][x[0]] for x in pairs], [by_label[1][x[1]] for x in pairs])
        # 分門市各算一次（同一店內通用款只算一次，跨店相加不會重複，所以 Total 可以用 SUM）
        A = {yi: {c: eng.launch_attach(dfs[yi], *lp[per][yi], c, tbl[yi]) for c in codes}
             for yi in (0, 1)}
        items = [item for item, _ in eng.LAUNCH_ACC_ITEMS]

        heads = {2: f'去年 {ly_s:%m/%d}~{ly_e:%m/%d}',
                 12: f'今年 {cy_s:%m/%d}~{cy_e:%m/%d}', 22: '差異數量', 25: '差異金額'}
        subs = {1: '門市'}
        for c0 in (2, 12):
            subs[c0] = 'iPhone台數'
            for j, item in enumerate(items):
                subs[c0 + 1 + j] = f'{item}數量'
                subs[c0 + 4 + j] = f'{item}金額'
                subs[c0 + 7 + j] = f'{item}佔比'
        for j, item in enumerate(items):
            subs[22 + j] = subs[25 + j] = item

        def one_table(r, label, pick):
            """pick(該店資料, yi) → 要填的 dict（某機型或兩機型合計）"""
            title(r, f'iPhone 配件件數（{label}）', size=11)
            r += 1
            for c in range(1, 28):
                styled(tpl_misc, MISC_ROWS['head'], r, c, MISC_COLS[c], heads.get(c))
                styled(tpl_misc, MISC_ROWS['sub'], r + 1, c, MISC_COLS[c], subs.get(c))
            r0 = r + 2
            rt = r0 + len(codes)
            for i, code in enumerate(codes + ['ALL']):
                rr, last = r0 + i, code == 'ALL'
                for c in range(1, 28):
                    styled(tpl_misc, MISC_ROWS['total'] if last else MISC_ROWS['data'] + i,
                           rr, c, MISC_COLS[c])
                ws.cell(rr, 1).value = eng.STORES.get(code, 'Total')
                for c0, yi in ((2, 1), (12, 0)):
                    if last:
                        for c in [c0] + [c0 + 1 + j for j in range(len(items))] \
                                      + [c0 + 4 + j for j in range(len(items))]:
                            ws.cell(rr, c).value = f'=SUM({L(c)}{r0}:{L(c)}{rt - 1})'
                    else:
                        d = pick(A[yi][code], yi)
                        ws.cell(rr, c0).value = d['host']
                        for j, item in enumerate(items):
                            ws.cell(rr, c0 + 1 + j).value = d[item]
                            ws.cell(rr, c0 + 4 + j).value = d[f'{item}_金額']
                    for j in range(len(items)):                   # 佔比＝數量÷台數
                        den = f'{L(c0)}{rr}'
                        ws.cell(rr, c0 + 7 + j).value = \
                            f'=IF({den}=0,0,{L(c0 + 1 + j)}{rr}/{den})'
                for j in range(len(items)):                        # 差異＝今年－去年
                    ws.cell(rr, 22 + j).value = f'={L(13 + j)}{rr}-{L(3 + j)}{rr}'
                    ws.cell(rr, 25 + j).value = f'={L(16 + j)}{rr}-{L(6 + j)}{rr}'
            return rt + 2

        for i, (m_cy, m_ly) in enumerate(zip(tbl[0], tbl[1])):
            lab = (f"{m_cy['label'].replace('iPhone ', '')}／"
                   f"{m_ly['label'].replace('iPhone ', '')}")
            r = one_table(r, lab, lambda a, yi, i=i:
                          a['models'][tbl[yi][i]['label']])
        r = one_table(r, '兩機型合計・不重複', lambda a, yi: a['total'])
        note(r, '配件依品名判機型。通用款（如「18 Pro/Pro Max」共用的鏡頭貼）在兩個機型各算一次，'
                '所以合計那張表不等於前兩張相加（同一店內只算一次）。')
        other = {yi: {it: sum(A[yi][c]['acc_other'][it] for c in codes) for it in items}
                 for yi in (0, 1)}
        note(r + 1, '對不到機型的 iPhone 配件（不列入本表）：'
             + '；'.join(f'{"今年" if yi == 0 else "去年"} '
                         + '、'.join(f'{k} {v:,}' for k, v in other[yi].items())
                         for yi in (0, 1)) + '。')
        return r + 3

    # ── 版面 ──
    log('產生首賣比較分頁…')
    cy_names = '/'.join(m['label'].replace('iPhone ', '') for m in models[0])
    ly_names = '/'.join(m['label'].replace('iPhone ', '') for m in models[1])
    title(1, f'iPhone 首賣比較  ·  今年 {cy_names}（{lp["cum"][0][0]:%Y/%m/%d} 首賣）'
             f'  vs  去年 {ly_names}（{lp["cum"][1][0]:%Y/%m/%d} 首賣）', size=14)
    note(2, '業績表＝門市全品項，口徑與「BY店 本週比較」相同（搭售率分母＝總業績含SA）。'
            '機型表只比 Pro 與 Pro Max，配件件數含贈品。今年 iPhone 不販售 SA Care。'
            f'累積＝首賣日～匯出前一天（數字每天累加，不含匯出當天的半天）；'
            f'本次匯出 {datetime.now():%Y/%m/%d %H:%M}。')

    r = 4
    for per, per_title in (('p3', '首三天'), ('cum', '首賣至今累積')):
        if per == 'p3':
            n = ('（3 天）' if lp['p3_ready']
                 else f'（3 天；今年到 {lp["p3_end"]:%m/%d} 為止，當天資料可能還沒齊）')
        else:
            n = f'（{lp["days"]} 天，截至 {lp["cum_end"]:%m/%d}）'
        title(r, f'■ {per_title}{n}', size=13)
        r = biz_table(r + 1, per)
        r = units_table(r, per)
        r = warranty_tables(r, per)
        r = model_tables(r, per)

    # ── 三、配件銷售排名（累積期間）──
    (cy_s, cy_e), (ly_s, ly_e) = lp['cum']
    title(r, f'iPhone 配件銷售排名 Top 20（首賣至今累積，{REGION_NAME}，排除贈品，依金額）')
    r += 1
    rank = (eng.launch_acc_ranking(df_cy, cy_s, cy_e), eng.launch_acc_ranking(df_ly, ly_s, ly_e))
    styled(tpl_misc, MISC_ROWS['head'], r, 1, 1, '排名')
    for yi, c0 in ((1, 2), (0, 9)):
        lbl = (f'去年 {ly_s:%m/%d}~{ly_e:%m/%d}' if yi else f'今年 {cy_s:%m/%d}~{cy_e:%m/%d}')
        for c in range(c0, c0 + 7):
            styled(tpl_misc, MISC_ROWS['head'], r, c, 2)
        ws.cell(r, c0).value = f'{lbl} 品名'
        ws.cell(r, c0 + 5).value = '件數'
        ws.cell(r, c0 + 6).value = '金額'
    for k in range(20):
        rr = r + 1 + k
        styled(tpl_misc, MISC_ROWS['data'], rr, 1, 1, k + 1)
        ws.cell(rr, 1).alignment = Alignment(horizontal='center', vertical='center')
        for yi, c0 in ((1, 2), (0, 9)):
            name, u, amt = rank[yi][k] if k < len(rank[yi]) else ('', None, None)
            for c in range(c0, c0 + 7):
                styled(tpl_misc, MISC_ROWS['data'], rr, c, 2)
            ws.cell(rr, c0).value = name
            ws.cell(rr, c0).alignment = Alignment(horizontal='left', vertical='center')
            ws.cell(rr, c0 + 5).value = u
            ws.cell(rr, c0 + 6).value = amt

    ws.column_dimensions['A'].width = 19
    for c in range(2, 33):
        ws.column_dimensions[L(c)].width = 13
    ws.freeze_panes = 'B4'
    log(f'  首賣比較：首三天 3 天、累積 {lp["days"]} 天')


def _verify_structure(wb, rows_stores, log):
    """產報前驗證版面：店名是否落在正確列、分頁是否齊全、日期是否有填。
    發現問題就丟例外中止，避免默默產出對不上的報表。
    """
    issues = []
    expect_names = [eng.STORES[c] for c in rows_stores if c != 'ALL'] + ['Total']

    # 1. BY 四表業績區（第 4 列起）店名順序正確
    for sh in ['BY店 本週比較', 'BY店 月累積', 'BY店 去年同期', 'BY店 整年同期']:
        if sh not in wb.sheetnames:
            issues.append(f'缺少分頁「{sh}」'); continue
        ws = wb[sh]
        got = [str(ws.cell(4 + i, 1).value or '').strip() for i in range(len(expect_names))]
        if got != expect_names:
            issues.append(f'「{sh}」業績區店名對不上：預期{expect_names}，實得{got}')

    # 2. 每間門市的配件分頁都存在
    for c in rows_stores:
        if c == 'ALL':
            continue
        sname = f'配件 - {eng.STORES[c]}'
        if sname not in wb.sheetnames:
            issues.append(f'缺少配件分頁「{sname}」')

    # 3. 「BY店 本週其他細項」六個子表的店名都落在正確列
    #    （這張表的列位置在 server.py 是寫死的，填錯格不會有任何錯誤訊息）
    if 'BY店 本週其他細項' not in wb.sheetnames:
        issues.append('缺少分頁「BY店 本週其他細項」')
    else:
        ws_m = wb['BY店 本週其他細項']
        for first_row, label in [(3, 'SAcare檢測新機'), (13, '喇叭'), (23, 'iPhone配件'),
                                 (33, 'iPad配件'), (43, 'Watch配件'), (53, 'CPU配件')]:
            got = [str(ws_m.cell(first_row + i, 1).value or '').strip()
                   for i in range(len(expect_names))]
            if got != expect_names:
                issues.append(f'「本週其他細項」{label} 子表(第 {first_row} 列起)店名對不上：'
                              f'預期{expect_names}，實得{got}')

    # 4. 「重點項目進度」分頁存在且門市標題正確
    if '重點項目進度' not in wb.sheetnames:
        issues.append('缺少分頁「重點項目進度」')
    else:
        ws_p = wb['重點項目進度']
        store_names = [eng.STORES[c] for c in rows_stores if c != 'ALL']
        for hdr_row in (2, 10, 16, 23):
            got = [str(ws_p.cell(hdr_row, 2 + i).value or '').strip()
                   for i in range(len(store_names))]
            if got != store_names:
                issues.append(f'「重點項目進度」第 {hdr_row} 列門市標題對不上：'
                              f'預期{store_names}，實得{got}')

    # 5. 本週比較第 3 列要有日期字樣（確認日期標題有更新）
    ws_wk = wb['BY店 本週比較']
    if not any('~' in str(ws_wk.cell(3, c).value or '') for c in range(1, 33)):
        issues.append('「BY店 本週比較」第 3 列找不到日期區間，標題可能沒更新')

    # 6. 「月進度」分頁存在，且 A 段店名落在正確列
    if MONTH_SHEET not in wb.sheetnames:
        issues.append(f'缺少分頁「{MONTH_SHEET}」')
    else:
        ws_mp = wb[MONTH_SHEET]
        want = [eng.STORES[c] for c in rows_stores if c != 'ALL'] + [REGION_NAME]
        got = [str(ws_mp.cell(5 + i, 1).value or '').strip() for i in range(len(want))]
        if got != want:
            issues.append(f'「{MONTH_SHEET}」A 段店名對不上：預期{want}，實得{got}')

    if issues:
        msg = '結構檢查未通過：\n  - ' + '\n  - '.join(issues)
        log('✗ ' + msg)
        raise RuntimeError(msg)
    log('結構檢查通過 ✓')


# ─── Job 管理 ─────────────────────────────────────────────────
def _run_job(job_id: str, wk_end_str: str, use_full_month: bool = False,
             custom_periods: dict = None):
    def log(msg):
        ts = time.strftime('%H:%M:%S')
        with _LOCK:
            JOBS[job_id]['messages'].append(f'[{ts}] {msg}')

    with _LOCK:
        JOBS[job_id]['status'] = 'running'

    try:
        wk_end = (custom_periods['wk'][1] if custom_periods
                  else date.fromisoformat(wk_end_str))
        result = _fill_workbook(wk_end, log, use_full_month=use_full_month,
                                custom_periods=custom_periods)
        suffix = '_自訂' if custom_periods else ('_完整月' if use_full_month else '')
        filename = f'北一區週報_{wk_end}{suffix}.xlsx'
        with _LOCK:
            JOBS[job_id]['status']   = 'done'
            JOBS[job_id]['result']   = result
            JOBS[job_id]['filename'] = filename
        log(f'✓ 完成！({len(result):,} bytes)')
    except Exception:
        tb = traceback.format_exc()
        with _LOCK:
            JOBS[job_id]['status'] = 'error'
            JOBS[job_id]['error']  = tb
        log(f'✗ 錯誤:\n{tb}')


# ─── HTTP Handler ─────────────────────────────────────────────
class Handler(SimpleHTTPRequestHandler):
    def __init__(self, *args, **kwargs):
        super().__init__(*args, directory=str(STATIC_ROOT), **kwargs)

    def log_message(self, fmt, *args):
        pass  # suppress request logs

    def _origin_ok(self) -> bool:
        """只接受：自己的頁面、ShopperTrak 頁上的人流插件、插件背景。
        沒帶 Origin 的是 curl／Python 等非瀏覽器呼叫，照常放行。"""
        headers = getattr(self, 'headers', None)   # 請求列格式錯誤時還沒解析 headers
        origin = headers.get('Origin') if headers else None
        if not origin:
            return True
        port = self.server.server_address[1]
        return (origin in (f'http://127.0.0.1:{port}', f'http://localhost:{port}',
                           'https://analytics.shoppertrak.com')
                or origin.startswith('chrome-extension://'))

    def end_headers(self):
        self.send_header('Cache-Control', 'no-store')
        headers = getattr(self, 'headers', None)
        origin = headers.get('Origin') if headers else None
        if origin and self._origin_ok():
            self.send_header('Access-Control-Allow-Origin', origin)
            self.send_header('Vary', 'Origin')
            self.send_header('Access-Control-Allow-Headers', 'Content-Type')
            self.send_header('Access-Control-Allow-Methods', 'POST, GET, OPTIONS')
            # 允許 ShopperTrak（https）對本機（127.0.0.1）的 Private Network Access 預檢
            self.send_header('Access-Control-Allow-Private-Network', 'true')
        super().end_headers()

    def do_OPTIONS(self):
        self.send_response(204)
        self.end_headers()

    def send_json(self, status, data):
        body = json.dumps(data, ensure_ascii=False).encode('utf-8')
        self.send_response(status)
        self.send_header('Content-Type', 'application/json; charset=utf-8')
        self.send_header('Content-Length', str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def send_xlsx(self, filename, body):
        quoted = urllib.parse.quote(filename)
        self.send_response(200)
        self.send_header('Content-Type',
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
        self.send_header('Content-Disposition',
            f"attachment; filename*=UTF-8''{quoted}")
        self.send_header('Content-Length', str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def read_body(self):
        n = int(self.headers.get('Content-Length', 0))
        return json.loads(self.rfile.read(n).decode('utf-8') if n else '{}')

    def do_GET(self):
        p = urllib.parse.urlparse(self.path)
        qs = urllib.parse.parse_qs(p.query)

        if p.path == '/api/default-date':
            self.send_json(200, {'date': _last_saturday().isoformat()})
            return

        if p.path == '/api/shoppertrak-config':
            st = _load_local_config().get('shoppertrak', {})
            self.send_json(200, {'hasCreds': bool(st.get('username') and st.get('password')),
                                 'username': st.get('username', '')})
            return

        if p.path == '/api/periods':
            try:
                we = date.fromisoformat(qs.get('week_end', [''])[0])
                fm = qs.get('full_month', ['0'])[0] in ('1', 'true', 'True')
                self.send_json(200, _compute_periods(we, fm))
            except Exception as e:
                self.send_json(400, {'error': f'日期錯誤: {e}'})
            return

        if p.path == '/api/traffic-status':
            stores = _load_traffic()
            all_dates = sorted(d for days in stores.values() for d in days)
            try:
                with open(TRAFFIC_FILE, encoding='utf-8') as f:
                    updated = json.load(f).get('updated', '')
            except Exception:
                updated = ''
            self.send_json(200, {
                'storeCount': len(stores),
                'codes':      sorted(stores.keys()),
                'latest':     all_dates[-1] if all_dates else '',
                'earliest':   all_dates[0] if all_dates else '',
                'updated':    updated,
            })
            return

        if p.path == '/api/status':
            job_id = qs.get('jobId', [''])[0]
            with _LOCK:
                job = JOBS.get(job_id)
            if not job:
                self.send_json(404, {'error': '找不到工作'})
                return
            resp = {
                'status':   job['status'],
                'messages': list(job['messages']),
                'filename': job.get('filename', ''),
            }
            if job['status'] == 'error':
                resp['error'] = job.get('error', '未知錯誤')
            self.send_json(200, resp)
            return

        if p.path == '/api/download':
            job_id = qs.get('jobId', [''])[0]
            with _LOCK:
                job = JOBS.get(job_id)
            if not job or job['status'] != 'done':
                self.send_json(400, {'error': '檔案尚未就緒'})
                return
            self.send_xlsx(job['filename'], job['result'])
            return

        super().do_GET()

    def do_POST(self):
        # 其他網站可以不經預檢直接送 POST，只拿掉 CORS 標頭擋不住寫入
        if not self._origin_ok():
            self.send_json(403, {'error': '不允許的來源'})
            return
        p = urllib.parse.urlparse(self.path)
        if p.path == '/api/generate':
            custom_periods = None
            try:
                payload       = self.read_body()
                use_full_month = bool(payload.get('useFullMonth', False))
                cp_raw = payload.get('customPeriods')
                if cp_raw:
                    # 自訂模式：每組區間 [起, 迄] ISO 字串 → date tuple
                    keys = ['wk', 'pw', 'mtd', 'pm', 'lymo', 'ytd_cy', 'ytd_ly']
                    custom_periods = {}
                    for k in keys:
                        s, e = cp_raw[k]
                        custom_periods[k] = (date.fromisoformat(s), date.fromisoformat(e))
                    wk_end_s = cp_raw['wk'][1]
                else:
                    wk_end_s = str(payload.get('week_end', payload.get('wkEnd', ''))).strip()
                    date.fromisoformat(wk_end_s)  # validate
            except Exception as e:
                self.send_json(400, {'error': f'日期格式錯誤: {e}'})
                return
            job_id = str(uuid.uuid4())
            with _LOCK:
                JOBS[job_id] = {'status': 'pending', 'messages': [], 'result': None}
            threading.Thread(target=_run_job,
                             args=(job_id, wk_end_s, use_full_month, custom_periods),
                             daemon=True).start()
            self.send_json(200, {'jobId': job_id})
            return

        if p.path == '/api/traffic':
            # 插件背景推送人流：{ "stores": { "004": {"2026-05-24": 123, ...}, ... } }
            try:
                payload = self.read_body()
                stores  = payload.get('stores', {})
                if not isinstance(stores, dict):
                    raise ValueError('stores 格式錯誤')
                _merge_traffic(stores)
                n_days = sum(len(v) for v in stores.values())
            except Exception as e:
                self.send_json(400, {'error': f'人流資料錯誤: {e}'})
                return
            self.send_json(200, {'ok': True, 'stores': len(stores), 'days': n_days})
            return

        if p.path == '/api/shoppertrak-config':
            try:
                payload = self.read_body()
                cfg = _load_local_config()
                if payload.get('clear'):
                    cfg.pop('shoppertrak', None)
                else:
                    u = str(payload.get('username', '')).strip()
                    pw = str(payload.get('password', '')).strip()
                    if not u or not pw:
                        self.send_json(400, {'error': '帳號與密碼都要填'})
                        return
                    cfg['shoppertrak'] = {'username': u, 'password': pw}
                _save_local_config(cfg)
            except Exception as e:
                self.send_json(400, {'error': f'儲存失敗: {e}'})
                return
            self.send_json(200, {'ok': True})
            return

        self.send_json(404, {'error': 'Not found'})


def main():
    port = int(os.environ.get('PORT', '8782'))
    server = ThreadingHTTPServer(('127.0.0.1', port), Handler)
    print(f'北一區週報產生器：http://127.0.0.1:{port}', flush=True)
    print('按 Ctrl+C 停止', flush=True)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        print('已停止。')


if __name__ == '__main__':
    main()
