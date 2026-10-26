"""ShopperTrak 來客數抓取 — Playwright 無頭登入 + REST API。

ShopperTrak 無公開 API key，登入為 SSO（帳密 → sessionStorage 取 token）。
本模組用 Playwright 開無頭 Chromium 自動登入，取出 authToken/tenantId 後直接打 REST API。
任何一步失敗都丟 ShopperTrakError，由主程式 try/except 略過來客數、其餘照常產生。
"""
import subprocess
import sys
from datetime import date

ORG_ID    = 5536
API_BASE  = "https://rdc-api.shoppertrak.com"
LOGIN_URL = "https://analytics.shoppertrak.com/"

# 門市代碼 → ShopperTrak siteId（僅有計數器門市；無計數器門市不在此）
SITE_IDS = {
    '004': 82751,     # 士林
    '005': 80028316,  # 微風
    '024': 10094800,  # 美麗華
    '046': 80009128,  # 阿波羅
    '054': 80031194,  # 大葉高島屋
}

_ACCOUNT_KEYWORDS = ('email', 'user', 'account', 'login', '帳號')
_SUBMIT_KEYWORDS  = ('login', 'sign in', 'signin', 'next', 'continue',
                     'submit', '下一步', '繼續', '登入', '送出')

# token 程式內快取
_token = {"authToken": None, "tenantId": None}


class ShopperTrakError(Exception):
    pass


def _read_token(page):
    return page.evaluate(
        "() => ({a: sessionStorage.getItem('authToken'),"
        " t: sessionStorage.getItem('tenantId')})")


def _find_account_field(page):
    """掃所有 input，挑帳號欄（type 合適 + name/id/placeholder 等含關鍵字）。"""
    inputs = page.query_selector_all("input")
    fallback = None
    for el in inputs:
        try:
            if not el.is_visible():
                continue
            typ = (el.get_attribute("type") or "text").lower()
            if typ not in ("text", "email", "tel", "search"):
                continue
            attrs = " ".join(filter(None, [
                el.get_attribute("name"), el.get_attribute("id"),
                el.get_attribute("placeholder"), el.get_attribute("autocomplete"),
                el.get_attribute("aria-label")])).lower()
            if any(k in attrs for k in _ACCOUNT_KEYWORDS):
                return el
            if fallback is None:
                fallback = el
        except Exception:
            continue
    return fallback


def _password_field(page):
    return page.query_selector(
        "input[type=password]:not([disabled]):not([readonly])")


def _submit(page, field):
    """送出：先按 Enter，失敗再點含關鍵字的按鈕。"""
    try:
        field.press("Enter")
        return
    except Exception:
        pass
    for btn in page.query_selector_all("button, input[type=submit], a"):
        try:
            txt = ((btn.inner_text() or "") + " " +
                   (btn.get_attribute("value") or "")).strip().lower()
            if txt and any(k in txt for k in _SUBMIT_KEYWORDS):
                btn.click()
                return
        except Exception:
            continue


def _launch_chromium(p, log):
    """開 chromium；若瀏覽器執行檔不存在（Playwright 更新後常見），自動下載後重試一次。"""
    try:
        return p.chromium.launch(headless=True)
    except Exception as e:
        if "Executable doesn't exist" not in str(e):
            raise
        log("瀏覽器執行檔不存在，自動下載中（首次約需 1-2 分鐘）...")
        r = subprocess.run([sys.executable, "-m", "playwright", "install", "chromium"],
                           capture_output=True, text=True)
        if r.returncode != 0:
            raise ShopperTrakError(
                "Playwright 瀏覽器自動下載失敗，請手動執行："
                f"python3 -m playwright install chromium\n{r.stderr.strip()[-500:]}")
        log("瀏覽器下載完成，繼續查詢")
        return p.chromium.launch(headless=True)


def _login(username, password, log):
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        raise ShopperTrakError(
            "未安裝 Playwright，請執行："
            "pip3 install playwright && python3 -m playwright install chromium")

    with sync_playwright() as p:
        browser = _launch_chromium(p, log)
        try:
            page = browser.new_page()
            page.goto(LOGIN_URL, wait_until="domcontentloaded", timeout=60000)
            page.wait_for_timeout(2000)

            # 已登入就直接用
            tok = _read_token(page)
            if tok.get("a") and tok.get("t"):
                return tok["a"], tok["t"]

            # 帳號欄
            acc = _find_account_field(page)
            if not acc:
                raise ShopperTrakError("找不到帳號輸入欄")
            acc.fill(username)

            # 密碼欄（可能兩步式）
            pwd = _password_field(page)
            if not pwd:
                _submit(page, acc)                 # 兩步式：先送帳號
                for _ in range(30):                # 輪詢等密碼欄出現
                    page.wait_for_timeout(1000)
                    pwd = _password_field(page)
                    if pwd:
                        break
            if not pwd:
                raise ShopperTrakError("送出帳號後仍找不到密碼欄")
            pwd.fill(password)
            _submit(page, pwd)

            # 輪詢 token（逾時 60 秒）
            for _ in range(60):
                page.wait_for_timeout(1000)
                tok = _read_token(page)
                if tok.get("a") and tok.get("t"):
                    log("ShopperTrak 登入成功")
                    return tok["a"], tok["t"]
            raise ShopperTrakError("登入逾時，未取得 token（帳密可能錯誤）")
        finally:
            browser.close()


def _ensure_token(username, password, log, force=False):
    if force or not (_token["authToken"] and _token["tenantId"]):
        a, t = _login(username, password, log)
        _token["authToken"], _token["tenantId"] = a, t
    return _token["authToken"], _token["tenantId"]


DNS_HINT = (
    "DNS 解析失敗（macOS 名稱快取卡住，非本工具問題）。請在終端機執行：\n"
    "    sudo dscacheutil -flushcache; sudo killall -HUP mDNSResponder\n"
    "  然後重跑。")


def _is_dns_error(e):
    """區分「名稱解析不出來」與其他網路錯誤（前者重試無用）。"""
    import socket
    if isinstance(getattr(e, "reason", None), socket.gaierror) or isinstance(e, socket.gaierror):
        return True
    return "nodename nor servname" in str(e) or "Name or service not known" in str(e)


def _urlopen_retry(req, ctx, log, tries=2):
    """短暫的網路抖動重試；DNS 解析失敗直接放棄並給明確指示。
    注意：單次逾時 120 秒，tries 別調大，否則多店查詢會拖很久。"""
    import urllib.request, urllib.error, socket, time
    last = None
    for i in range(tries):
        try:
            return urllib.request.urlopen(req, timeout=120, context=ctx)
        except urllib.error.HTTPError:
            raise                       # HTTP 狀態碼交給呼叫端（含 401 換 token）
        except (urllib.error.URLError, socket.timeout, OSError) as e:
            if _is_dns_error(e):
                raise ShopperTrakError(DNS_HINT) from e
            last = e
            if i < tries - 1:
                log(f"  連線失敗（{e}），{2 * (i + 1)} 秒後重試 {i + 2}/{tries}")
                time.sleep(2 * (i + 1))
    raise last


def _query_daily(start: date, end: date, auth, tenant, log):
    """打 REST API 取全組織各店每日 traffic，回傳 {siteId: {date: traffic}}。
    2026-10 起單店端點 /sites/{siteId} 後端查營業時間一律 401，改用網站自己用的 /sites/by-tag。"""
    import urllib.request, urllib.error, json as _json, ssl
    # 公司 VPN(Fortinet) 會做 SSL 檢查插入自簽憑證 → 關閉憑證驗證才連得到
    _ctx = ssl.create_default_context()
    _ctx.check_hostname = False
    _ctx.verify_mode = ssl.CERT_NONE
    url = f"{API_BASE}/api/v1/kpis/organizations/{ORG_ID}/sites/by-tag"
    body = _json.dumps({
        "groupBy": "day",
        "operatingHours": True,
        "org_level": True,
        "reportStartDate": f"{start.isoformat()}T00:00:00.000Z",
        "reportEndDate":   f"{end.isoformat()}T23:59:59.999Z",
        "add_aggregated_data": True,
        "kpi": ["traffic"],
    }).encode("utf-8")
    req = urllib.request.Request(url, data=body, method="POST", headers={
        "Authorization": f"Bearer {auth}", "tenant": tenant,
        "Content-Type": "application/json", "Accept": "application/json"})
    try:
        with _urlopen_retry(req, _ctx, log) as r:
            data = _json.loads(r.read().decode("utf-8"))
    except urllib.error.HTTPError as e:
        # urllib 遇到 401 是直接丟 HTTPError，不會回傳 response，
        # 必須轉成 PermissionError 才會觸發呼叫端的重新登入重試
        if e.code in (401, 419):
            raise PermissionError("token expired") from e
        raise
    rows = (((data.get("result") or [{}])[0]).get("currentPeriod") or {}).get("data") or []
    by_site = {}
    for d in rows:
        if d.get("day") and d.get("site_id"):
            by_site.setdefault(d["site_id"], {})[d["day"]] = int(d.get("traffic") or 0)
    return by_site


def fetch_all(store_codes, start: date, end: date, username, password, log, starts=None):
    """登入並抓多店每日來客數，回傳 {storeCode: {date: traffic}}。失敗丟 ShopperTrakError。
    starts={storeCode: date} 可個別指定起日（只補快取缺的部分），沒給的用 start。"""
    codes = [c for c in store_codes if c in SITE_IDS]
    if not codes:
        return {}
    begin = {c: (starts or {}).get(c, start) for c in codes}
    auth, tenant = _ensure_token(username, password, log)
    out, failed = {}, []
    try:
        try:
            by_site = _query_daily(min(begin.values()), end, auth, tenant, log)
        except PermissionError:
            auth, tenant = _ensure_token(username, password, log, force=True)
            by_site = _query_daily(min(begin.values()), end, auth, tenant, log)
    except ShopperTrakError:
        raise                           # DNS 這類問題直接往上丟
    except Exception as e:
        log(f"  來客數查詢失敗：{e}")
        by_site = None
    for code in codes:
        if by_site is None:
            failed.append(code)
            continue
        lo, hi = begin[code].isoformat(), end.isoformat()
        days = {d: v for d, v in by_site.get(SITE_IDS[code], {}).items() if lo <= d <= hi}
        if days:
            out[code] = days
            log(f"  來客數 {code}: {len(days)} 天")
        else:
            failed.append(code)
            log(f"  來客數 {code}：查無資料")
    if failed:
        log(f"  ⚠️  以下門市無人流資料，報表該欄將留空：{'、'.join(failed)}")
    return out
