"""TAIFEX 個股期貨標的清單 — 用來在自結速報標記「有股期」的個股。

有股期 = 可做空/加槓桿, 較好操作, 值得在報表標出來。
來源: 期交所開放資料 https://openapi.taifex.com.tw/v1/SSFLists 優先;
抓不到才試官網 https://www.taifex.com.tw/cht/2/stockLists (同「開低走高掃描」scan.py)。
2026-12-25 起官網掛 Cloudflare 驗證, 程式抓一律 403, 所以改開放資料優先 (當天比對兩邊清單一致)。
抓不到就回空 set (不標記, 不影響主流程)。
"""
import json
import re
import urllib.request
from typing import Optional

_API = 'https://openapi.taifex.com.tw/v1/SSFLists'
_URL = 'https://www.taifex.com.tw/cht/2/stockLists'
_MIN = 150          # 少於這麼多檔 → 當成錯誤頁/改版, 換下一個來源
_CACHE: Optional[set] = None


def _from_api() -> set:
    req = urllib.request.Request(_API, headers={'User-Agent': 'Mozilla/5.0', 'Accept': 'application/json'})
    with urllib.request.urlopen(req, timeout=30) as r:
        data = json.loads(r.read().decode('utf-8-sig'))
    codes = set()
    for x in data if isinstance(data, list) else []:
        if not isinstance(x, dict):
            continue
        code = str(x.get('StockCode') or '').strip()
        if re.fullmatch(r'[0-9A-Z]{2,3}F', str(x.get('Contract') or '').strip()) and re.fullmatch(r'\d{4,6}', code):
            codes.add(code)
    return codes


def _from_page() -> set:
    req = urllib.request.Request(_URL, headers={'User-Agent': 'Mozilla/5.0'})
    with urllib.request.urlopen(req, timeout=30) as r:
        html = r.read().decode('utf-8', 'replace')
    codes = set()
    for tr in re.findall(r'<tr[\s>].*?</tr>', html, re.S):
        cells = re.findall(r'<t[dh][^>]*>(.*?)</t[dh]>', tr, re.S)
        cells = [re.sub(r'<[^>]+>', '', c).replace('\r', '').replace('\t', '')
                 .replace('\n', '').strip() for c in cells]
        if len(cells) < 11:
            continue
        fut_code, code, is_fut = cells[0], cells[2], cells[4]
        if (re.fullmatch(r'[0-9A-Z]{2,3}', fut_code)
                and re.fullmatch(r'\d{4,6}', code) and is_fut):
            codes.add(code)
    return codes


def fetch_stock_futures_set(force: bool = False) -> set:
    """回傳「有個股期貨」的股票/ETF 代號 set。per-run cache; 兩個來源都失敗回空 set。"""
    global _CACHE
    if _CACHE is not None and not force:
        return _CACHE
    codes = set()
    for name, fn in (('開放資料', _from_api), ('官網', _from_page)):
        try:
            got = fn()
        except Exception as e:
            print(f'  [股期清單] {name}抓取失敗: {e}')
            continue
        if len(got) >= _MIN:
            codes = got
            break
        print(f'  [股期清單] {name}只抓到 {len(got)} 檔, 不用')
    if not codes:
        print('  [股期清單] 都抓不到 (不標記)')
    _CACHE = codes
    return codes


if __name__ == '__main__':
    import sys
    sys.stdout.reconfigure(encoding='utf-8')
    s = fetch_stock_futures_set()
    print(f'TAIFEX 有股期的標的: {len(s)} 檔')
    for c in ['3042', '4904', '2330', '8222', '1718', '2434', '9999']:
        print(f'  {c}: {"有股期 ✔" if c in s else "無"}')
