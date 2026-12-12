"""
Telegram Bot 通知模組
- send_message: 文字訊息 (HTML)
- send_document: 附 Excel 檔
- send_photo: PNG 圖片
- _post 內建 3 次 retry, 避開 TG 偶發 SSL connection reset (WinError 10054)
  4xx (429 除外) = 請求本身有問題 (HTML 解析錯 / chat 不存在), 重試沒用 → 不重試, 印 TG description 後 raise
"""
import os
import re
import json
import time
import urllib.parse
import urllib.request
import urllib.error
from html import escape
from pathlib import Path

TG_API = 'https://api.telegram.org/bot'
RETRY_COUNT = 3
RETRY_BASE_SLEEP = 3  # seconds; 3, 6, 9


def _build_request(method: str, token: str, data: dict, file_path: str = None,
                   file_field: str = 'document',
                   file_mime: str = 'application/octet-stream'):
    """Construct urllib Request. multipart 當 file_path 不為 None."""
    url = f'{TG_API}{token}/{method}'
    if file_path:
        # multipart/form-data
        boundary = '----eps-cron-boundary-' + os.urandom(8).hex()
        body = b''
        for k, v in data.items():
            body += f'--{boundary}\r\n'.encode()
            body += f'Content-Disposition: form-data; name="{k}"\r\n\r\n'.encode()
            body += f'{v}\r\n'.encode()
        with open(file_path, 'rb') as f:
            file_content = f.read()
        fname = Path(file_path).name
        body += f'--{boundary}\r\n'.encode()
        body += f'Content-Disposition: form-data; name="{file_field}"; filename="{fname}"\r\n'.encode()
        body += f'Content-Type: {file_mime}\r\n\r\n'.encode()
        body += file_content + b'\r\n'
        body += f'--{boundary}--\r\n'.encode()
        return urllib.request.Request(url, data=body, headers={
            'Content-Type': f'multipart/form-data; boundary={boundary}'
        })
    encoded = urllib.parse.urlencode(data).encode()
    return urllib.request.Request(url, data=encoded)


def _post(method: str, token: str, data: dict, file_path: str = None,
          file_field: str = 'document',
          file_mime: str = 'application/octet-stream',
          retries: int = RETRY_COUNT) -> dict:
    """call Telegram API with retry.

    - 處理 TG 偶發 SSL connection reset (WinError 10054 / ConnectionResetError)
    - 5xx / 429 rate limit / 網路錯誤 → 重試 (429 依 TG 給的 retry_after 等)
    - 其他 4xx (400 HTML 解析錯、403 被封鎖…) → 不重試, 印 TG description 後直接 raise
      (HTTPError 是 URLError 的子類, 一定要先攔, 否則 4xx 也會被重試 3 次)
    - 失敗一律 raise (呼叫端自己 try/except); 200 但 ok:false 則回傳 resp 不 raise
    - file_path 不為 None 時用 multipart upload
    """
    last_err = None
    for attempt in range(1, retries + 1):
        retry_after = 0
        try:
            req = _build_request(method, token, data, file_path, file_field, file_mime)
            with urllib.request.urlopen(req, timeout=60) as r:
                resp = json.loads(r.read())
            # TG 200 OK 但 ok:false (例如檔太大 / chat 不存在) → 不重試
            if not resp.get('ok'):
                print(f'  [TG] {method} returned ok=false: {resp.get("description")}')
            return resp
        except urllib.error.HTTPError as e:
            desc, retry_after = _tg_error_info(e)
            if 400 <= e.code < 500 and e.code != 429:
                print(f'  [TG] {method} HTTP {e.code} (不重試): {desc}')
                raise
            last_err = e
            err_s = f'HTTP {e.code}: {desc}'
        except (urllib.error.URLError, ConnectionResetError, TimeoutError) as e:
            last_err = e
            err_s = f'{type(e).__name__}: {str(e)[:80]}'
        if attempt < retries:
            sleep = max(RETRY_BASE_SLEEP * attempt, min(retry_after, 60))
            print(f'  [TG] {method} attempt {attempt}/{retries} failed: '
                  f'{err_s} — retry in {sleep}s')
            time.sleep(sleep)
        else:
            print(f'  [TG] {method} all {retries} attempts failed: {err_s}')
            raise last_err


def _tg_error_info(e: 'urllib.error.HTTPError') -> tuple:
    """從 TG 錯誤回應 body 取 (description, retry_after 秒)。body 讀不到/不是 JSON 時退回 HTTP reason。"""
    try:
        body = json.loads(e.read().decode('utf-8', errors='replace'))
        desc = body.get('description') or e.reason
        retry_after = int((body.get('parameters') or {}).get('retry_after') or 0)
        return str(desc)[:300], retry_after
    except Exception:
        return str(e.reason)[:300], 0


def _silent(data: dict, silent: bool) -> dict:
    if silent:
        data['disable_notification'] = 'true'
    return data


def send_message(token: str, chat_id: str, text: str, parse_mode: str = 'HTML',
                 silent: bool = False) -> dict:
    """送純文字。HTML 比 Markdown 在多 emoji 場景穩定。parse_mode=None → 純文字。
    silent=True → disable_notification (夜間靜音, 呼叫端用 quiet_now_tw() 決定)。"""
    data = {
        'chat_id': chat_id,
        'text': text,
        'disable_web_page_preview': 'true',
    }
    if parse_mode:
        data['parse_mode'] = parse_mode
    return _post('sendMessage', token, _silent(data, silent))


def send_document(token: str, chat_id: str, file_path: str, caption: str = '',
                  silent: bool = False) -> dict:
    """送檔案附件 (Excel / 太大的合併圖)."""
    return _post('sendDocument', token, _silent({
        'chat_id': chat_id,
        'caption': caption,
        'parse_mode': 'HTML',
    }, silent), file_path=file_path, file_field='document',
       file_mime='application/octet-stream')


def send_photo(token: str, chat_id: str, photo_path: str, caption: str = '',
               silent: bool = False) -> dict:
    """送 PNG 圖片 (TG 內嵌預覽). caption 上限 1024 chars."""
    if len(caption) > 1024:
        caption = caption[:1020] + '…'
    return _post('sendPhoto', token, _silent({
        'chat_id': chat_id,
        'caption': caption,
        'parse_mode': 'HTML',
    }, silent), file_path=photo_path, file_field='photo', file_mime='image/png')


# ---------------------------------------------------------------- 夜間靜音 / 長訊息分段 / 圖片限制
# 2026-12-12 TG 通知整理第 3 批: EPS 日報 8 則合成 3 則 (文字 / 合併圖 / Excel)。
TG_TEXT_LIMIT = 4000          # TG 上限 4096; 留餘裕給「（續 i/n）」
TG_PHOTO_MAX_SUM = 10000      # sendPhoto: 寬 + 高 不能超過 10000
TG_PHOTO_MAX_RATIO = 20       # sendPhoto: 長寬比不能超過 20
# bot 用 sendPhoto 送的圖，TG 會把長邊壓到約 1280px（社群回報，官方沒寫）。單張表約 1488x1064 壓了還看得清楚；
# 兩張以上接起來（約 1488x2152 起）會被縮到字太小，所以長邊超過 1600 就改用檔案送，手機點開看原尺寸 (12-12 第 3 批)
TG_PHOTO_READABLE_LONG = 1600
TG_PHOTO_MAX_BYTES = 10 * 1024 * 1024   # sendPhoto: 檔案 10 MB 以內


def quiet_now_tw(now_utc=None) -> bool:
    """台灣時間 (UTC+8) 23:00–07:30 → True (送出時帶 disable_notification)。
    GHA 跑在 UTC, 不能用本機時區; now_utc 給測試用 (naive 視為 UTC)。"""
    from datetime import datetime as _dt, timedelta as _td, timezone as _tz
    now = now_utc or _dt.now(_tz.utc)
    if now.tzinfo is not None:
        now = now.astimezone(_tz.utc).replace(tzinfo=None)
    tw = now + _td(hours=8)
    hm = tw.hour * 60 + tw.minute
    return hm >= 23 * 60 or hm < 7 * 60 + 30


def _tg_len(s: str) -> int:
    """TG 用 UTF-16 code unit 算長度 (emoji 算 2)。用原始 HTML 量, 一定 ≥ TG 實際算的長度。"""
    return len(s.encode('utf-16-le')) // 2


def _cut_line(line: str, limit: int) -> str:
    """單行就超過上限 (幾乎不會發生): 拿掉 HTML 標籤再截斷, 不切在 &xx; 中間, 確保切完仍是合法 HTML。"""
    s = re.sub(r'<[^>]+>', '', line)
    while _tg_len(s) > limit - 1:
        s = s[:-max(1, (_tg_len(s) - (limit - 1)) // 2)]
    amp = s.rfind('&')
    if amp != -1 and ';' not in s[amp:]:
        s = s[:amp]
    return s + '…'


def split_tg_text(text: str, limit: int = TG_TEXT_LIMIT) -> list:
    """超過 limit 就依行切段 (每行的 HTML 標籤都在同一行內成對, 依行切不會切壞);
    第 2 段起開頭加「（續 i/n）」(跟 tg_route 同格式)。"""
    if _tg_len(text) <= limit:
        return [text]
    chunks, cur = [], []

    def _flush():
        while cur and not cur[-1].strip():
            cur.pop()
        if cur:
            chunks.append('\n'.join(cur))
        cur.clear()

    for line in text.split('\n'):
        if _tg_len(line) > limit:
            line = _cut_line(line, limit)
        if not cur and not line.strip():
            continue                        # 段首不留空行
        if cur and _tg_len('\n'.join(cur + [line])) > limit:
            _flush()
            if not line.strip():
                continue
        cur.append(line)
    _flush()
    n = len(chunks)
    return [c if i == 0 else f'（續 {i + 1}/{n}）\n{c}' for i, c in enumerate(chunks)]


def html_to_plain(text: str) -> str:
    """HTML 訊息 → 純文字 (TG 回 400 拒收 HTML 時改純文字重送用)。"""
    from html import unescape
    return unescape(re.sub(r'<[^>]+>', '', text))


def photo_fits_tg(width: int, height: int, size_bytes: int) -> bool:
    """能不能用 sendPhoto (超過就改 sendDocument)。"""
    if width <= 0 or height <= 0:
        return False
    return (width + height <= TG_PHOTO_MAX_SUM
            and max(width, height) / min(width, height) <= TG_PHOTO_MAX_RATIO
            and max(width, height) <= TG_PHOTO_READABLE_LONG
            and size_bytes <= TG_PHOTO_MAX_BYTES)


# ---------------------------------------------------------------- 訊息排版共用小工具
# 2026-12-12 排版統一 (IAN「排版太亂」): 第一行一句結論、空一行、同類分段 (粗體小標)、一項一行、
# 股票寫「代號 名稱」、不放裝飾 emoji、超過幾筆就「另 N 家」並說完整明細在圖片/Excel。
# 所有資料值 (公司名/標籤/AI 理由/季別…) 一律經 _h() escape, 否則 < > & 讓 TG 回 400。
MAX_HIGHLIGHT = 5        # 高分 / 贏全年 各列幾家
MAX_DAILY_ITEMS = 8      # EPS 摘要: 高分 + 贏全年 + 其他 合計大約列到幾家
MAX_SELF_REPORTED = 10   # 自結速報列幾家
MAX_TM_ALERTS = 12       # 交易方法異動列幾則


def _h(v) -> str:
    return escape('' if v is None else str(v))


def md_date(date_str) -> str:
    """'2026-12-12' / '2026-12-12 (週六)' → '12/12'。不是日期開頭就原樣 (escape 後) 回傳。"""
    m = re.match(r'\s*(\d{4})-(\d{1,2})-(\d{1,2})', str(date_str or ''))
    if m:
        return f'{int(m.group(2))}/{int(m.group(3))}'
    return _h(date_str)


def _is_num(v) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool)


def _num(v, nd: int = 2) -> str:
    return f'{v:.{nd}f}' if _is_num(v) else _h(v)


def _pct(ratio) -> str:
    """0.6 → '+60%'"""
    return f'{ratio * 100:+.0f}%' if _is_num(ratio) else ''


def _score(s) -> str:
    """9 → '+9 分'; None → ''"""
    if not _is_num(s):
        return ''
    s = int(round(s))
    return f'{s:+d} 分' if s else '0 分'


def _stock(r: dict) -> str:
    """'2330 台積電' (代號 名稱, escape 過)"""
    return f'{_h(r.get("stock_id", ""))} {_h(r.get("name") or "")}'.strip()


def _score_key(r: dict):
    return (r.get('score') if _is_num(r.get('score')) else -99,
            r.get('latest_eps') if _is_num(r.get('latest_eps')) else -999)


def _fmt_vs_full_year(r: dict) -> str:
    """累計 EPS 對去年全年 (純文字, 未 escape), 例:
      - '累計達去年全年 125%'
      - '去年全年虧損，本季轉盈'
      - '' (缺資料)
    """
    pf = r.get('prior_year_full')
    ach = r.get('achievement_pct')
    latest = r.get('latest_eps')
    if pf is None or (_is_num(pf) and pf == 0):
        return ''
    if ach == 'prior_loss' or (_is_num(pf) and pf < 0):
        return '去年全年虧損' + ('，本季轉盈' if _is_num(latest) and latest > 0 else '')
    if _is_num(ach):
        return f'累計達去年全年 {ach * 100:.0f}%'
    return ''


def _fmt_reasons(reasons, max_items: int = 2) -> str:
    """規則版 reasons 是 list[str], AI 版是 str. 統一輸出 '、' 連接 (純文字, 未 escape).

    舊版 `'、'.join((reasons or [])[:2])` 對 str 會切前 2 字 → bug.
    對齊 report.py._format_reasons.
    """
    if not reasons:
        return ''
    if isinstance(reasons, str):
        return reasons
    if isinstance(reasons, list):
        return '、'.join(str(x) for x in reasons[:max_items])
    return str(reasons)


def _quarter_scope(q: str, prior_year: str) -> str:
    """'2026Q1' → '一季就賺贏 2025 全年'; '2026Q3' → '前 3 季累計已贏 2025 全年'"""
    m = re.match(r'\d{4}Q([1-4])', str(q or ''))
    n = int(m.group(1)) if m else 0
    if n == 1:
        return f'一季就賺贏 {prior_year} 全年'
    if n > 1:
        return f'前 {n} 季累計已贏 {prior_year} 全年'
    return f'今年累計已贏 {prior_year} 全年'


def format_daily_summary(date_str: str, new_releases: list, top_winners: list,
                         monthly_rev_highlights: list = None) -> str:
    """EPS 日報文字摘要 (HTML)。

    第一行結論「EPS 日報 12/12：新季報 N 家、高分 N 家、贏全年 N 家」→ 空行 →
    高分 (評分 8 以上) / 贏全年 / 其他新季報 各一段, 每段最多幾家, 其餘「另 N 家」, 完整明細在圖片與 Excel。
    new_releases 請傳「全部」今日新季報 (家數才會對); 列幾家由這裡控制。
    """
    new_releases = list(new_releases or [])
    d = md_date(date_str)
    if not new_releases:
        return f'<b>EPS 日報 {d}：無新季報</b>'

    b = _daily_blocks(new_releases, top_winners, monthly_rev_highlights)
    lines = [f'<b>EPS 日報 {d}：{"、".join(b["parts"])}</b>', '']
    lines += b['hi'] + b['won'] + b['rev'] + b['others']
    if b['compact']:
        return '\n'.join(lines)
    lines.append('<i>完整明細看下方圖片與 Excel</i>')
    return '\n'.join(lines)


def _daily_blocks(new_releases: list, top_winners: list,
                  monthly_rev_highlights: list = None) -> dict:
    """format_daily_summary 與合併日報 format_eps_daily 共用: 各段的行 (不含第一行結論)。
    回傳 dict:
      parts   第一行重點 ['新季報 N 家', '高分 N 家', '今日贏全年 N 家']
      hi / won / rev / others   各段的行 (段尾已含空行; compact 時 others 只有一行說明)
      won_head / won_items      贏全年段的小標 / 名單行 (合併日報換小標用)
      won_list  今日新季報中已贏全年的 (achievement_pct ≥ 1)
      compact   others 是否縮成一行
    """
    new_releases = list(new_releases or [])
    top_winners = list(top_winners or [])

    won = [r for r in new_releases
           if _is_num(r.get('achievement_pct')) and r['achievement_pct'] >= 1.0]
    won.sort(key=lambda x: -x['achievement_pct'])

    parts = [f'新季報 {len(new_releases)} 家']
    if top_winners:
        parts.append(f'高分 {len(top_winners)} 家')
    if won:
        parts.append(f'今日贏全年 {len(won)} 家')
    out = {'parts': parts, 'hi': [], 'won': [], 'won_head': '', 'won_items': [],
           'won_list': won, 'rev': [], 'others': [], 'compact': False}

    shown = 0
    if top_winners:
        lines = out['hi']
        tw = sorted(top_winners, key=_score_key, reverse=True)
        lines.append('<b>評分 8 以上（高度超預期）</b>')
        for r in tw[:MAX_HIGHLIGHT]:
            s = f'{_stock(r)} {_score(r.get("score"))}'.rstrip()
            if _is_num(r.get('latest_eps')):
                s += f'，EPS {_num(r["latest_eps"])} 元'
            reasons = _fmt_reasons(r.get('reasons'), max_items=2)
            if reasons:
                s += f'：{_h(reasons)}'
            lines.append(s)
        if len(tw) > MAX_HIGHLIGHT:
            lines.append(f'另 {len(tw) - MAX_HIGHLIGHT} 家')
        shown += min(len(tw), MAX_HIGHLIGHT)
        lines.append('')

    if won:
        q0 = won[0].get('latest_quarter') or ''
        try:
            prior_year = str(int(str(q0)[:4]) - 1)
        except (ValueError, IndexError):
            prior_year = '去年'
        items = out['won_items']
        out['won_head'] = f'<b>{_h(_quarter_scope(q0, prior_year))}（依倍數）</b>'
        for r in won[:MAX_HIGHLIGHT]:
            acc = (r.get('accumulated') or {}).get('value')
            cur = acc if _is_num(acc) else r.get('latest_eps')
            try:
                py_r = str(int(str(r.get('latest_quarter') or '')[:4]) - 1)
            except (ValueError, IndexError):
                py_r = prior_year
            items.append(f'{_stock(r)} {_num(cur)} 元，{_h(py_r)} 全年 '
                         f'{_num(r.get("prior_year_full"))} 元，{r["achievement_pct"]:.2f} 倍')
        if len(won) > MAX_HIGHLIGHT:
            items.append(f'另 {len(won) - MAX_HIGHLIGHT} 家')
        shown += min(len(won), MAX_HIGHLIGHT)
        out['won'] = [out['won_head'], *items, '']

    if monthly_rev_highlights:
        lines = out['rev']
        lines.append('<b>月營收年增 50% 以上</b>')
        for r in monthly_rev_highlights[:MAX_HIGHLIGHT]:
            lines.append(f'{_stock(r)} {_pct((r.get("rev_yoy") or 0) / 100)}')
        if len(monthly_rev_highlights) > MAX_HIGHLIGHT:
            lines.append(f'另 {len(monthly_rev_highlights) - MAX_HIGHLIGHT} 家')
        lines.append('')

    hl_ids = {r.get('stock_id') for r in top_winners} | {r.get('stock_id') for r in won}
    others = sorted([r for r in new_releases if r.get('stock_id') not in hl_ids],
                    key=_score_key, reverse=True)
    if others:
        lines = out['others']
        cap = max(0, MAX_DAILY_ITEMS - shown)
        if cap < min(3, len(others)):   # 只剩 1~2 格就不列零星幾家, 縮成一行 (併入結尾說明)
            lines.append(f'其他新季報 {len(others)} 家，完整明細看下方圖片與 Excel')
            out['compact'] = True
            return out
        lines.append('<b>其他新季報（依評分）</b>' if hl_ids else '<b>新季報（依評分）</b>')
        for r in others[:cap]:
            bits = [f'EPS {_num(r["latest_eps"])} 元'] if _is_num(r.get('latest_eps')) else []
            yoy = _pct((r.get('yoy') or {}).get('pct'))
            if yoy:
                bits.append(f'年增 {yoy}')
            vs = _fmt_vs_full_year(r)
            if vs:
                bits.append(_h(vs))
            sc = _score(r.get('score'))
            if sc:
                bits.append(sc)
            lines.append(f'{_stock(r)} {"，".join(bits)}'.rstrip())
        if len(others) > cap:
            lines.append(f'另 {len(others) - cap} 家')
        lines.append('')
    return out


def format_self_reported_summary(date_str: str, records: list) -> str:
    """自結速報 TG 摘要 (HTML)。注意/處置股月自結 + 自願自結，領先官方財報。

    與官方季報分流: 這裡的 EPS 是「自結月/累計數」, 不是季報 EPS。
    有自結EPS 的排前 (領先訊號最有價值, 依評分), 純營收的殿後; 最多列 MAX_SELF_REPORTED 家。
    資料值 (公司名/類別/AI 理由…) 一律 escape, 避免 < > & 讓 TG HTML 解析失敗。
    """
    summary, body = _self_reported_body(records)
    return '\n'.join([f'<b>自結速報 {md_date(date_str)}：{summary}</b>', ''] + body)


def _self_reported_body(records: list) -> tuple:
    """format_self_reported_summary 與合併日報共用 → (第一行重點, 內容行)。"""
    records = list(records or [])
    srt = sorted(records,
                 key=lambda r: (r.get('score') if _is_num(r.get('score')) else -99,
                                r.get('eps') if _is_num(r.get('eps')) else -999),
                 reverse=True)
    with_eps = [r for r in srt if r.get('eps') is not None]
    rev_only = [r for r in srt if r.get('eps') is None]

    summary = f'{len(records)} 家'
    if with_eps and rev_only:
        summary += f'，其中 {len(with_eps)} 家有自結 EPS'
    lines = []

    def tag(r):
        t = [_h(r.get('source_type') or '')] if r.get('source_type') else []
        if r.get('has_futures'):
            t.append('有股期')
        return f'（{"，".join(t)}）' if t else ''

    budget = MAX_SELF_REPORTED
    any_computed = any_score = False
    if with_eps:
        lines.append('<b>有自結 EPS（依評分）</b>')
        for r in with_eps[:budget]:
            eps = r.get('eps')
            computed = str(r.get('eps_source', '')).endswith('computed')
            any_computed |= computed
            s = f'{_stock(r)}{tag(r)}EPS {_num(eps)} 元' + ('（自算）' if computed else '')
            yoy = _pct(r.get('eps_yoy'))
            if yoy:
                s += f'，年增 {yoy}'
            sc = _score(r.get('score'))
            if sc:
                any_score = True
                s += f'，{sc}'
            reasons = r.get('reasons')
            if isinstance(reasons, str) and reasons:
                s += f'：{_h(reasons)}'
            lines.append(s)
        budget -= min(len(with_eps), budget)
    if rev_only and budget > 0:
        if with_eps:
            lines.append('')
        lines.append('<b>只有自結營收</b>')
        for r in rev_only[:budget]:
            rev = r.get('revenue')
            rev_s = f'營收 {rev:,.0f} 仟元' if _is_num(rev) else '無自結 EPS'
            lines.append(f'{_stock(r)}{tag(r)}{rev_s}')
        budget -= min(len(rev_only), budget)
    hidden = len(records) - (MAX_SELF_REPORTED - budget)
    if hidden > 0:
        lines.append(f'另 {hidden} 家：看下方圖片、Excel「自結速報」分頁')
    notes = ['自結是月或累計數，不是季報']
    if any_score:
        notes.append('評分是 Claude 看月自結的驚喜度（-9 到 +9）')
    if any_computed:
        notes.append('（自算）＝自結淨利除以股數')
    lines.append('')
    lines.append(f'<i>{"；".join(notes)}</i>')
    return summary, lines


# 全額交割事件顏色 (fetch_trading_method.event_color) → 燈號分段; 顏色判斷本身不在這裡改
TM_GROUPS = [
    ('🔴 新列或加重（含分盤、停止買賣）', '新列或加重', {'deep', 'red'}),
    ('🟡 續列或調整', '續列或調整', {'orange', 'yellow'}),
    ('✅ 恢復', '恢復', {'green'}),
    ('🟡 其他變動（待確認）', '其他', None),   # gray / 未知顏色
]


def format_trading_method_summary(date_str: str, tm: dict, color_of=None) -> str:
    """全額交割 / 交易方法異動 TG 摘要 (HTML)。tm = fetch_trading_method.scan_trading_method() 結果。
    color_of = fetch_trading_method.event_color (事件 → deep/red/orange/yellow/green/gray), 依燈號分段。"""
    summary, body = _trading_method_body(tm, color_of)
    return '\n'.join([f'<b>全額交割異動 {md_date(date_str)}：{summary}</b>', ''] + body)


def _trading_method_body(tm: dict, color_of=None) -> tuple:
    """format_trading_method_summary 與合併日報共用 → (第一行重點, 內容行)。"""
    if color_of is None:
        try:
            from fetch_trading_method import event_color as color_of
        except Exception:
            color_of = lambda ev: 'gray'  # noqa: E731
    alerts = tm.get('alerts') or []
    rows = tm.get('official_rows') or []

    groups = []
    for head, short, colors in TM_GROUPS:
        if colors is None:
            known = set().union(*(c for _, _, c in TM_GROUPS if c))
            items = [r for r in alerts if color_of(r.get('event')) not in known]
        else:
            items = [r for r in alerts if color_of(r.get('event')) in colors]
        if items:
            groups.append((head, short, items))

    by_group = '、'.join(f'{short} {len(items)}' for _, short, items in groups)
    summary = f'{len(alerts)} 則' + (f'，{by_group}' if by_group else '')
    lines = []

    shown = 0
    for head, _, items in groups:
        if shown >= MAX_TM_ALERTS:
            break
        lines.append(f'<b>{head}</b>')
        for r in items[:MAX_TM_ALERTS - shown]:
            tags = [_h(r.get('market') or '')] if r.get('market') else []
            if r.get('has_futures'):
                tags.append('有股期')
            s = f'{_stock(r)}' + (f'（{"，".join(tags)}）' if tags else ' ') + _h(r.get('event') or '')
            eff = r.get('effective_date') or ''
            if len(eff) >= 10:
                s += f'，{md_date(eff)} 生效'
            why = '、'.join(str(x) for x in (r.get('reason_tags') or []))
            if why:
                s += f'：{_h(why)}'
            lines.append(s)
            shown += 1
        lines.append('')
    if len(alerts) > shown:
        if lines and lines[-1] == '':
            lines.pop()
        lines.append(f'另 {len(alerts) - shown} 則：看 Excel「交易方法異動」分頁')
        lines.append('')

    if rows:
        def _cnt(mk):
            alt = [r for r in rows if r.get('market') == mk and r.get('altered')]
            return f'{mk} {len(alt)} 家（分盤 {sum(1 for r in alt if r.get("periodic"))}）'
        lines.append(f'目前全額交割：{_cnt("上市")}、{_cnt("上櫃")}')
    lines.append('<i>變更交易方法是財報惡化訊號，公告約領先生效 2 到 4 個交易日；恢復條件看下方圖片</i>')
    return summary, lines


# ---------------------------------------------------------------- 合併日報 (第 3 批: 8 則 → 3 則)
TM_SECTION_MARK = '<b>【全額交割】'   # main.py 用它找「含全額交割段落」的是第幾段 (決定 save_state)


def _strip_blank_edges(lines: list) -> list:
    lines = list(lines)
    while lines and not lines[0].strip():
        lines.pop(0)
    while lines and not lines[-1].strip():
        lines.pop()
    return lines


def format_eps_daily(date_str: str, show_new: bool = False, new_releases: list = None,
                     top_winners: list = None, won_all: list = None, q_label: str = '',
                     self_reported: list = None, trading_method: dict = None,
                     color_of=None, failed: list = None) -> str:
    """EPS 日報合併成一則文字 (HTML)。四段依序: 新季報、贏全年、自結、全額交割; 沒內容的段落不出現。

    show_new      今天要不要出新季報/贏全年段 (原本「有新季報或 force_all」才推的那兩則)
    new_releases  今日新季報 (全部); top_winners = 其中評分 8 以上
    won_all       q_label 這季至今累計 EPS 已贏去年全年的 (原「贏全年」圖的名單)
    failed        傳 list 進來: 某段排版丟例外時記段名 (該段改一行說明, 其他段照出)
    第一行結論「EPS 日報 12/12：新季報 N 家、高分 N 家、今日贏全年 N 家、自結 N 家、全額交割異動 N 則」。
    超過 4096 字由呼叫端用 split_tg_text() 切段。
    """
    d = md_date(date_str)
    new_releases = list(new_releases or [])
    won_all = list(won_all or [])
    self_reported = list(self_reported or [])
    tm_alerts = list((trading_method or {}).get('alerts') or [])
    failed = failed if failed is not None else []
    head_parts, sections = [], []

    def _section(name, build):
        try:
            sections.append(_strip_blank_edges(build()))
        except Exception as e:   # 一段壞掉不拖垮整則; 呼叫端把 failed 記進 tg_failed
            print(f'  [notify] {name}段排版失敗: {e}')
            failed.append(f'{name}段排版')
            # 不能用【{name}】小標: 全額交割段失敗時不可被 main 當成「已送出」(TM_SECTION_MARK)
            sections.append([f'<b>{name}：這段排版失敗，請看下方圖片與 Excel</b>'])

    blocks = None
    if show_new:
        if new_releases:
            try:
                blocks = _daily_blocks(new_releases, top_winners)
                head_parts += blocks['parts']
            except Exception as e:
                print(f'  [notify] 新季報段排版失敗: {e}')
                failed.append('新季報段排版')
                head_parts.append(f'新季報 {len(new_releases)} 家')
        else:
            head_parts.append('無新季報')

        if new_releases:
            def _new():
                if blocks is None:   # _daily_blocks 已失敗並記過 failed, 這裡只放替代行, 不重複記
                    return ['<b>新季報：這段排版失敗，請看下方圖片與 Excel</b>']
                hd = f'{len(new_releases)} 家' + ('，' + blocks['parts'][1]
                                                  if top_winners and len(blocks['parts']) > 1 else '')
                others = blocks['others']
                if blocks['compact']:   # 「完整明細看…」整則結尾會說一次, 這裡不重複
                    others = [others[0].replace('，完整明細看下方圖片與 Excel', '')]
                return [f'<b>【新季報】{hd}</b>'] + blocks['hi'] + blocks['rev'] + others
            _section('新季報', _new)

        today_won = (blocks or {}).get('won_list') or []
        if won_all or today_won:
            def _won():
                try:
                    prior = str(int(str(q_label)[:4]) - 1)
                except (ValueError, IndexError):
                    prior = '去年'
                if won_all:
                    out = [f'<b>【贏全年】{_h(q_label)} 至今 {len(won_all)} 家'
                           f'累計 EPS 已贏 {_h(prior)} 全年</b>']
                else:
                    out = [f'<b>【贏全年】今日 {len(today_won)} 家</b>']
                if today_won:
                    out.append(f'<b>今日新季報裡已贏全年的 {len(today_won)} 家（依倍數）</b>')
                    out += blocks['won_items']
                if won_all:
                    out.append('完整名單看下方圖片'
                               + ('（列前 30 家）' if len(won_all) > 30 else '') + '與 Excel')
                return out
            _section('贏全年', _won)

    if self_reported:
        head_parts.append(f'自結 {len(self_reported)} 家')

        def _sr():
            summary, body = _self_reported_body(self_reported)
            return [f'<b>【自結】{summary}</b>'] + body
        _section('自結', _sr)

    if tm_alerts:
        head_parts.append(f'全額交割異動 {len(tm_alerts)} 則')

        def _tm():
            summary, body = _trading_method_body(trading_method, color_of)
            return [TM_SECTION_MARK + f'{summary}</b>'] + body
        _section('全額交割', _tm)

    lines = [f'<b>EPS 日報 {d}：{"、".join(head_parts) or "無新資料"}</b>']
    for sec in sections:
        if sec:
            lines += [''] + sec
    if sections:
        lines += ['', '<i>完整明細看下方圖片與 Excel</i>']
    return '\n'.join(lines)


if __name__ == '__main__':
    # 自測：發測試訊息
    import sys
    sys.stdout.reconfigure(encoding='utf-8')
    from dotenv import load_dotenv
    load_dotenv(Path(__file__).parent.parent / '.env')
    token = os.environ['TG_BOT_TOKEN']
    chat_id = os.environ['TG_CHAT_ID']

    # 模擬資料
    new = [
        {'stock_id': '5386', 'name': '青雲', 'latest_quarter': '2026Q1', 'latest_eps': 43.05,
         'yoy': {'pct': 32.9}, 'label': '🔥 +9'},
        {'stock_id': '2408', 'name': '南亞科', 'latest_quarter': '2026Q1', 'latest_eps': 8.41,
         'yoy': {'pct': 13.34}, 'label': '🔥 +9'},
    ]
    winners = new
    msg = format_daily_summary('2026-05-06 (週三)', new, winners)
    print('Sending test message...')
    r = send_message(token, chat_id, msg)
    print(json.dumps(r, ensure_ascii=False, indent=2))
