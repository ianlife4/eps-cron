# -*- coding: utf-8 -*-
"""法說/財報 中午提醒（加料版）— @Ianke_eps_daily_bot
- 事件: aurora research-map/events.json (外資研究地圖每日 19:30 更新)
- 財報過沒過: TWSE/TPEX OpenAPI 季度損益表 — 已申報本季 = ✅, 未申報 = 🔴 置頂
  (OpenAPI 抓失敗 → 該公司標 🟡「財報狀態查不到」, 不能當成未公布)
- 每檔附: 覆蓋外資、上次報告 + 判讀（已反應/尚無反應→可能補報告）
- 「明日」= 下一個交易日 (週五預告下週一)
- 今天+下一個交易日都沒場次 → 靜默不推 (場次資料斷更時改推一則 [警報])
- 2026-12-12 排版統一: 改 HTML (粗體小標), 動態文字一律 html.escape;
  第一行一句結論、空一行、一場一行、燈號只用 🔴 🟡 ✅
"""
import json, os, re, sys, time, urllib.request, urllib.parse, urllib.error, datetime
from html import escape

EVENTS_URL = "https://raw.githubusercontent.com/ianlife4/aurora/main/research-map/events.json"
RETRY_COUNT = 3
RETRY_BASE_SLEEP = 3  # seconds; 3, 6

SHORT = {"Morgan Stanley": "MS", "Goldman Sachs": "GS", "J.P. Morgan": "JPM",
         "Citi": "Citi", "UBS": "UBS", "Daiwa": "Daiwa", "Nomura": "NMR",
         "BofA": "BofA", "Macquarie": "MQ", "CLSA": "CLSA", "HSBC": "HSBC",
         "Aletheia": "Aletheia", "Bernstein": "Bern", "Jefferies": "Jef",
         "DBS": "DBS", "廣發證券": "GF"}
WD = ["一", "二", "三", "四", "五", "六", "日"]
RED_HEAD = "🔴 財報未公布：當天出數字，重點盯"
UNK_HEAD = "🟡 財報狀態查不到：請自行確認"
GRN_HEAD = "✅ 財報已出：法說談展望"
LAMP = {True: "✅", False: "🔴", None: "🟡"}
MAX_NEXT = 8   # 下一個交易日最多列幾場
MAX_TODAY = 15 # 今天每段最多列幾場，其餘寫「另 N 場」
STALE_TODO = "開電腦檢查 Desktop\\外資報告分析\\update.log，或手動跑 daily_update.bat"
STALE_CAUSE = "本機 19:30 更新排程斷了"


def h(v):
    """動態文字 → HTML escape (公司名、地點、外資名稱、時間戳…; 含 < > & 時 TG 才不會回 400)"""
    return escape("" if v is None else str(v))

def fetch_json(url):
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    return json.load(urllib.request.urlopen(req, timeout=60))

# ---------- 財報申報名單 (一般業+金融各業別, 上市+上櫃) ----------
def filed_map():
    """回傳 (code -> (年度, 季別) 已申報的最新季, 抓取失敗的來源清單)
    失敗 = 一般業(ci)表連線/解析例外或 0 筆 (ci 上市/上櫃各上千家, 0 筆一定是異常)。
    金融業別小表 (basi/bd/fh/ins/mim) 失敗只印 warn、不算失敗: 它們平常就會偶發 522 或只回空白佔位列
    (12/04 實測 TPEx fh 522), 算進去會讓整份提醒的「未公布」全變成「查不到」。"""
    out = {}
    failed = []
    suffixes = ["ci", "basi", "bd", "fh", "ins", "mim"]
    for sfx in suffixes:
        for base, ck, yk, sk in [
            (f"https://openapi.twse.com.tw/v1/opendata/t187ap06_L_{sfx}", "公司代號", "年度", "季別"),
            (f"https://www.tpex.org.tw/openapi/v1/mopsfin_t187ap06_O_{sfx}", "SecuritiesCompanyCode", "Year", "Season"),
        ]:
            name = base.split('/')[-1]
            try:
                n = 0
                for r in fetch_json(base):
                    c = str(r.get(ck) or "").strip()
                    try:
                        yq = (int(r.get(yk)), int(r.get(sk)))
                    except (TypeError, ValueError):
                        continue
                    n += 1
                    if c and yq > out.get(c, (0, 0)):
                        out[c] = yq
                if sfx == "ci" and n == 0:
                    raise ValueError("一般業表 0 筆")
            except Exception as ex:
                if sfx == "ci":
                    failed.append(name)
                print(f"warn: {name} {ex}", file=sys.stderr)
    return out, failed

def need_quarter(d):
    """這場法說對應要看的財報季 (ROC年, 季)"""
    y, m = d.year - 1911, d.month
    if m <= 3:  return (y - 1, 4)   # 1-3月 → 去年年報
    if m <= 6:  return (y, 1)
    if m <= 9:  return (y, 2)
    return (y, 3)

def next_trading_day(d):
    """下一個交易日 (週五 → 下週一)。
    repo 內沒有台股交易日曆 helper 也沒有休市日清單 → 目前只跳過週六、週日;
    國定假日/颱風假不會跳過 (連假前一天會預告假日當天, 通常沒場次 → 不顯示「明日」段)。"""
    n = d + datetime.timedelta(days=1)
    while n.weekday() >= 5:
        n += datetime.timedelta(days=1)
    return n

def _plain(text):
    """HTML → 純文字 (TG 回 can't parse entities 時的退路)"""
    import html as _html
    return _html.unescape(re.sub(r"<[^>]+>", "", text))

def send(text, html_mode=True):
    """推 TG (HTML; 呼叫端負責 escape 動態文字)。網路錯誤 / 5xx / 429 最多試 3 次;
    其他 4xx (chat 不存在、token 錯、HTML 解析錯…) 重試沒用 → 印 TG description 後直接 raise (同 src/notify._post 規則)。
    HTTPError 是 URLError 的子類, 一定要先攔。"""
    token = os.environ["TG_BOT_TOKEN"]
    chat = os.environ["TG_CHAT_ID"]
    fields = {"chat_id": chat, "text": text, "disable_web_page_preview": "true"}
    if html_mode:
        fields["parse_mode"] = "HTML"
    payload = urllib.parse.urlencode(fields).encode()
    for attempt in range(1, RETRY_COUNT + 1):
        retry_after = 0
        try:
            r = urllib.request.urlopen(
                urllib.request.Request(f"https://api.telegram.org/bot{token}/sendMessage", data=payload), timeout=30)
            resp = json.load(r)
            print("sent:", resp.get("ok"), "msg_id:", resp.get("result", {}).get("message_id"))
            return resp
        except urllib.error.HTTPError as e:
            try:
                body = json.loads(e.read().decode("utf-8", errors="replace"))
                desc = body.get("description") or e.reason
                retry_after = int((body.get("parameters") or {}).get("retry_after") or 0)
            except Exception:
                desc = e.reason
            if 400 <= e.code < 500 and e.code != 429:
                print(f"TG HTTP {e.code} (不重試): {desc}", file=sys.stderr)
                if html_mode and e.code == 400 and "parse" in str(desc).lower():
                    print("HTML 解析失敗 → 改送純文字一次", file=sys.stderr)
                    return send(_plain(text), html_mode=False)
                raise
            last_err, err_s = e, f"HTTP {e.code}: {desc}"
        except (urllib.error.URLError, ConnectionResetError, TimeoutError) as e:
            last_err, err_s = e, f"{type(e).__name__}: {str(e)[:80]}"
        if attempt < RETRY_COUNT:
            sleep = max(RETRY_BASE_SLEEP * attempt, min(retry_after, 60))
            print(f"TG attempt {attempt}/{RETRY_COUNT} failed: {err_s} — retry in {sleep}s", file=sys.stderr)
            time.sleep(sleep)
        else:
            print(f"TG all {RETRY_COUNT} attempts failed: {err_s}", file=sys.stderr)
            raise last_err

def fmt_ts(raw):
    """'2026-12-10T19:40:00' / '2026-12-11 19:36' → '12/10 19:40'; 認不得就原樣"""
    s = str(raw or "")
    m = re.match(r"(\d{4})-(\d{2})-(\d{2})(?:[T ](\d{2}:\d{2}))?", s)
    if not m:
        return s
    return f"{int(m.group(2))}/{int(m.group(3))}" + (f" {m.group(4)}" if m.group(4) else "")

# ── 看門狗:資料超過 2 天沒更新 → 告警(獨立於本機,斷更一定有人喊) ──
def stale_warning(data, today):
    """回一句話 (純文字, 未 escape) 說資料多舊; 正常回 None。"""
    raw = data.get("generated")
    gen = (raw or "")[:10]
    try:
        age = (today - datetime.date.fromisoformat(gen)).days
    except ValueError:
        return f"場次資料時間戳異常（{raw!r}）"
    if age >= 2:
        return f"場次資料已 {age} 天沒更新（最後 {fmt_ts(raw)}）"
    return None

def stale_alert(warn):
    """今天+下一個交易日都沒場次、但資料斷更 → 單獨推的警報 (統一警報格式)"""
    return "\n".join([
        f"<b>[警報] 法說提醒：{h(warn)}</b>",
        "",
        f"要做什麼：{h(STALE_TODO)}",
        f"可能原因：{h(STALE_CAUSE)}",
        "影響：法說提醒可能漏掉場次",
    ])

def events_on(evs, d):
    return sorted([e for e in evs if e.get("date") == d.isoformat()], key=lambda e: e.get("time") or "99")

def loc_tag(e):
    """線上 → 「線上」; 地址 → 「台北市內湖區」(縣市+區, 沒寫區就只留縣市);
    其他 (券商總公司、飯店…) → 第一段 (遇 | - ( 切開) 的前 10 字"""
    loc = (e.get("loc") or "").strip()
    low = loc.lower()
    if any(k in low for k in ("線上", "webex", "teams", "zoom", "電話", "視訊")):
        return "線上"
    m = re.match(r"(\S{2}市)(\S{1,3}?區)?", loc) or re.match(r"(\S{2}縣)(\S{1,3}?[鄉鎮市])?", loc)
    if m:
        return m.group(1) + (m.group(2) or "")
    return re.split(r"\s*[|｜(（\-－]\s*", loc)[0][:10]

def brokers(e):
    return "、".join(SHORT.get(b, b) for b in (e.get("reactors") or [])[:5])

def md(iso):
    return f"{int(iso[5:7])}/{int(iso[8:10])}" if iso else "?"

def event_line(e, filed_flag, compact=False):
    """一場一行 (HTML, 已 escape):
    15:00 2330 台積電（線上）：覆蓋 MS、UBS，上次報告 11/20 Citi，尚無反應，這場可能補
    compact (場次多時的 ✅ 段) 只留覆蓋外資 + 可能補報告"""
    t = (e.get("time") or "").strip()
    lt = loc_tag(e)
    s = (f"{h(t)} " if t else "") + f"{h(e['code'])} {h(e['name'])}" + (f"（{h(lt)}）" if lt else "")
    b = brokers(e)
    s += "：" + (f"覆蓋 {h(b)}" if b else "無外資覆蓋")
    if compact:
        return s + ("" if e.get("reacted") else "，可能補報告")
    if e.get("lr_d"):
        s += f"，上次報告 {h(md(e.get('lr_d')))} {h(SHORT.get(e.get('lr_b'), e.get('lr_b') or ''))}".rstrip()
    else:
        s += "，尚無報告"
    if filed_flag:
        s += "，財報已反應" if e.get("reacted") else "，尚無反應，這場可能補"
    return s

def build_message(td, tm, today, nxt, filed, filed_failed, stale_warn=None):
    """組訊息 (HTML)。td/tm = 今天/下一個交易日的場次; filed/filed_failed = filed_map() 結果;
    stale_warn = stale_warning() 的一句話 (純文字)。"""
    def status(e, d):
        """True=已申報 / False=未申報 / None=查不到
        有抓到該公司 → 以申報季判斷 (它所在的表有抓成功);
        沒抓到 + 有來源失敗 → 查不到 (可能就在失敗那張表, 不能當未公布)。"""
        yq = filed.get(e["code"])
        if yq is not None:
            return yq >= need_quarter(d)
        return None if filed_failed else False

    red = [e for e in td if status(e, today) is False]
    unk = [e for e in td if status(e, today) is None]
    grn = [e for e in td if status(e, today) is True]
    tm_st = [(e, status(e, nxt)) for e in tm[:MAX_NEXT]]
    compact_grn = len(td) > 6   # 場次多時 ✅ 段每場只留覆蓋外資
    nxt_label = "明天" if (nxt - today).days == 1 else f"週{WD[nxt.weekday()]}"

    # 第一行: 一句結論
    if td:
        sub = ([f"財報未出 {len(red)}"] if red else []) + ([f"查不到 {len(unk)}"] if unk else [])
        today_s = f"今天 {len(td)} 場" + (f"（{'、'.join(sub)}）" if sub else "（皆已出財報）")
    else:
        today_s = "今天沒有場次"
    head = f"法說提醒 {today.month}/{today.day}（週{WD[today.weekday()]}）：{today_s}"
    if tm:
        head += f"、{nxt_label} {len(tm)} 場"
    lines = [f"<b>{h(head)}</b>", ""]

    notes = []
    if stale_warn:
        notes.append(f"🟡 {h(stale_warn)}，可能是{h(STALE_CAUSE)}")
        notes.append(f"要做什麼：{h(STALE_TODO)}")
    if unk or any(s is None for _, s in tm_st):
        notes.append(f"🟡 證交所/櫃買財報資料有 {len(filed_failed)} 個來源抓不到，標 🟡 的場次請自行確認")
    if notes:
        lines += notes + [""]

    for head_s, evs, filed_flag, compact in ((RED_HEAD, red, False, False),
                                             (UNK_HEAD, unk, False, False),
                                             (GRN_HEAD, grn, True, compact_grn)):
        if not evs:
            continue
        lines.append(f"<b>{head_s}</b>")
        lines += [event_line(e, filed_flag, compact) for e in evs[:MAX_TODAY]]
        if len(evs) > MAX_TODAY:
            lines.append(f"另 {len(evs) - MAX_TODAY} 場")
        lines.append("")

    if tm:
        lines.append(f"<b>{nxt_label} {nxt.month}/{nxt.day} 場次</b>")
        lines += [f"{LAMP[s]} {h(e['code'])} {h(e['name'])}" for e, s in tm_st]
        if len(tm) > MAX_NEXT:
            lines.append(f"另 {len(tm) - MAX_NEXT} 場")
        lines.append("")
    lines.append("<i>🔴 場次 82% 目標價調整當天發；✅ 但尚無反應的場次可等補報告</i>")
    return "\n".join(lines)

# ---------- 主流程 ----------
def main():
    now = datetime.datetime.utcnow() + datetime.timedelta(hours=8)
    today = now.date()
    nxt = next_trading_day(today)

    data = fetch_json(EVENTS_URL)
    evs = data.get("officialEvents", [])
    stale_warn = stale_warning(data, today)

    td = events_on(evs, today)
    tm = events_on(evs, nxt)
    if not td and not tm:
        if stale_warn:
            send(stale_alert(stale_warn))   # 沒場次的日子也要讓斷更浮出來
        else:
            print("no events today/next trading day, skip")
        return

    filed, filed_failed = filed_map()
    print(f"filed companies: {len(filed)}" + (f" (失敗來源: {', '.join(filed_failed)})" if filed_failed else ""))

    text = build_message(td, tm, today, nxt, filed, filed_failed, stale_warn)
    print(text)
    send(text)

if __name__ == "__main__":
    main()
