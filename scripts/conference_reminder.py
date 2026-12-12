# -*- coding: utf-8 -*-
"""法說/財報 中午提醒（加料版）— @Ianke_eps_daily_bot
- 事件: aurora research-map/events.json (外資研究地圖每日 19:30 更新)
- 財報過沒過: TWSE/TPEX OpenAPI 季度損益表 — 已申報本季 = ✅, 未申報 = 🔴 置頂
  (OpenAPI 抓失敗 → 該公司標 ❔「財報狀態查不到」, 不能當成未公布)
- 每檔附: 覆蓋外資 ｜上次報告 + 判讀（已反應/尚無反應→可能補報告）
- 「明日」= 下一個交易日 (週五預告下週一)
- 今天+下一個交易日都沒場次 → 靜默不推
"""
import json, os, sys, time, urllib.request, urllib.parse, urllib.error, datetime

EVENTS_URL = "https://raw.githubusercontent.com/ianlife4/aurora/main/research-map/events.json"
RETRY_COUNT = 3
RETRY_BASE_SLEEP = 3  # seconds; 3, 6

SHORT = {"Morgan Stanley": "MS", "Goldman Sachs": "GS", "J.P. Morgan": "JPM",
         "Citi": "Citi", "UBS": "UBS", "Daiwa": "Daiwa", "Nomura": "NMR",
         "BofA": "BofA", "Macquarie": "MQ", "CLSA": "CLSA", "HSBC": "HSBC",
         "Aletheia": "Aletheia", "Bernstein": "Bern", "Jefferies": "Jef",
         "DBS": "DBS", "廣發證券": "GF"}
WD = ["一", "二", "三", "四", "五", "六", "日"]
RED_HEAD = "🔴 財報未公布 — 當天出數字，重點盯"
UNK_HEAD = "❔ 財報狀態查不到 — 自行確認是否已出財報"
GRN_HEAD = "✅ 財報已出 — 法說為展望說明"
ALL_FILED_NOTE = "（今日場次皆已出財報）"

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
    國定假日/颱風假不會跳過 (連假前一天會預告假日當天, 通常沒場次 → 不顯示「明日」列)。"""
    n = d + datetime.timedelta(days=1)
    while n.weekday() >= 5:
        n += datetime.timedelta(days=1)
    return n

def send(text):
    """推 TG (純文字)。網路錯誤 / 5xx / 429 最多試 3 次;
    其他 4xx (chat 不存在、token 錯…) 重試沒用 → 印 TG description 後直接 raise (同 src/notify._post 規則)。
    HTTPError 是 URLError 的子類, 一定要先攔。"""
    token = os.environ["TG_BOT_TOKEN"]
    chat = os.environ["TG_CHAT_ID"]
    payload = urllib.parse.urlencode({"chat_id": chat, "text": text}).encode()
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

# ── 看門狗:資料超過 2 天沒更新 → 告警(獨立於本機,斷更一定有人喊) ──
def stale_warning(data, today):
    gen = (data.get("generated") or "")[:10]
    try:
        age = (today - datetime.date.fromisoformat(gen)).days
        if age >= 2:
            return (f"⚠ 場次資料已 {age} 天未更新（最後 {data.get('generated')}）\n"
                    f"本機 19:30 排程可能斷了：開電腦檢查 Desktop\\外資報告分析\\update.log，"
                    f"或手動跑 daily_update.bat")
    except ValueError:
        return f"⚠ 場次資料時間戳異常: {data.get('generated')!r}"
    return None

def events_on(evs, d):
    return sorted([e for e in evs if e.get("date") == d.isoformat()], key=lambda e: e.get("time") or "99")

def loc_tag(e):
    loc = (e.get("loc") or "").strip()
    online = any(k in loc for k in ("線上", "Webex", "WEBEX", "webex", "Teams", "TEAMS", "電話", "視訊"))
    return "線上" if online else (loc[:10] if loc else "")

def brokers(e):
    return "·".join(SHORT.get(b, b) for b in (e.get("reactors") or [])[:5])

def md(iso):
    return f"{int(iso[5:7])}/{int(iso[8:10])}" if iso else "?"

def line1(e, mark=""):
    t = (e.get("time") or "").strip()
    lt = loc_tag(e)
    return (f"{t} " if t else "") + f"{e['code']} {e['name']}" + (f"（{lt}）" if lt else "") + mark

def line2(e, filed_flag):
    lr = f"上次報告 {md(e.get('lr_d'))} {SHORT.get(e.get('lr_b'), e.get('lr_b') or '')}" if e.get("lr_d") else "尚無報告"
    if filed_flag:
        verdict = "（財報已反應）" if e.get("reacted") else "（尚無反應→這場可能補）"
    else:
        verdict = ""
    return f"　　{brokers(e) or '—'} ｜{lr}{verdict}"

def build_message(td, tm, today, nxt, filed, filed_failed, stale_warn=None):
    """組訊息。td/tm = 今天/下一個交易日的場次; filed/filed_failed = filed_map() 結果。"""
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
    tm_st = [(e, status(e, nxt)) for e in tm[:8]]
    compact_grn = len(td) > 6   # 場次多時 ✅組縮一行

    lines = [f"📅 法說提醒 {today.month}/{today.day}（週{WD[today.weekday()]}）"]
    if stale_warn:
        lines.append(stale_warn)
    if unk or any(s is None for _, s in tm_st):
        lines.append(f"⚠ 財報狀態查不到：TWSE/TPEx 財報資料 {len(filed_failed)} 個來源抓取失敗，❔ 場次請自行確認")
    lines.append("")
    if red:
        lines.append(RED_HEAD)
        for e in red:
            lines.append(line1(e))
            lines.append(line2(e, False))
    if unk:
        if red: lines.append("")
        lines.append(UNK_HEAD)
        for e in unk:
            lines.append(line1(e))
            lines.append(line2(e, False))
    if grn:
        if red or unk: lines.append("")
        lines.append(GRN_HEAD)
        for e in grn:
            if compact_grn:
                lines.append(line1(e) + f" ─ {brokers(e) or '—'}" + ("" if e.get("reacted") else "｜可能補報告"))
            else:
                lines.append(line1(e))
                lines.append(line2(e, True))
    if td and not red and not unk:
        # 依內容找位置 (插在 ✅ 標題前), 不用固定 index — 前面多了 stale_warn / 查不到警告列時才不會錯位
        lines.insert(lines.index(GRN_HEAD), ALL_FILED_NOTE)
    if not td:
        lines.append("今天沒有場次")
    if tm:
        lines.append("──")
        tags = [{True: "✅", False: "🔴", None: "❔"}[s] + f"{e['code']} {e['name']}" for e, s in tm_st]
        label = "明日" if (nxt - today).days == 1 else f"週{WD[nxt.weekday()]}"
        lines.append(f"{label} {nxt.month}/{nxt.day}：" + "、".join(tags) + ("…" if len(tm) > 8 else ""))
    lines.append("")
    lines.append("💡 🔴場次 82% 目標價調整當天發；✅但尚無反應的場次可等補報告")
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
            send(stale_warn)   # 沒場次的日子也要讓斷更浮出來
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
