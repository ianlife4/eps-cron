"""
主控：每日 EPS 監控流程
1. 撈全市場股票清單
2. 抓 EPS / 月營收
3. 比對昨日 snapshot 找新公告
4. 計算 YoY / 累計達成率 / 評分
5. 產出 Excel
6. 推 Telegram
"""
import json
import os
import sys
import time
import urllib.error
from datetime import datetime
from pathlib import Path

sys.stdout.reconfigure(encoding='utf-8')

# Set up paths
BASE = Path(__file__).parent.parent
sys.path.insert(0, str(BASE / 'src'))

from dotenv import load_dotenv
load_dotenv(BASE / '.env', override=True)

from fetch_eps import (fetch_stock_list, fetch_quarterly_eps, fetch_batch,
                       save_snapshot, load_snapshot)
from fetch_revenue import fetch_monthly_revenue, fetch_batch_monthly, analyze_revenue
from compare import analyze_one, freshest_quarter_end, quarter_label, build_first_seen_map
from score import score_rule_based
from report import build_report
from notify import (send_message, send_document, send_photo, md_date, format_eps_daily,
                    split_tg_text, html_to_plain, photo_fits_tg, quiet_now_tw, TM_SECTION_MARK)
from render_image import (render_releases_png, render_self_reported_png, render_trading_method_png,
                          merge_pngs_vertical)
from fetch_mops import fetch_mops_supplement

# AI 評分 (可選, 沒 API key 自動 fallback 到規則版)
try:
    from score_ai import score_one as ai_score_one
    import anthropic
    AI_AVAILABLE = True
except ImportError:
    AI_AVAILABLE = False


SNAPSHOT_DIR = BASE / 'data' / 'snapshots'
HISTORICAL_DIR = BASE / 'data' / 'historical'
REPORTS_DIR = BASE / 'reports'


def get_market_classifier(stock_info: list) -> dict:
    """{stock_id: {name, market}} 對照表."""
    out = {}
    for s in stock_info:
        sid = str(s.get('stock_id', '')).strip()
        if not sid: continue
        out[sid] = {
            'name': s.get('stock_name', ''),
            'market': s.get('type', ''),
        }
    return out


def is_target_market(market: str) -> bool:
    """三層分流: 上市/上櫃/創新板每天追"""
    return market in ('twse', 'tpex', 'TWSE', 'TPEx', 'tib', 'TIB')


def detect_new_releases(today_eps: dict, yesterday_eps: dict, freshest_q: str) -> set:
    """偵測哪些股票「剛公告了最新一季」(對應 freshest_q 季底日期)。

    嚴格定義:
      1. 今天 latest_date == freshest_q (是最新一季)
      2. AND 昨天 latest_date != freshest_q (昨天還沒這季資料 → 今天才剛出)
         OR 昨天 snapshot 沒這檔股票

    這樣會過濾掉「latest 還停留在上一季」的所有股票。

    回傳 set of stock_id。
    """
    new = set()
    for sid, today in today_eps.items():
        if not today: continue
        # 找今天 latest date
        today_latest = max(
            (d for d, fin in today.items() if fin.get('eps') is not None),
            default=None
        )
        if today_latest != freshest_q:
            continue  # 還沒公告最新一季 → 跳過
        # 對昨日資料
        yesterday = yesterday_eps.get(sid, {})
        yesterday_latest = max(
            (d for d, fin in yesterday.items() if fin.get('eps') is not None),
            default=None
        )
        if yesterday_latest != today_latest:
            new.add(sid)  # 昨天還沒這季 → 是真正新公告
    return new


def _send_text(token: str, chat_id: str, text: str) -> str:
    """送一段 HTML 文字 (夜間自動靜音)。回傳 'html' = 送成功; 'plain' = TG 回 400 (多半是 HTML 解析錯),
    已拿掉標籤改純文字重送成功; '' = 失敗。合併成一則後一個壞字元會拖垮四段內容, 所以留這個保底。"""
    try:
        resp = send_message(token, chat_id, text, silent=quiet_now_tw())
        how = 'html'
    except urllib.error.HTTPError as e:
        if e.code != 400:
            print(f'  ⚠️ TG HTTP {e.code}: {e}')
            return ''
        print('  ⚠️ TG 回 400 (HTML 可能有誤), 改純文字重送一次')
        try:
            resp = send_message(token, chat_id, html_to_plain(text), parse_mode=None,
                                silent=quiet_now_tw())
            how = 'plain'
        except Exception as e2:
            print(f'  ⚠️ 純文字重送也失敗: {e2}')
            return ''
    except Exception as e:
        print(f'  ⚠️ TG 送出失敗: {e}')
        return ''
    if not (resp or {}).get('ok'):
        print(f'  ⚠️ TG ok=false: {(resp or {}).get("description")}')
        return ''
    return how


def run_daily(force_all: bool = False, scope: str = 'twse_tpex',
              start_date: str = '2024-01-01', no_ai: bool = False,
              max_ai: int = 100, no_tg: bool = False, no_revenue: bool = False):
    """主流程
    scope: 'twse_tpex' (預設) / 'all' / 'test' (5 檔測試)
    force_all: True 表示全部當作新公告 (首次跑 / backfill)
    no_ai: 不用 AI 評分 (純規則)
    max_ai: AI 評分最大筆數 (依規則版預分數排序取 top N)
    no_tg: 不發 TG (本機測試用)
    no_revenue: 不抓月營收 (省時間)
    """
    today_str = datetime.now().strftime('%Y-%m-%d')
    end_date = datetime.now().strftime('%Y-%m-%d')
    print(f'=== EPS Daily Run {today_str} ===')

    # 1. 撈股票清單
    print('[1] 撈股票清單...')
    if scope == 'test':
        stock_info = [
            {'stock_id': '5386', 'stock_name': '青雲', 'type': 'tpex'},
            {'stock_id': '2408', 'stock_name': '南亞科', 'type': 'twse'},
            {'stock_id': '2330', 'stock_name': '台積電', 'type': 'twse'},
            {'stock_id': '6640', 'stock_name': '均華', 'type': 'tpex'},
            {'stock_id': '3324', 'stock_name': '雙鴻', 'type': 'twse'},
        ]
    else:
        all_stocks = fetch_stock_list('ALL')
        # 去重 (FinMind 同代號可能多筆)
        seen = set()
        stock_info = []
        for s in all_stocks:
            sid = str(s.get('stock_id', '')).strip()
            if not sid or sid in seen: continue
            seen.add(sid)
            stock_info.append(s)

    classifier = get_market_classifier(stock_info)

    # 篩選目標市場
    if scope == 'twse_tpex':
        target_ids = [s['stock_id'] for s in stock_info if is_target_market(s.get('type', ''))]
    else:
        target_ids = [s['stock_id'] for s in stock_info]
    # 過濾 ETF (代號 0050~0099 之類，及 00xxxx)
    target_ids = [sid for sid in target_ids if not sid.startswith('00') and len(sid) == 4 and sid.isdigit()]

    print(f'  目標股票數: {len(target_ids)}')

    # 2. 載入昨日 snapshot
    yesterday_snap_files = sorted(SNAPSHOT_DIR.glob('eps_*.json'), reverse=True)
    yesterday_eps = {}
    if yesterday_snap_files and not force_all:
        latest = yesterday_snap_files[0]
        if latest.stem != f'eps_{today_str}':
            yesterday_eps = json.loads(latest.read_text(encoding='utf-8'))
            print(f'  載入 snapshot: {latest.name} ({len(yesterday_eps)} 檔)')

    # 3. 抓今日 EPS (有 FinMind token 加速)
    has_token = bool(os.environ.get('FINMIND_TOKEN'))
    throttle = 0.6 if not has_token else 0.7  # token: 6000/hr ≈ 1.67/sec, 留餘量 0.7s/req
    print(f'[2] 抓 EPS 資料 (throttle={throttle}s, token={"✓" if has_token else "✗"})...')
    eps_data = fetch_batch(target_ids, start_date, end_date, throttle_sec=throttle, progress=True)

    # 存 snapshot
    snap_file = save_snapshot(eps_data, f'eps_{today_str}')
    print(f'  存 snapshot: {snap_file.name}')

    # 4. 偵測新公告
    freshest_q = freshest_quarter_end(today_str)
    print(f'[3] 篩選: 最新一季 = {freshest_q}')

    # 4b. MOPS 補抓 — FinMind 還沒同步但 MOPS 已公告的 (real-time 補丁)
    # 找 FinMind 中 latest != freshest_q 的個股, 對照 MOPS 今日公告
    print(f'[3b] MOPS 補抓 (對 FinMind 沒收到 {freshest_q} 的個股)...')
    needs_mops = set()
    for sid, eps in eps_data.items():
        if not eps:
            needs_mops.add(sid)
            continue
        valid_dates = [d for d, fin in eps.items()
                       if isinstance(fin, dict) and fin.get('eps') is not None]
        if not valid_dates or max(valid_dates) != freshest_q:
            needs_mops.add(sid)
    print(f'  候選 {len(needs_mops)} 檔需要 MOPS 補抓')
    try:
        from datetime import datetime as _dt
        from datetime import timedelta as _td
        # 掃今天 + 昨天的公告 (19:30 那班抓當天 + 補昨天晚上的)
        # 季別跟著 freshest_q 走 (03→Q1, 06→Q2, 09→Q3, 12→年報);
        # 2026-11-08 前寫死 quarter=1 → Q2/Q3/年報季整個 MOPS 補抓回 0 檔。
        # Q2 以後 MOPS 是 1/1 累計數, fetch_mops_supplement 會用 eps_data 前幾季扣成單季。
        q_num = int(freshest_q[5:7]) // 3
        mops_data = {}
        for delta in range(2):
            scan_date = (_dt.now() - _td(days=delta)).strftime('%Y-%m-%d')
            day_supplement = fetch_mops_supplement(
                scan_date, needs_mops, quarter=q_num, throttle_sec=0.8, progress=True,
                existing_data=eps_data, expected_q_end=freshest_q,
            )
            for sid, d_data in day_supplement.items():
                if sid not in mops_data:
                    mops_data[sid] = d_data
        print(f'[3b] MOPS 補回 {len(mops_data)} 檔')
        # 注入到 eps_data
        for sid, d_data in mops_data.items():
            if sid not in eps_data:
                eps_data[sid] = {}
            for date, fin in d_data.items():
                # 不覆蓋既有資料 (FinMind 萬一有就用 FinMind)
                if date not in eps_data[sid]:
                    eps_data[sid][date] = fin
                else:
                    # 既有但缺 eps → 補
                    if eps_data[sid][date].get('eps') is None and fin.get('eps') is not None:
                        eps_data[sid][date].update(fin)
        # 重存 snapshot 含 MOPS 補的
        save_snapshot(eps_data, f'eps_{today_str}')
    except Exception as e:
        print(f'[3b] MOPS 補抓失敗 (不影響主流程): {e}')

    # AI client — 供 [3c] 自結 Haiku 抽取 + [4b] 評分 共用 (只建一次)
    use_ai = (not no_ai) and AI_AVAILABLE and bool(os.environ.get('ANTHROPIC_API_KEY'))
    ai_model = os.environ.get('SCORE_MODEL', 'claude-haiku-4-5')
    ai_client = anthropic.Anthropic(api_key=os.environ['ANTHROPIC_API_KEY']) if use_ai else None

    # [3c] 自結速報 — 每日 自結/注意/處置股 財務揭露 (領先官方財報的自結數)
    print('[3c] 自結速報掃描 (注意/處置股 + 自願自結)...')
    self_reported = []
    try:
        from fetch_self_reported import fetch_self_reported_for_date
        self_reported = fetch_self_reported_for_date(
            today_str, ai_client=ai_client, model=ai_model, progress=True)
        # 補名稱 (detail 抓不到時用 FinMind classifier)
        for r in self_reported:
            if not r.get('name'):
                r['name'] = classifier.get(r['stock_id'], {}).get('name', '')
        # 自結評分 (AI 驚喜度, 與 EPS 同一套; 只評有自結EPS 的)
        if ai_client and self_reported:
            from score_ai import score_self_reported_one
            scored = 0
            for r in self_reported:
                if r.get('eps') is None:
                    continue
                try:
                    r.update(score_self_reported_one(ai_client, r, ai_model))
                    scored += 1
                except Exception as se:
                    print(f'  [自結] {r.get("stock_id")} 評分失敗: {str(se)[:40]}')
            print(f'[3c] 自結評分 {scored} 檔')
        # 標記有個股期貨的 (可做空/加槓桿, 較好操作) — 來源 TAIFEX stockLists
        try:
            from futures_list import fetch_stock_futures_set
            _fut = fetch_stock_futures_set()
            for r in self_reported:
                r['has_futures'] = r.get('stock_id') in _fut
            print(f'[3c] 股期標記: {sum(1 for r in self_reported if r.get("has_futures"))} 檔有股期')
        except Exception as e:
            print(f'[3c] 股期標記失敗 (略過): {e}')
        print(f'[3c] 自結速報 {len(self_reported)} 檔')
    except Exception as e:
        print(f'[3c] 自結速報失敗 (不影響主流程): {e}')

    # [3d] 全額交割追蹤 — MOPS「變更/恢復交易方法」公告 + 證交所/櫃買官方名單比對 (財報惡化領先訊號)
    #      狀態檔 data/trading_method/*.json 在 [6] 推播後才存 (推播前掛掉 → 下一輪重推, 不漏)
    print('[3d] 全額交割/交易方法異動掃描...')
    trading_method = None
    try:
        from fetch_trading_method import scan_trading_method
        try:
            from futures_list import fetch_stock_futures_set
            _tm_fut = fetch_stock_futures_set()
        except Exception:
            _tm_fut = set()
        _names = {k: (v or {}).get('name', '') for k, v in classifier.items()} \
            if isinstance(classifier, dict) else {}
        trading_method = scan_trading_method(today_str, name_map=_names, futures_set=_tm_fut)
        print(f'[3d] 要推 {len(trading_method["alerts"])} 則')
    except Exception as e:
        print(f'[3d] 全額交割追蹤失敗 (不影響主流程): {e}')
    tm_alerts = (trading_method or {}).get('alerts') or []

    new_set = detect_new_releases(eps_data, yesterday_eps if not force_all else {}, freshest_q)
    if force_all:
        print(f'[3] FORCE_ALL: 偵測到 {len(new_set)} 檔已公告 {freshest_q} 為最新一季')
    else:
        print(f'[3] 偵測到 {len(new_set)} 檔今天剛公告 {freshest_q}')

    # 5. 分析 + 規則版評分 (全部)
    print('[4] 分析 + 規則版評分...')
    releases = []
    for sid in target_ids:
        if sid not in eps_data or not eps_data[sid]:
            continue
        analysis = analyze_one(sid, eps_data[sid])
        if not analysis.get('has_data'):
            continue
        info = classifier.get(sid, {})
        analysis['name'] = info.get('name', '')
        analysis['market'] = info.get('market', '')
        analysis['is_new'] = sid in new_set
        scoring = score_rule_based(analysis)
        analysis.update(scoring)
        releases.append(analysis)
    print(f'  分析 {len(releases)} 檔')

    # 5b. AI 評分 — 只跑「新公告 + 規則版預分數高/低」，避免 backfill 燒錢
    # (use_ai / ai_client / ai_model 已於 [3c] 前建好, 此處共用)
    if use_ai:
        # 篩選 AI 評分對象: 新公告中, 依規則版分數絕對值排序取 top N
        candidates = [r for r in releases if r.get('is_new')]
        candidates.sort(key=lambda x: -abs(x.get('score') or 0))
        targets = candidates[:max_ai]
        print(f'[4b] AI 評分 ({ai_model}, 最多 {max_ai} 檔)... 共 {len(targets)} 檔候選')
        ai_calls = ai_fail = 0
        for r in targets:
            try:
                ai_scoring = ai_score_one(ai_client, r, model=ai_model)
                # AI 評分蓋過規則版
                r.update(ai_scoring)
                ai_calls += 1
            except Exception as e:
                print(f'  ⚠️ {r["stock_id"]} AI fallback: {str(e)[:60]}', flush=True)
                ai_fail += 1
            if ai_calls % 20 == 0 and ai_calls > 0:
                print(f'  [AI {ai_calls}/{len(targets)}]...', flush=True)
        print(f'  AI 評分完成: {ai_calls} 筆 (失敗 fallback {ai_fail})')
    else:
        print('[4b] AI 評分跳過 (--no-ai 或無 API key)')

    # 統計
    stats = {
        'total_count': len(releases),
        'new_count': sum(1 for r in releases if r.get('is_new')),
        'hot_count': sum(1 for r in releases if (r.get('score') or 0) >= 8),
        'watch_count': sum(1 for r in releases if 6 <= (r.get('score') or 0) < 8),
        'warn_count': sum(1 for r in releases if (r.get('score') or 0) <= -4),
    }
    print(f'  統計: {stats}')

    # 5c. 月營收 (依 user 需求 Q9=A 合併進同一份報告)
    monthly_data = []
    if not no_revenue:
        print('[4c] 抓月營收 + 算 YoY...')
        # 往前抓兩年：1 月時最新營收月仍是去年 11/12 月，算 YoY／累計年增要「前年」整年資料
        # （只抓去年 1/1 起，1 月會空白或累計年增率爆量，2026-12 Duet 回報）
        rev_start = datetime.now().year - 2
        rev_start_date = f'{rev_start}-01-01'
        rev_raw = fetch_batch_monthly(target_ids, rev_start_date, end_date,
                                      throttle_sec=throttle, progress=True)
        # 偵測「月營收新公告」: 比對昨日月份是否變化 (簡化: 只要有最新月就算)
        for sid in target_ids:
            if sid not in rev_raw or not rev_raw[sid]:
                continue
            ra = analyze_revenue(rev_raw[sid])
            if not ra.get('has_data'): continue
            info = classifier.get(sid, {})
            ra['stock_id'] = sid
            ra['name'] = info.get('name', '')
            ra['market'] = info.get('market', '')
            # 改名以對齊 report.write_revenue 的 schema
            ra['ym'] = ra.pop('latest_ym')
            ra['yoy'] = (ra.pop('mom_yoy_pct') or 0) * 100 if ra.get('mom_yoy_pct') is not None else None
            ra['accumulated'] = ra.pop('accum_rev')
            ra['accum_yoy'] = (ra.pop('accum_yoy_pct') or 0) * 100 if ra.get('accum_yoy_pct') is not None else None
            monthly_data.append(ra)
        print(f'  月營收 {len(monthly_data)} 檔')
    else:
        print('[4c] --no-revenue, 跳過月營收')

    # 6. 產 Excel + 公告日期掃描
    print('[5] 產出 Excel...')
    excel_path = REPORTS_DIR / f'eps_daily_{today_str}.xlsx'
    q_label = quarter_label(freshest_q)  # e.g. '2026Q1'
    # 掃 snapshots 算 first_seen (此時 today 的 snapshot 已存好, 包含今天剛公告的)
    first_seen_map = build_first_seen_map(SNAPSHOT_DIR, freshest_q, today_str=today_str)
    print(f'  掃 snapshots → 公告日期 dict: {len(first_seen_map)} 檔')
    # 股期標記 (releases + 月營收 也標; self_reported 已在 [3c] 標過) — 全系列報表通用
    try:
        from futures_list import fetch_stock_futures_set
        _futset = fetch_stock_futures_set()
        for _r in releases:
            _r['has_futures'] = _r.get('stock_id') in _futset
        for _r in monthly_data:
            _r['has_futures'] = _r.get('stock_id') in _futset
    except Exception as _e:
        print(f'  股期標記 (releases/月營收) 失敗 (略過): {_e}')
    build_report(today_str, releases, monthly_data, stats, str(excel_path),
                 q_label=q_label, first_seen_map=first_seen_map, today_str=today_str,
                 self_reported=self_reported, trading_method=trading_method)
    print(f'  產出: {excel_path} (當期: {q_label})')

    # 7. 發 Telegram — 有新季報公告 或 有自結資料 或 有全額交割異動 就推 (自結不靠季報觸發)
    #    2026-12-12 TG 通知整理第 3 批: 原本最多 8 則 (摘要文字 / 新季報圖 / 贏全年圖 / 自結文字 / 自結圖 /
    #    全額交割文字 / 全額交割圖 / Excel) 合成 3 則:
    #      ① 一則文字: 新季報 / 贏全年 / 自結 / 全額交割 四段 (沒內容的段不出現); >4096 字依行分段, 第 2 段起「（續 i/n）」
    #      ② 一張合併圖: 各張 PNG 由上往下接成一張; 超過 sendPhoto 限制 (寬+高>10000 / 長寬比>20 / >10MB)
#         或長邊 > 1600 (bot 相片會被壓到約 1280, 字太小) 改 sendDocument; 合併失敗退回逐張 sendPhoto
    #      ③ Excel (不變)
    #    每一則各自 try/except: 一則失敗只記 log, 後面照推。台灣時間 23:00–07:30 送出 → 靜音 (GHA 可能延遲)。
    tm_pushed = False   # 含「全額交割」段落的文字是否推送成功 → 決定狀態檔能不能存
    tg_failed = []      # 推送失敗的項目 (log 用)
    if no_tg:
        print('[6] --no-tg, 跳過 Telegram')
    elif stats['new_count'] > 0 or force_all or self_reported or tm_alerts:
        print('[6] 推 Telegram (文字 / 合併圖 / Excel 共 3 則)...')
        token = os.environ['TG_BOT_TOKEN']
        chat_id = os.environ['TG_CHAT_ID']
        if quiet_now_tw():
            print('  (台灣時間 23:00–07:30, 這次靜音送出)')

        # 今日新季報公告: 日期 desc → score desc → EPS desc (今日剛公告排最上)
        new_only_unsorted = [r for r in releases if r.get('is_new')]
        new_only = sorted(
            new_only_unsorted,
            key=lambda x: (
                first_seen_map.get(x.get('stock_id'), '0000-00-00'),
                x.get('score') if x.get('score') is not None else -99,
                x.get('latest_eps') or 0,
            ),
            reverse=True,
        )
        # 新季報 / 贏全年 兩段 (含圖) 照舊只在「有新季報或 force_all」時出現
        show_new = bool(new_only or force_all)
        winners = [r for r in new_only if (r.get('score') or 0) >= 8] if show_new else []
        # 已贏全年確認: 當季累計 EPS ≥ 去年全年, 或去年全年虧損今年轉盈 (評分降冪)
        won = [r for r in releases
               if r.get('latest_quarter') == q_label and
               (lambda ach: (isinstance(ach, (int, float)) and ach >= 1.0)
                or (ach == 'prior_loss' and (r.get('latest_eps') or 0) > 0)
                or (r.get('prior_year_full') is not None and r['prior_year_full'] < 0
                    and (r.get('latest_eps') or 0) > 0))(r.get('achievement_pct'))] if show_new else []
        if not show_new:
            print('  (今日無新季報公告, 文字與圖不含新季報/贏全年)')
        tm_color = None
        if tm_alerts:
            try:
                from fetch_trading_method import event_color as tm_color
            except Exception as e:
                print(f'  ⚠️ 載入全額交割顏色對照失敗 (改用預設分段): {e}')

        # 7a. 一則文字 (四段)。含全額交割段落的那幾段都送成功才算 tm_pushed (失敗 → 不存狀態檔, 下一輪重推)
        try:
            fmt_failed = []
            msg = format_eps_daily(
                today_str, show_new=show_new, new_releases=new_only, top_winners=winners,
                won_all=won, q_label=q_label, self_reported=self_reported,
                trading_method=trading_method if tm_alerts else None, color_of=tm_color,
                failed=fmt_failed)
            tg_failed += fmt_failed
            segs = split_tg_text(msg)
            tm_idx = next((i for i, s in enumerate(segs) if TM_SECTION_MARK in s), None)
            seg_ok = []
            for i, seg in enumerate(segs):
                label = '日報文字' + (f' 第 {i + 1}/{len(segs)} 段' if len(segs) > 1 else '')
                how = _send_text(token, chat_id, seg)
                seg_ok.append(bool(how))
                if not how:
                    tg_failed.append(label)
                    print(f'  ⚠️ {label}推送失敗 (略過, 繼續推圖/Excel)')
                else:
                    if how == 'plain':
                        tg_failed.append(f'{label} HTML 被拒，已改純文字送出')
                    print(f'  ✓ {label}推送 ({len(seg)} 字)')
                time.sleep(1)
            if tm_alerts:
                tm_pushed = tm_idx is not None and all(seg_ok[tm_idx:])
        except Exception as e:
            tg_failed.append('日報文字')
            print(f'  ⚠️ 日報文字排版/推送失敗 (略過, 繼續推圖/Excel): {e}')

        # 7b. 合併圖: 各張各自渲染 (一張壞不影響其他張), 再由上往下接成一張送出
        pngs, cap_parts, truncated = [], [], False

        def _render(label, cap, path, fn, *args, **kwargs):
            try:
                fn(*args, out_path=str(path), **kwargs)
                pngs.append(str(path))
                cap_parts.append(cap)
                print(f'  ✓ {label}圖渲染: {path.name}')
            except Exception as e:
                tg_failed.append(f'{label}圖')
                print(f'  ⚠️ {label}圖渲染失敗 (略過, 其他圖照接): {e}')

        if show_new and new_only:
            truncated |= len(new_only) > 30
            _render('今日新季報', f'新季報 {len(new_only)} 家', REPORTS_DIR / f'eps_daily_{today_str}.png',
                    render_releases_png,
                    new_only_unsorted,  # render_releases_png 內會用 sort_by_date 再排
                    title=f'🆕 今日新公告 ({len(new_only)} 檔, 日期降冪 top {min(30, len(new_only))})',
                    date_str=today_str, max_rows=30, first_seen_map=first_seen_map,
                    today_str=today_str, sort_by_date=True)
        if won:
            truncated |= len(won) > 30
            try:
                won_prior = f'{int(q_label[:4]) - 1} 全年'
            except Exception:
                won_prior = '去年全年'
            _render('贏全年', f'贏全年 {len(won)} 家', REPORTS_DIR / f'eps_won_{today_str}.png',
                    render_releases_png, won,
                    title=f'🏆 已確認 {q_label} EPS 已贏 {won_prior} ({len(won)} 檔)',
                    date_str=today_str, max_rows=30, first_seen_map=first_seen_map,
                    today_str=today_str, subtitle=f'評分降冪 top {min(30, len(won))} | 今日公告鮮綠突顯')
        if self_reported:
            truncated |= len(self_reported) > 30
            _render('自結速報', f'自結 {len(self_reported)} 家', REPORTS_DIR / f'eps_self_reported_{today_str}.png',
                    render_self_reported_png, self_reported,
                    title=f'🆕 自結速報 ({len(self_reported)} 檔, 領先官方財報)',
                    date_str=today_str, max_rows=30)
        if tm_alerts:
            tm_rows = (trading_method or {}).get("official_rows") or []
            n = lambda mk: sum(1 for r in tm_rows if r["market"] == mk and r["altered"])  # noqa: E731
            truncated |= len(tm_alerts) > 30
            try:
                tm_foot = [f'目前全額交割: 上市 {n("上市")} 檔 / 上櫃 {n("上櫃")} 檔 (完整名單見 Excel「全額交割名單」)',
                           '恢復條件: 上市=最近二期淨值均>=股本1/2; 上櫃=最近一期>=股本1/2且較前期增加',
                           '深紅=全額+分盤  紅=新列/併案  橘=續列  黃=取消分盤  綠=恢復  灰=名單移出(待確認)  ◆=有股期']
            except Exception as e:
                print(f'  ⚠️ 全額交割名單統計失敗 (圖下方說明略過): {e}')
                tm_foot = []
            _render('全額交割異動', f'全額交割異動 {len(tm_alerts)} 則',
                    REPORTS_DIR / f'eps_trading_method_{today_str}.png',
                    render_trading_method_png, tm_alerts,
                    title=f'全額交割/交易方法異動 ({len(tm_alerts)} 則)',
                    date_str=today_str, color_of=tm_color, foot_lines=tm_foot)

        if pngs:
            merge_ok = False
            try:
                merged = REPORTS_DIR / f'eps_daily_all_{today_str}.png'
                w, h = merge_pngs_vertical(pngs, str(merged))
                fits = photo_fits_tg(w, h, merged.stat().st_size)
                merge_ok = True

                def _cap(as_doc):
                    notes = []
                    if len(pngs) > 1:
                        notes.append(f'由上而下 {len(pngs)} 張表')
                    if truncated:
                        notes.append('每張最多列 30 筆，完整看 Excel')
                    if as_doc and fits:
                        notes.append('相片傳送失敗，改用檔案傳送')
                    elif as_doc:
                        notes.append('圖太長，改用檔案傳送，點開看原尺寸')
                    cap = f'EPS 日報 {md_date(today_str)} 圖表：{"、".join(cap_parts)}'
                    return cap + ('\n\n' + '；'.join(notes) if notes else '')

                sent_as = None
                if fits:
                    try:
                        resp = send_photo(token, chat_id, str(merged), caption=_cap(False),
                                          silent=quiet_now_tw())
                        if (resp or {}).get('ok'):
                            sent_as = 'photo'
                            try:   # 記下 TG 實際存的最大尺寸, 確認 bot 相片被壓到多少
                                ph = (resp.get('result') or {}).get('photo') or []
                                if ph:
                                    print(f'  (TG 相片實際尺寸 {ph[-1].get("width")}x{ph[-1].get("height")})')
                            except Exception:
                                pass
                        else:
                            print(f'  ⚠️ 合併圖 sendPhoto ok=false: {(resp or {}).get("description")}, 改用 sendDocument')
                    except Exception as e:
                        print(f'  ⚠️ 合併圖 sendPhoto 失敗 ({e}), 改用 sendDocument')
                if sent_as is None:
                    resp = send_document(token, chat_id, str(merged), caption=_cap(True),
                                         silent=quiet_now_tw())
                    if not (resp or {}).get('ok'):
                        raise RuntimeError(f'TG ok=false: {(resp or {}).get("description")}')
                    sent_as = 'document'
                time.sleep(1)
                print(f'  ✓ 合併圖推送 ({len(pngs)} 張接成 {w}x{h}, {sent_as}): {merged.name}')
            except Exception as e:
                tg_failed.append('合併圖')
                print(f'  ⚠️ 合併圖合併/推送失敗 (略過, 不影響 Excel 推送): {e}')
                if not merge_ok:   # 合併本身壞了 → 退回逐張送, 圖不要整批消失
                    for i, p in enumerate(pngs, 1):
                        try:
                            send_photo(token, chat_id, str(p),
                                       caption=f'EPS 日報 {md_date(today_str)} 圖表 {i}/{len(pngs)}（合併失敗，改逐張送）',
                                       silent=quiet_now_tw())
                            time.sleep(1)
                        except Exception as e2:
                            print(f'  ⚠️ 逐張送第 {i} 張失敗: {e2}')
        else:
            print('  (沒有任何圖, 不送圖)')

        # 7c. Excel 完整檔 (官方 EPS + 自結速報 + 全額交割分頁) — 一律送
        tm_cap = f'、全額交割異動 {len(tm_alerts)} 則' if tm_alerts else ''
        try:
            send_document(token, chat_id, str(excel_path),
                          caption=f'EPS 日報 {md_date(today_str)} 完整 Excel：'
                                  f'新季報 {stats["new_count"]} 家、自結 {len(self_reported or [])} 家{tm_cap}',
                          silent=quiet_now_tw())
            print('  ✓ Excel 推送')
        except Exception as e:
            tg_failed.append('Excel')
            print(f'  ⚠️ Excel 推送失敗: {e}')
        if tg_failed:
            print(f'  ⚠️ TG 推播結束, {len(tg_failed)} 項失敗: {"、".join(tg_failed)}')
            # 單則失敗不擋後面 (2026-12-12), 但不能讓 GHA 變綠燈沒人知道:
            #   寫 marker, daily.yml 在 commit 之後檢查 → 該次 run 標紅 (GitHub 會寄失敗信)
            try:
                (BASE / 'logs').mkdir(exist_ok=True)
                (BASE / 'logs' / 'tg_failed.txt').write_text('、'.join(tg_failed), encoding='utf-8')
            except Exception as e:
                print(f'  (tg_failed marker 寫不進去: {e})')
        else:
            print('  ✓ TG 推播完成')
    else:
        print('[6] 無新季報也無自結也無全額交割異動，跳過 TG 推播')

    # 全額交割狀態檔 — 推播後才存 (GHA commit data/trading_method/)
    #   有異動且有推 TG 時, 要日報文字裡「含全額交割段落」的那幾段真的送成功才存; 否則下一輪重推, 不漏
    #   (--no-tg 本機測試 / 無異動 → 照舊直接存, 本機測試請設 TM_STATE_DIR 指暫存夾)
    if trading_method:
        if tm_alerts and not no_tg and not tm_pushed:
            print('  ⚠️ 含全額交割段落的日報文字未推送成功 → 不更新全額交割狀態檔 (下一輪重推)')
        else:
            try:
                from fetch_trading_method import save_state
                save_state(trading_method)
                print('  ✓ 全額交割狀態檔已更新')
            except Exception as e:
                print(f'  ⚠️ 全額交割狀態檔寫入失敗: {e}')

    print(f'\n=== 完成 ===')
    return {'stats': stats, 'excel': str(excel_path), 'releases_count': len(releases)}


if __name__ == '__main__':
    import argparse
    p = argparse.ArgumentParser()
    p.add_argument('--force-all', action='store_true', help='全部當新公告 (首次/backfill)')
    p.add_argument('--scope', default='twse_tpex', choices=['twse_tpex', 'all', 'test'])
    p.add_argument('--start', default='2024-01-01', help='抓資料起始日')
    p.add_argument('--no-ai', action='store_true', help='不用 AI 評分')
    p.add_argument('--max-ai', type=int, default=100, help='AI 評分最大筆數 (預設 100)')
    p.add_argument('--no-tg', action='store_true', help='不發 Telegram (本機測試)')
    p.add_argument('--no-revenue', action='store_true', help='不抓月營收')
    args = p.parse_args()
    run_daily(force_all=args.force_all, scope=args.scope, start_date=args.start,
              no_ai=args.no_ai, max_ai=args.max_ai, no_tg=args.no_tg,
              no_revenue=args.no_revenue)
