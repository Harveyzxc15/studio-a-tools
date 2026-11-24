#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
庫存追蹤 — 本機查 EPB，快照推到 sa-north-hub（/stock-watch）
品項在網頁上加（存貨代碼），這支向雲端領全部代碼，查完依代碼推上去：
  庫存＝STOREDTL 全期淨異動（依 store_id=SA+門市碼，同 PQI 已對過 140EB 的口徑）
  銷量＝poslinev_bi 北區 org 01、trans_type A/E/H 的 stk_qty 加總（銷退帶負號；含 0 元贈送），依 shop_id
        本月＝1 號～今天；上週＝上週日～上週六；本週＝本週日～今天

用法：python3 庫存追蹤_推雲端.py            # 直接推
      python3 庫存追蹤_推雲端.py --poll     # 雲端有人按「刷新」或加品項才推（launchd 每 2 分鐘跑）
      python3 庫存追蹤_推雲端.py --dry-run  # 只查不推，印出結果
      HUB_URL=http://127.0.0.1:5050 python3 庫存追蹤_推雲端.py      # 推本機測試站
匯出檔模式（mini launchd 設 EPB_OFFLINE=1，2026-11-24）：不連 EPB，銷量改讀 ~/工具中心/匯入/EPB匯出 的手動匯出檔，
  只算到匯出檔涵蓋的最後一天；匯出檔沒有庫存，不推庫存（雲端顯示 —）；品名取匯出檔，沒賣過的代碼品名留空、不當成打錯
備援機（筆電 launchd 設 SYNC_STANDBY=1）：刷新請求掛滿 3 分鐘、mini 都沒推才接手
Token：EPB_PUSH_TOKEN 或 ~/.config/studioa/epb_push_token（與 EPB 實績推送共用）
"""
import csv, io, json, os, ssl, subprocess, sys, urllib.request
from datetime import date, timedelta

HUB = os.environ.get('HUB_URL', 'https://sa-north-hub.fly.dev').rstrip('/')
JAVA = '/Library/Java/JavaVirtualMachines/jdk1.8.0_251.jdk/Contents/Home/bin/java'
LIB = os.path.expanduser('~/工具中心/lib')          # EPBReportQuery.class（不放 Desktop：launchd 讀不到）
EPB_CP = f'{LIB}:/Library/EPBrowser/EPB/Shell/shell.jar:/Library/EPBrowser/EPB/Shell/lib/*'
# 13 店（與 sa_north_hub/stores.py 同一份）；mini 上沒有 git，自含一份免得 import 不到
OFFLINE = os.environ.get('EPB_OFFLINE') == '1'
if OFFLINE:
    sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), '核對'))
    import epb_offline as O
    O._guard()                          # 任何 EPB Java 橋接子程序都擋掉
STORES = ['004', '005', '046', '024', '054', '057', '068', '063', '025', '050', '009', '055', '064']


def token():
    t = os.environ.get('EPB_PUSH_TOKEN')
    if not t:
        t = open(os.path.expanduser('~/.config/studioa/epb_push_token')).read().strip()
    return t


def call(path, body=None):
    req = urllib.request.Request(
        HUB + path, data=None if body is None else json.dumps(body, ensure_ascii=False).encode(),
        headers={'Authorization': 'Bearer ' + token(), 'Content-Type': 'application/json'})
    # python.org 版 Python 沒帶系統根憑證，有 certifi 就用它的
    try:
        import certifi
        context = ssl.create_default_context(cafile=certifi.where())
    except ImportError:
        context = None
    with urllib.request.urlopen(req, timeout=60, context=context) as r:
        return json.loads(r.read())


STANDBY_STATE = os.path.expanduser('~/.config/studioa/stock_watch_standby_seen.json')


def standby_ready(pending):
    """同 PQI兌換_推雲端.py：備援機等請求掛滿 3 分鐘才做；主機（沒設 SYNC_STANDBY）一律直接做。"""
    if os.environ.get('SYNC_STANDBY') != '1':
        return pending
    if not pending:                     # 沒在等了（主機推完）就忘掉，下次重新起算
        if os.path.exists(STANDBY_STATE):
            os.remove(STANDBY_STATE)
        return pending
    import time
    try:
        first = json.load(open(STANDBY_STATE))['first']
    except (OSError, ValueError, KeyError):
        first = time.time()
        json.dump({'first': first}, open(STANDBY_STATE, 'w'))
    return time.time() - first >= 3 * 60


def run_sql(sql, max_rows=50000):
    if OFFLINE:                         # 同一句 SQL 在匯出檔建的 SQLite 上跑，回傳格式一樣
        return O.epb(sql, max_rows)
    r = subprocess.run([JAVA, '-cp', EPB_CP, 'EPBReportQuery', '/Library/EPBrowser', sql, str(max_rows)],
                       capture_output=True, text=True, cwd=LIB, timeout=600)
    if 'MAX_ROWS_REACHED' in r.stderr:
        raise SystemExit(f'EPB 回傳筆數達上限 {max_rows}，資料會被截斷')
    if r.returncode != 0:
        raise SystemExit('EPB 查詢失敗（VPN 沒連？）：' + r.stderr.strip()[-300:])
    reader = csv.DictReader(io.StringIO(r.stdout), delimiter='\t', quoting=csv.QUOTE_NONE)
    return [{k.upper(): (v or '').strip() for k, v in row.items()} for row in reader]


def in_list(values):
    return '(' + ','.join("'" + str(v).replace("'", "''") + "'" for v in values) + ')'


def fetch(codes, today):
    # 期間起點照真正的今天；匯出檔模式迄日只到匯出檔最後一天（月初匯出檔還沒到，本月就是空的，不拿上個月充數）
    end = min(today, O.covered_until()) if OFFLINE else today
    d1 = today.replace(day=1)
    tw = today - timedelta(days=(today.weekday() + 1) % 7)   # 週＝週日～週六
    lw, lw_end = tw - timedelta(days=7), tw - timedelta(days=1)
    since = min(d1, lw)
    ids = in_list(codes)
    out = {c: {'name': '', 'stock': {}, 'mtd': {}, 'lw': {}, 'tw': {}} for c in codes}
    names = (f'SELECT stk_id, MAX(name) name FROM poslinev_bi WHERE stk_id IN {ids} GROUP BY stk_id' if OFFLINE
             else f'SELECT stk_id, name FROM stkmas WHERE stk_id IN {ids}')
    for r in run_sql(names):
        out[r['STK_ID']]['name'] = r['NAME'].lstrip('@')
    for r in [] if OFFLINE else run_sql(f'SELECT store_id, stk_id, SUM(stk_qty) q FROM storedtl WHERE stk_id IN {ids}'
                     f" AND store_id IN {in_list('SA' + s for s in STORES)} GROUP BY store_id, stk_id"):
        q = int(float(r['Q'] or 0))
        if q:
            out[r['STK_ID']]['stock'][r['STORE_ID'][2:]] = q
    # SQL 裡的日期都不超過迄日隔天：結果不變（WHERE 已擋在迄日），匯出檔模式的涵蓋檢查也才不會把月初當成要查的日子
    cap = lambda d: min(d, end + timedelta(days=1))
    for r in run_sql(f"SELECT l.shop_id, l.stk_id,"
                     f" SUM(CASE WHEN l.doc_date>=TO_DATE('{cap(d1)}','YYYY-MM-DD') THEN l.stk_qty ELSE 0 END) mtd,"
                     f" SUM(CASE WHEN l.doc_date>=TO_DATE('{cap(lw)}','YYYY-MM-DD') AND l.doc_date<TO_DATE('{cap(tw)}','YYYY-MM-DD') THEN l.stk_qty ELSE 0 END) lw,"
                     f" SUM(CASE WHEN l.doc_date>=TO_DATE('{cap(tw)}','YYYY-MM-DD') THEN l.stk_qty ELSE 0 END) tw"
                     f" FROM poslinev_bi l WHERE l.org_id='01' AND l.trans_type IN ('A','E','H')"
                     f" AND l.shop_id IN {in_list(STORES)} AND l.stk_id IN {ids}"
                     f" AND l.doc_date>=TO_DATE('{cap(since)}','YYYY-MM-DD')"
                     f" AND l.doc_date<TO_DATE('{end + timedelta(days=1)}','YYYY-MM-DD')"
                     f" GROUP BY l.shop_id, l.stk_id"):
        store = r['SHOP_ID'].zfill(3)              # shop_id 是數字型，回來沒補零
        for key in ('mtd', 'lw', 'tw'):
            q = int(float(r[key.upper()] or 0))
            if q:
                out[r['STK_ID']][key][store] = q
    missing = [] if OFFLINE else [c for c in codes if not out[c]['name']]
    for c in missing:                              # 主檔查無＝代碼打錯，不推空殼
        del out[c]
    span = lambda a, b: [str(a), str(min(b, end)) if min(b, end) >= a else '還沒有匯出檔']
    return {'range': {'mtd': span(d1, today), 'lw': span(lw, lw_end), 'tw': span(tw, today)},
            'codes': out, 'missing': missing, **({'no_stock': True} if OFFLINE else {})}


def epb_up():
    """EPB 連得到嗎（TCP 測一下，不到一秒）；VPN 斷了就不查，旗標留著，連上那一輪再推，不會每 2 分鐘記一次失敗。"""
    import socket
    try:
        with socket.create_connection(('192.168.1.177', 8080), timeout=1.5):
            return True
    except OSError:
        return False


def main():
    pending = call('/api/stock-watch/pending')
    if '--poll' in sys.argv and not standby_ready(pending.get('pending')):
        return
    if '--poll' in sys.argv and not OFFLINE and not epb_up():
        return
    codes = pending.get('codes') or []
    body = fetch(codes, date.today()) if codes else {'range': None, 'codes': {}, 'missing': []}
    if '--dry-run' in sys.argv:
        print(json.dumps(body, ensure_ascii=False, indent=1))
        return
    print(call('/api/stock-watch/snapshot', body), f"（{len(body['codes'])} 個代碼，查無 {len(body['missing'])} 個）")


if __name__ == '__main__':
    main()
