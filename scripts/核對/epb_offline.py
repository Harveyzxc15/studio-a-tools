"""匯出檔模式：不連 EPB，所有 EPB 查詢改讀 EPBrowser 手動匯出檔（~/工具中心/匯入/EPB匯出/*.xlsx）。

2026-11-17 使用者不想讓 EPB 端看到程式查詢（auto-memory epb_gui_export_source）。enable() 之後：
- 任何子程序只要帶 EPBReportQuery／EPBQueryGuard／EPBDocPdf（Java 橋接）就直接報錯 → 不會偷偷連 EPB。
- warranty_report_all.epb(sql) 改在 SQLite 的 poslinev_bi（匯出檔建的）上跑同一句 SQL。
- 週報產生器引擎 load_from_epb／load_txn_from_epb 改用 export_loader。
- 查詢期間超過匯出檔涵蓋的日期 → 報錯（不拿缺資料的期間照算）。
"""
import datetime as dt
import os
import re
import sqlite3
import subprocess
import threading
from pathlib import Path

import pandas as pd

import export_loader as X
from daily_facts import STORES

EXPORT_DIR = Path(os.environ.get('EPB_EXPORT_DIR') or Path.home() / '工具中心' / '匯入' / 'EPB匯出')
BLOCK = ('EPBReportQuery', 'EPBQueryGuard', 'EPBDocPdf', 'EPBrowser')
TT = {'銷售': 'A', '銷退': 'E', '訂金': 'G', '尾款': 'H', '退訂': 'J'}
ALL = [c for st in STORES.values() for c in st]          # 13 店門市代碼
_state = {}
_lock = threading.Lock()                               # 保固圖用多條執行緒同時查：建表與查詢都要排隊


class EPBBlocked(RuntimeError):
    pass


def scan():
    """(可用的檔, {不能用的檔名: 原因})。傳到一半、不是匯出檔、缺欄位的檔跳過，不讓整天失敗。"""
    good, bad = [], {}
    for p in sorted(EXPORT_DIR.glob('*.xlsx')):
        if p.name.startswith(('~$', '.')):
            continue
        why = X.check_file(p)
        if why:
            bad[p.name] = why
        else:
            good.append(str(p))
    return good, bad


def files():
    if 'files' not in _state:
        _state['files'], _state['bad'] = scan()
    return _state['files']


def refresh():
    """重新掃資料夾（等檔時用）；SQLite 也要重建。"""
    for k in ('files', 'bad', 'db'):
        _state.pop(k, None)


def check_covered(start, end, shops=None):
    """shops（門市代碼）在 [start, end] 每一天都有匯出檔涵蓋；有缺就報錯（不拿缺資料的期間照算）。"""
    shops = shops or ALL
    lack = X.missing_days(files(), start, end, shops)
    if lack:
        days = sorted({d for v in lack.values() for d in v})
        span = f'{days[0]:%m/%d}' + (f'～{days[-1]:%m/%d}（{len(days)} 天）' if len(days) > 1 else '')
        raise RuntimeError(f'匯出檔沒涵蓋 {span}：{"、".join(sorted(lack))}')


def _guard():
    orig = subprocess.Popen

    class Guarded(orig):
        def __init__(self, args, *a, **k):
            s = ' '.join(map(str, args)) if isinstance(args, (list, tuple)) else str(args)
            if any(b in s for b in BLOCK):
                raise EPBBlocked('匯出檔模式禁止連 EPB：' + s[:150])
            super().__init__(args, *a, **k)

    subprocess.Popen = Guarded          # subprocess.run／check_output 內部都走 subprocess.Popen


def _db():
    if 'db' in _state:
        return _state['db']
    raw, d = X.select_raw(files(), '2000-01-01', '2100-12-31')
    txt = lambda c: raw[c].str.strip().replace('', None)
    num = lambda c: pd.to_numeric(raw[c], errors='coerce').fillna(0.0)
    df = pd.DataFrame({
        'org_id': '01', 'shop_id': raw['門市代碼'], 'doc_id': raw['單據代碼'].str.strip(),
        'doc_date': d.dt.strftime('%Y-%m-%d'), 'trans_type': raw['交易類型'].str.strip().map(TT),
        'emp_id1': txt('員工代碼'), 'stk_id': txt('存貨代碼'), 'name': raw['名稱'].str.strip(),
        'stk_qty': num('數量'), 'line_total_net': num('淨銷售金額(未稅)'), 'line_tax': num('淨銷售稅額'),
        'cost_price': num('單位成本'), 'trn_cost_price': num('單位成本'),
        'cat1_id': txt('類別1代碼'), 'cat2_id': txt('類別2代碼'), 'cat3_id': txt('類別3代碼'),
        'cat4_id': txt('類別4代碼'), 'cat5_id': txt('類別5代碼'), 'cat6_id': txt('類別6代碼'),
        'brand_id': txt('品牌代碼'),
    })
    df['loc_id'] = df['shop_id']                           # 日報舊換新用 poslinev_bi.loc_id
    con = sqlite3.connect(':memory:', check_same_thread=False)
    con.execute('PRAGMA case_sensitive_like = ON')          # Oracle 的 LIKE 分大小寫
    df.to_sql('poslinev_bi', con, index=False)
    con.execute('CREATE INDEX i1 ON poslinev_bi (doc_date, shop_id)')
    con.execute('CREATE INDEX i2 ON poslinev_bi (doc_id)')
    # enqsales_bi（目標分配／日報推雲端用）：訂金、退訂、尾款列 enqsales 記商品售價＝實際零售單價×數量
    # （匯出檔尾款列淨額是 0；11/1～21 北一訂單出貨 439,964 對公司日報一致），實收實退的訂金在 deposit；
    # 其他列＝淨額＋稅（2026/10 13 店業績 261,048,085 對過，auto-memory epb_gui_export_source）。
    # 匯出檔沒有 cust_id（排除客戶清單無效）、std_cost（AC+ 毛利做不出來）。
    gj = df['trans_type'].isin(['G', 'J'])
    ghj = df['trans_type'].isin(['G', 'H', 'J'])
    full = df['line_total_net'] + df['line_tax']
    enq = df[['org_id', 'doc_id', 'doc_date', 'trans_type', 'stk_id', 'name', 'stk_qty', 'cat1_id', 'cat2_id',
              'cat3_id', 'cat4_id', 'cat5_id', 'cat6_id', 'brand_id']].assign(
        loc_id=df['shop_id'], app_code='POSN', cust_id=None,
        line_total_aftdisc=full.where(~ghj, pd.to_numeric(raw['實際零售單價'], errors='coerce').fillna(0.0).values
                                      * df['stk_qty']),
        deposit=full.where(gj, 0.0))
    enq['stk_qty'] = df['stk_qty'].where(~gj, 0.0)     # 訂金／退訂沒有台數（匯出檔有帶，會跟尾款重複算）
    enq.to_sql('enqsales_bi', con, index=False)
    con.execute('CREATE INDEX i3 ON enqsales_bi (doc_date, loc_id)')
    # bipos_view_bi 只給日報 SA Care 數量用（qty、vip_id）；毛利要的 unit_price／unit_cost 匯出檔沒有
    con.execute('CREATE VIEW bipos_view_bi AS SELECT *, stk_qty AS qty, NULL AS vip_id FROM enqsales_bi')
    _state['db'] = con
    return con


_TO_DATE = re.compile(r"TO_DATE\(\s*'(\d{4}-\d{2}-\d{2})'\s*,\s*'yyyy-mm-dd'\s*\)", re.I)
_TO_CHAR = re.compile(r"to_char\(\s*([\w.]+)\s*,\s*'YYYY-MM-DD'\s*\)", re.I)
_SHOPS = re.compile(r"shop_id\s+IN\s*\(([^)]*)\)", re.I)


def epb(sql, max_rows=10000):
    """warranty_report_all.epb 的替身：同一句 Oracle SQL 在 SQLite 上跑，回傳格式一樣（大寫欄名、字串值）。"""
    dates = _TO_DATE.findall(sql)
    if dates:
        m = _SHOPS.search(sql)
        shops = [s.strip(" '") .zfill(3) for s in m.group(1).split(',')] if m else None
        hi = max(dates)
        if 'DOC_DATE<TO_DATE' in sql.replace(' ', '').upper():        # 「< 迄日+1」的寫法
            hi = (dt.date.fromisoformat(hi) - dt.timedelta(days=1)).isoformat()
        with _lock:                                    # files()／missing_days 也共用 _state
            check_covered(min(dates), hi, shops)
    q = _TO_CHAR.sub(r'substr(\1,1,10)', _TO_DATE.sub(r"'\1'", sql))
    q = re.sub(r'\bnvl\(', 'coalesce(', q, flags=re.I)
    with _lock:
        cur = _db().execute(q)
        cols = [c[0].split('.')[-1].upper() for c in cur.description]
        rows = cur.fetchmany(max_rows)
    return [{k: '' if v is None else str(v) for k, v in zip(cols, r)} for r in rows]


def run_epb_df(sql):
    """目標分配_填業績.run_epb 的替身：回 DataFrame（大寫欄名、字串值）；沒資料回 None，同原本。"""
    rows = epb(sql, max_rows=10 ** 9)
    return pd.DataFrame(rows, dtype=str) if rows else None


def covered_until():
    """13 店都連續涵蓋到的最後一天(date)。"""
    with _lock:
        cov = X.coverage(files())
    return min(cov.get(s, dt.date(2000, 1, 1)) for s in ALL)


def clip_end(d2):
    """「不含」的迄日 'YYYY-MM-DD' → 不超過匯出檔涵蓋的隔天（進行中的月份只算到最後匯出的那天）。"""
    return min(str(d2)[:10], (covered_until() + dt.timedelta(days=1)).isoformat())


def _patch_engine(eng):
    def load_from_epb(start_date, end_date, store_codes=None, org_id='01'):
        check_covered(start_date, end_date, store_codes)
        return X.load(files(), start_date, end_date, store_codes)

    def load_txn_from_epb(start_date, end_date, store_codes, org_id='01'):
        return load_from_epb(start_date, end_date, store_codes).attrs['txn']

    # 機種週別台數的新機列名原本查 EPB stkcat6；改查 11/17 前 EPB 版週報收集的對照表，查不到由引擎退回品名
    import json
    names = json.loads((Path(__file__).with_name('cat6_names.json')).read_text(encoding='utf-8'))

    def _cat6_names(ids):
        return {float(i): names[str(int(i))] for i in ids if i == i and str(int(i)) in names}

    eng.load_from_epb, eng.load_txn_from_epb, eng._cat6_names = load_from_epb, load_txn_from_epb, _cat6_names
    return eng


def enable():
    """開啟匯出檔模式。要在 import warranty_report_all／week_facts 的程式開始查詢前呼叫。"""
    if _state.get('on'):
        return
    _guard()
    import warranty_report_all as W
    W.epb = epb
    import week_facts as WF
    orig = WF.load_engine
    WF.load_engine = lambda region: _patch_engine(orig(region))
    _state['on'] = True
