# -*- coding: utf-8 -*-
"""日報盲測的追加題材（2026-12-04 使用者：「兩批都加」）。每個函式回傳 {區: (facts, 表格文字)}，沒資料就空字串。

第一批（規則本來就允許）：喇叭年度、ARpedia、夥伴人數（ACPP+ 個人搭售）
第二批（實寄寫過，12/4 放行）：零搭售（同單近似）、教育價、MySetup 提交率
EPB 一律走 warranty_report_all.epb（mini 是 EPB_OFFLINE＝匯出檔 SQLite），不另開連線。
"""
import datetime as dt
import glob
import math
import os
import re
from collections import defaultdict
from pathlib import Path

import openpyxl

import daily_facts as DF
import factcheck as fc

SCRIPTS = Path(__file__).resolve().parent.parent
ARCHIVE = SCRIPTS / '信件追蹤' / 'archive'
CODE2NAME = {c: n for st in DF.STORES.values() for c, n in st.items()}
SHOP_IN = ','.join(f"'{c}'" for c in CODE2NAME)
QTY = ("SUM(CASE WHEN l.trans_type IN ('A','H') THEN l.stk_qty ELSE -abs(l.stk_qty) END) units")
AMT = ("SUM(CASE WHEN l.trans_type IN ('A','H') THEN l.line_total_net+l.line_tax "
       "ELSE -abs(l.line_total_net+l.line_tax) END) amt")
HOST4 = {'4001': 'CPU', '4002': 'CPU', '4004': 'iPhone', '4005': 'iPad', '4006': 'iPad', '4041': 'iPad', '4038': 'Watch'}
CATS = ['CPU', 'iPhone', 'iPad', 'Watch', 'AirPods']


def _d(day):
    return dt.date(int(day[:4]), int(day[4:6]), int(day[6:]))


def _periods(day):
    """本週（週日起；跨月那週也照週日起）、上週同期、月累、上月同期。"""
    d = _d(day)
    w0 = d - dt.timedelta(days=(d.weekday() + 1) % 7)
    m0 = d.replace(day=1)
    lm_end = m0 - dt.timedelta(days=1)
    lm0 = lm_end.replace(day=1)
    return {'本週': (w0, d), '上週同期': (w0 - dt.timedelta(days=7), d - dt.timedelta(days=7)),
            '月累': (m0, d), '上月同期': (lm0, lm0 + dt.timedelta(days=min(d.day, lm_end.day) - 1))}


def _cond(a, b):
    return (f"l.org_id='01' AND l.shop_id IN ({SHOP_IN}) AND l.doc_date>=TO_DATE('{a:%Y-%m-%d}','yyyy-mm-dd') "
            f"AND l.doc_date<=TO_DATE('{b:%Y-%m-%d}','yyyy-mm-dd') AND l.trans_type IN ('A','E','H')")


def _epb(sql):
    import warranty_report_all as W
    return W.epb(sql, max_rows=200000)


def _code(r):
    try:
        return f"{int(r['SHOP_ID']):03d}"
    except (KeyError, ValueError):
        return None


def _by_shop(sql, col='UNITS'):
    out = defaultdict(float)
    for r in _epb(sql):
        c = _code(r)
        if c in CODE2NAME:
            out[c] += float(r.get(col) or 0)
    return out


def _host_units(a, b):
    """{店碼: {品類: 台數}}，排認證機；AirPods＝cat3 3002、排 EarPods（同保固圖口徑）。"""
    out = defaultdict(lambda: defaultdict(float))
    for r in _epb(f"SELECT l.shop_id, l.cat4_id, {QTY} FROM poslinev_bi l WHERE {_cond(a, b)} AND l.cat2_id<>'2029' "
                  f"AND l.cat4_id IN ('4001','4002','4004','4005','4006','4041','4038') GROUP BY l.shop_id, l.cat4_id"):
        c, cat = _code(r), HOST4.get(str(r.get('CAT4_ID') or '').strip())
        if c in CODE2NAME and cat:
            out[c][cat] += float(r.get('UNITS') or 0)
    for c, v in _by_shop(f"SELECT l.shop_id, {QTY} FROM poslinev_bi l WHERE {_cond(a, b)} AND l.cat2_id<>'2029' "
                         f"AND l.cat4_id='4014' AND l.cat6_id<>'6070' AND l.cat3_id='3002' GROUP BY l.shop_id").items():
        out[c]['AirPods'] += v
    return out


def _pct(a, b):
    return f'{a / b:.1%}' if b else '—'


# ---------------------------------------------------------------- 喇叭年度
def _music_file(day):
    """DSS「每日門市音頻金額報表」dailyMusicReport_日期.xlsx：信件備份另存在 日報附件/日期/；MUSIC_REPORT_DIR 可另指資料夾。"""
    cands = [ARCHIVE / '日報附件' / day / f'dailyMusicReport_{day}.xlsx']
    if os.environ.get('MUSIC_REPORT_DIR'):
        cands += [Path(p) for p in glob.glob(os.path.join(os.environ['MUSIC_REPORT_DIR'], '**', f'dailyMusicReport_{day}.xlsx'),
                                            recursive=True)]
    return next((p for p in cands if p.exists()), None)


def speaker_facts(day):
    """年累／年度目標／達成率＝喇叭報表本身（report 分頁 C 欄目標、data＝年累、data2＝當日；report 公式沒快取值，自己算）。
    本週 vs 上週同期＝匯出檔 cat4 4013 全品牌含稅（12/3 當日 13 店對報表 data2 逐店一致；年累匯出檔偏低，不用）。"""
    p = _music_file(day)
    if not p:
        raise FileNotFoundError(f'沒有 dailyMusicReport_{day}.xlsx（信件備份 日報附件/{day}/）')
    wb = openpyxl.load_workbook(p, data_only=True)
    tgt = {str(r[0]).zfill(3): float(r[2] or 0) for r in wb['report'].iter_rows(min_row=4, values_only=True)
           if r[0] and re.fullmatch(r'\d{1,3}', str(r[0]))}
    ytd = {str(r[0]).zfill(3): float(r[1] or 0) for r in wb['data'].iter_rows(min_row=2, values_only=True) if r[0]}
    today = {str(r[0]).zfill(3): float(r[1] or 0) for r in wb['data2'].iter_rows(min_row=2, values_only=True) if r[0]}
    d = _d(day)
    should = (d - d.replace(month=1, day=1)).days / 365          # 報表「應達成」＝date!C1/365（C1＝日期−1/1）
    per = _periods(day)
    wk = {k: _by_shop(f"SELECT l.shop_id, {AMT} FROM poslinev_bi l WHERE {_cond(*per[k])} AND l.cat4_id='4013' "
                      f"GROUP BY l.shop_id", 'AMT') for k in ('本週', '上週同期')}
    src = f'DSS 每日門市音頻金額報表 {p.name}'
    src_w = 'EPB 匯出檔 poslinev_bi cat4=4013 全品牌含稅'
    out = {}
    for region, st in DF.STORES.items():
        facts = [fc.fact(should, 'rate', '', f'{region} 喇叭年度應達成', src=f'{src} 應達成＝{(d - d.replace(month=1, day=1)).days}/365')]
        rows, wrows = [], []
        tot = [0.0] * 5
        for code in list(st) + [region]:
            if code == region:
                y, t, td, w, lw = tot
                s, name = '', region
            else:
                y, t, td = ytd.get(code, 0), tgt.get(code, 0), today.get(code, 0)
                w, lw = wk['本週'].get(code, 0), wk['上週同期'].get(code, 0)
                tot = [a + b for a, b in zip(tot, (y, t, td, w, lw))]
                s = name = st[code]
            facts += [fc.fact(y, 'amt', s, f'{name} 喇叭年度累計', g='喇叭年累', src=src, p='年累'),
                      fc.fact(t, 'amt', s, f'{name} 喇叭年度目標', g='喇叭年累', src=src, p='目標'),
                      fc.fact(td, 'amt', s, f'{name} 喇叭今日金額', src=src),
                      fc.fact(w, 'amt', s, f'{name} 喇叭金額 本週', g='喇叭週', src=src_w, p='本週'),
                      fc.fact(lw, 'amt', s, f'{name} 喇叭金額 上週同期', g='喇叭週', src=src_w, p='上週')]
            if t:
                facts += [fc.fact(y / t, 'rate', s, f'{name} 喇叭年度達成率', src=f'{y:,.0f}/{t:,.0f}'),
                          fc.fact(max(t - y, 0), 'amt', s, f'{name} 喇叭年度還差', src=f'{t:,.0f}−{y:,.0f}')]
            rows.append(f'{name} {y:,.0f}/{t:,.0f}/{_pct(y, t)}/今日 {td:,.0f}')
            wrows.append(f'{name} {w:,.0f}／{lw:,.0f}')
        text = (f'# 喇叭（Speaker）年度進度（DSS 音頻報表；報表的「應達成」＝{should:.1%}）\n'
                f'  年累/年度目標/達成率/今日：' + '；'.join(rows) + '\n'
                f'  本週 {per["本週"][0]:%m/%d}～{d:%m/%d}／上週同期（匯出檔 cat4 4013 含稅）：' + '；'.join(wrows))
        out[region] = (facts, text)
    return out


# ---------------------------------------------------------------- ARpedia
def arpedia_facts(day):
    """ARpedia＝brand_id 496 淨數量（同 ARpedia 日報）；搭 iPad 比＝ARpedia ÷ iPad 台數（Yuni 實寄寫法）。"""
    per = _periods(day)
    arp = {k: _by_shop(f"SELECT l.shop_id, {QTY} FROM poslinev_bi l WHERE {_cond(a, b)} AND l.brand_id='496' "
                       f"GROUP BY l.shop_id") for k, (a, b) in per.items()}
    ipad = {k: _by_shop(f"SELECT l.shop_id, {QTY} FROM poslinev_bi l WHERE {_cond(a, b)} AND l.cat2_id<>'2029' "
                        f"AND l.cat4_id IN ('4005','4006','4041') GROUP BY l.shop_id") for k, (a, b) in per.items()}
    rng = {k: f'{a:%m/%d}～{b:%m/%d}' for k, (a, b) in per.items()}
    src = 'EPB poslinev_bi brand_id=496（ARpedia）；iPad＝cat4 4005/4006/4041 排認證機'
    out = {}
    for region, st in DF.STORES.items():
        facts, lines = [], [f'# ARpedia（期間：' + '、'.join(f'{k} {v}' for k, v in rng.items()) + '；搭 iPad 比＝ARpedia 套數÷iPad 台數）']
        for k in per:
            cells, zero = [], []
            ta = ti = 0
            for code in list(st) + [region]:
                if code == region:
                    a, i, s, name = ta, ti, '', region
                else:
                    a, i = arp[k].get(code, 0), ipad[k].get(code, 0)
                    ta, ti = ta + a, ti + i
                    s = name = st[code]
                    if a <= 0 and k == '本週':
                        zero.append(name)
                p = '上週' if k == '上週同期' else k
                facts += [fc.fact(a, 'cnt', s, f'{name} ARpedia 套數 {k}', g='ARpedia套數', src=f'{src} {rng[k]}', p=p),
                          fc.fact(i, 'cnt', s, f'{name} iPad 台數 {k}', src=f'{src} {rng[k]}')]
                if i:
                    facts.append(fc.fact(a / i, 'rate', s, f'{name} ARpedia 搭 iPad 比 {k}', g='ARpedia搭比',
                                         src=f'{a:.0f}/{i:.0f}', p=p))
                cells.append(f'{name} {a:.0f}/{i:.0f}/{_pct(a, i)}')
            lines.append(f'  {k}（ARpedia/iPad/搭比）：' + '；'.join(cells))
            if zero:
                lines.append(f'  本週 ARpedia 尚未開張：{"、".join(zero)}')
        out[region] = (facts, '\n'.join(lines))
    return out


# ---------------------------------------------------------------- 夥伴人數（ACPP+ 個人）
def _acpp_cat(name):
    n = (name or '').lower()
    if any(k in n for k in ('macbook', 'mac mini', 'imac', 'mac studio')):
        return 'CPU'
    for k, c in (('iphone', 'iPhone'), ('ipad', 'iPad'), ('watch', 'Watch'), ('airpods', 'AirPods')):
        if k in n:
            return c
    return None


def person_facts(day, targets):
    """月累各店夥伴 ACPP+ 搭售：有銷售人數、達標／未達人數（只講人數不講姓名，規則 6）。
    口徑＝warranty_monthly_person（emp_id1、排認證機、只算 ACPP+、排 SA999）；targets＝{品類: 目標率}。"""
    a, b = _periods(day)['月累']
    host = defaultdict(lambda: defaultdict(float))       # (店碼, 員編) → 品類 → 台數
    acpp = defaultdict(lambda: defaultdict(float))
    for r in _epb(f"SELECT l.shop_id, l.emp_id1, l.cat4_id, {QTY} FROM poslinev_bi l WHERE {_cond(a, b)} "
                  f"AND l.cat2_id<>'2029' AND l.cat4_id IN ('4001','4002','4004','4005','4006','4041','4038') "
                  f"GROUP BY l.shop_id, l.emp_id1, l.cat4_id"):
        c, cat = _code(r), HOST4.get(str(r.get('CAT4_ID') or '').strip())
        if c in CODE2NAME and cat:
            host[(c, (r.get('EMP_ID1') or '').strip())][cat] += float(r.get('UNITS') or 0)
    for r in _epb(f"SELECT l.shop_id, l.emp_id1, {QTY} FROM poslinev_bi l WHERE {_cond(a, b)} AND l.cat2_id<>'2029' "
                  f"AND l.cat4_id='4014' AND l.cat6_id<>'6070' AND l.cat3_id='3002' GROUP BY l.shop_id, l.emp_id1"):
        c = _code(r)
        if c in CODE2NAME:
            host[(c, (r.get('EMP_ID1') or '').strip())]['AirPods'] += float(r.get('UNITS') or 0)
    for r in _epb(f"SELECT l.shop_id, l.emp_id1, l.name, {QTY} FROM poslinev_bi l WHERE {_cond(a, b)} AND l.cat3_id='3032' "
                  f"GROUP BY l.shop_id, l.emp_id1, l.name"):
        c, cat = _code(r), _acpp_cat(r.get('NAME'))
        if c in CODE2NAME and cat:
            acpp[(c, (r.get('EMP_ID1') or '').strip())][cat] += float(r.get('UNITS') or 0)
    src = f'EPB poslinev_bi 依 emp_id1（warranty_monthly_person 口徑：排認證機、只算 ACPP+、排 SA999）{a:%m/%d}～{b:%m/%d}'
    out = {}
    for region, st in DF.STORES.items():
        facts, lines = [], [f'# 夥伴 ACPP+ 個人搭售（月累 {a:%m/%d}～{b:%m/%d}；有銷售＝該品類淨台數 ≥1；'
                            '只能寫人數，不能寫姓名或員編；台數 3 台以上掛零才算「掛零」）']
        for cat in CATS:
            t = targets[cat]
            cells = []
            for code, name in st.items():
                ppl = [(host[k][cat], acpp[k][cat]) for k in host if k[0] == code and k[1] and k[1] != 'SA999'
                       and host[k][cat] >= 1]
                if len(ppl) < 3:                          # 店內少於 3 人有賣，不構成「夥伴落差」題
                    continue
                hit = sum(1 for n, ap in ppl if ap / n >= t - 1e-9)
                miss = len(ppl) - hit
                zero = sum(1 for n, ap in ppl if n >= 3 and ap <= 0)
                lab = f'{name} {cat} ACPP+ 夥伴'
                facts += [fc.fact(len(ppl), 'cnt', name, f'{lab} 有銷售人數', src=src),
                          fc.fact(hit, 'cnt', name, f'{lab} 達標({t:.0%})人數', src=src),
                          fc.fact(miss, 'cnt', name, f'{lab} 未達標({t:.0%})人數', src=src)]
                if zero:
                    facts.append(fc.fact(zero, 'cnt', name, f'{lab} 3台以上掛零人數', src=src))
                cells.append(f'{name} {len(ppl)}人：達標 {hit}／未達 {miss}' + (f'／3台以上掛零 {zero}' if zero else ''))
            if cells:
                lines.append(f'  【{cat}】目標 {t:.0%}：' + '；'.join(cells))
        out[region] = (facts, '\n'.join(lines) if len(lines) > 1 else '')
    return out


# ---------------------------------------------------------------- 零搭售（同單近似）
def zero_facts(day):
    """主機零搭售佔比，同單近似 DSS：只看銷售／尾款單（不扣退貨），一張單的 3PP（cat3 3003）配件歸單行金額最高的主機品類，
    該品類同單多台只有 1 台算搭售。匯出檔沒有會員編號與原價 → 做不到 DSS 的同客戶跨單搭售，數字會比 DSS 略高。"""
    per = _periods(day)
    out_rows = {}
    for k in ('本週', '月累'):
        a, b = per[k]
        docs = defaultdict(lambda: {'h': defaultdict(float), 'amt': defaultdict(float), 'acc': 0.0, 'shop': None})
        for r in _epb(f"SELECT l.shop_id, l.doc_id, l.cat2_id, l.cat3_id, l.cat4_id, l.cat6_id, l.stk_qty, "
                      f"l.line_total_net+l.line_tax amt FROM poslinev_bi l WHERE l.org_id='01' AND l.shop_id IN ({SHOP_IN}) "
                      f"AND l.doc_date>=TO_DATE('{a:%Y-%m-%d}','yyyy-mm-dd') AND l.doc_date<=TO_DATE('{b:%Y-%m-%d}','yyyy-mm-dd') "
                      f"AND l.trans_type IN ('A','H') AND l.cat3_id IN ('3001','3002','3003')"):
            c = _code(r)
            if c not in CODE2NAME:
                continue
            dd = docs[(c, r['DOC_ID'].strip())]
            dd['shop'] = c
            c3, c4 = r.get('CAT3_ID', '').strip(), r.get('CAT4_ID', '').strip()
            q, amt = float(r.get('STK_QTY') or 0), abs(float(r.get('AMT') or 0))
            if c3 == '3003':
                dd['acc'] += q
                continue
            if r.get('CAT2_ID', '').strip() == '2029':
                continue
            cat = HOST4.get(c4) if c3 == '3001' else ('AirPods' if c4 == '4014' and r.get('CAT6_ID', '').strip() != '6070' else None)
            if cat:
                dd['h'][cat] += q
                dd['amt'][cat] = max(dd['amt'][cat], amt)
        tot = defaultdict(lambda: [0.0, 0.0])            # (店碼, 品類) → [台數, 零搭售台數]
        for dd in docs.values():
            if not dd['h']:
                continue
            win = None
            if dd['acc'] > 0:                             # 金額平手（尾款單淨額 0）依 CPU>iPhone>iPad>Watch>AirPods
                win = max(dd['h'], key=lambda x: (dd['amt'][x], -CATS.index(x)))
            for cat, n in dd['h'].items():
                if n <= 0:
                    continue
                t = tot[(dd['shop'], cat)]
                t[0] += n
                t[1] += n - (1 if cat == win else 0)
        out_rows[k] = tot
    src = 'EPB poslinev_bi 銷售＋尾款單，同單近似 DSS（不含跨單、不扣退貨）'
    out = {}
    for region, st in DF.STORES.items():
        facts, lines = [], ['# 主機零搭售佔比（同單近似 DSS，會比 DSS 800AB 略高：只能拿來比門市高低和本週／月累，'
                            '不要寫成 DSS 的正式數字，寫「零搭售佔比約 X%」）']
        for cat in CATS:
            cells = []
            for k, tot in out_rows.items():
                rn = rz = 0.0
                part = []
                for code, name in list(st.items()) + [(region, region)]:
                    n, z = (rn, rz) if code == region else tot.get((code, cat), (0, 0))
                    if code != region:
                        rn, rz = rn + n, rz + z
                    if n < 1:
                        continue
                    s = '' if code == region else name
                    facts += [fc.fact(n, 'cnt', s, f'{name} {cat} 銷售台數(零搭售分母) {k}', src=src),
                              fc.fact(z, 'cnt', s, f'{name} {cat} 零搭售台數 {k}', g=f'{cat}零搭售台數', src=src, p=k),
                              fc.fact(z / n, 'rate', s, f'{name} {cat} 零搭售佔比 {k}', g=f'{cat}零搭售', src=f'{z:.0f}/{n:.0f}', p=k)]
                    part.append(f'{name} {z:.0f}/{n:.0f}/{_pct(z, n)}')
                cells.append(f'{k}：' + '；'.join(part))
            lines.append(f'  【{cat}】零搭售/台數/佔比　' + '｜'.join(cells))
        out[region] = (facts, '\n'.join(lines))
    return out


# ---------------------------------------------------------------- 教育價
def edu_facts(day):
    """教育價台數＝同單含 99200202／99200203 的 Mac／iPad 台數（warranty_report_all.query_edu_units，排認證機）；
    佔比＝÷該品類總台數。月累 vs 去年同期；各區 edu_excl 的店（沒有教育價業務）不列。"""
    import warranty_report_all as W
    d = _d(day)
    ly = d.replace(year=d.year - 1, day=min(d.day, 28)) if (d.month, d.day) == (2, 29) else d.replace(year=d.year - 1)
    per = {'月累': (d.replace(day=1), d), '去年同期': (ly.replace(day=1), ly)}
    out = {}
    for region, cfg in W.REGIONS.items():
        st = DF.STORES[region]
        excl = {fc.STORE_ALIAS.get(x, x) for x in cfg.get('edu_excl', ())}
        facts, lines = [], [f'# 教育價（Mac／iPad；同單含教育價 SKU 的台數，佔比＝÷該品類總台數；月累 {d:%m}/01～{d:%m/%d} vs 去年同一段）']
        data = {}
        for k, (a, b) in per.items():
            edu = W.query_edu_units(cfg, a.isoformat(), b.isoformat())
            hu = _host_units(a, b)
            data[k] = (edu, hu)
        for cat, key in (('CPU', 'mac'), ('iPad', 'ipad')):
            cells = []
            for k, (edu, hu) in data.items():
                re_, rh = 0.0, 0.0
                part = []
                for code, name in list(st.items()) + [(region, region)]:
                    if code == region:
                        e, h = re_, rh
                    else:
                        if name in excl:
                            continue
                        e, h = float(edu[key].get(str(int(code)), 0)), hu.get(code, {}).get(cat, 0)
                        re_, rh = re_ + e, rh + h
                    s = '' if code == region else name
                    src = f'warranty_report_all.query_edu_units {k}'
                    facts.append(fc.fact(e, 'cnt', s, f'{name} {cat} 教育價台數 {k}', g=f'{cat}教育價台數',
                                         src=src, p='本月累計' if k == '月累' else '去年同期'))
                    if h:
                        facts.append(fc.fact(e / h, 'rate', s, f'{name} {cat} 教育價佔比 {k}', src=f'{e:.0f}/{h:.0f}'))
                    part.append(f'{name} {e:.0f}/{h:.0f}/{_pct(e, h)}')
                cells.append(f'{k}：' + '；'.join(part))
            lines.append(f'  【{cat}】教育價台數/總台數/佔比　' + '｜'.join(cells))
        out[region] = (facts, '\n'.join(lines))
    return out


# ---------------------------------------------------------------- MySetup
def _mysetup_files(lo, hi):
    """信件備份 archive/附件/<key>/Personal Setup_YYYY-MM-DD_YYYY-MM-DD.xlsx → {日期: 檔}（同日重寄只取一份）。"""
    out = {}
    for p in sorted(glob.glob(str(ARCHIVE / '附件' / '*' / 'Personal Setup_*.xlsx'))):
        m = re.search(r'Personal Setup_(\d{4}-\d{2}-\d{2})_\1\.xlsx$', p)
        if m and lo <= dt.date.fromisoformat(m.group(1)) <= hi:
            out.setdefault(m.group(1), p)
    return out


def _mysetup_count(path, kw):
    """同 warranty_report_all.scan_mysetup：各分頁 POS Name 含門市關鍵字就算一筆。"""
    cnt = defaultdict(int)
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    for ws in wb.worksheets:
        col = None
        for i, row in enumerate(ws.iter_rows(values_only=True)):
            if i == 0:
                hdr = [str(v).strip() if v else '' for v in row]
                if 'POS Name' not in hdr:
                    break
                col = hdr.index('POS Name')
                continue
            pos = str(row[col] or '')
            for store, k in kw.items():
                if k in pos:
                    cnt[store] += 1
                    break
    wb.close()
    return cnt


def mysetup_facts(day):
    """MySetup 提交率＝提交數 ÷ 主機台數（Mac＋iPhone＋iPad＋Watch，排認證機，不含 AirPods）；只算 mysetup_part 的店。"""
    import warranty_report_all as W
    per = {k: v for k, v in _periods(day).items() if k in ('本週', '月累')}
    a_all = min(a for a, _ in per.values())
    files = _mysetup_files(a_all, _d(day))
    d0 = _d(day)
    if d0.isoformat() not in files:
        raise FileNotFoundError(f'信件備份沒有 {d0} 的 Personal Setup 附件')
    counts = {dd: None for dd in files}
    out = {}
    for region, cfg in W.REGIONS.items():
        kw = cfg['mysetup_kw']
        st = DF.STORES[region]
        name_of = {n: fc.STORE_ALIAS.get(n, n) for n in kw}
        facts, lines = [], ['# MySetup 提交率（Apple Personal Setup 信件附件；提交數÷主機台數，主機＝Mac＋iPhone＋iPad＋Watch 排認證機；'
                            f'只有 {"、".join(name_of.values())} 要做）']
        for k, (a, b) in per.items():
            sub = defaultdict(int)
            for dd, p in files.items():
                if a <= dt.date.fromisoformat(dd) <= b:
                    if counts[dd] is None:
                        counts[dd] = _mysetup_count(p, {**W.REGIONS['北一區']['mysetup_kw'], **W.REGIONS['北二區']['mysetup_kw']})
                    for s, v in counts[dd].items():
                        sub[s] += v
            hu = _host_units(a, b)
            code_of = {n: c for c, n in st.items()}
            rs = rh = 0.0
            cells = []
            src = f'Personal Setup 信件附件 {a:%m/%d}～{b:%m/%d}（{sum(1 for dd in files if a <= dt.date.fromisoformat(dd) <= b)} 天）'
            for raw in list(kw) + [region]:
                if raw == region:
                    s_, h, s, name = rs, rh, '', region
                else:
                    name = name_of[raw]
                    hh = hu.get(code_of.get(name), {})
                    s_, h = float(sub.get(raw, 0)), sum(hh.get(c, 0) for c in ('CPU', 'iPhone', 'iPad', 'Watch'))
                    rs, rh, s = rs + s_, rh + h, name
                facts += [fc.fact(s_, 'cnt', s, f'{name} MySetup 提交數 {k}', src=src),
                          fc.fact(h, 'cnt', s, f'{name} MySetup 分母主機台數 {k}', src=src)]
                if h:
                    facts.append(fc.fact(s_ / h, 'rate', s, f'{name} MySetup 提交率 {k}', g='MySetup提交率',
                                         src=f'{s_:.0f}/{h:.0f}', p=k))
                cells.append(f'{name} {s_:.0f}/{h:.0f}/{_pct(s_, h)}')
            lines.append(f'  {k} {a:%m/%d}～{b:%m/%d}（提交/主機/提交率）：' + '；'.join(cells))
        out[region] = (facts, '\n'.join(lines))
    return out
