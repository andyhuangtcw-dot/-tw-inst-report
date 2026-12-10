# -*- coding: utf-8 -*-
"""外資持有成本 × 目標價 × 回補潛力｜綜合排名（由 foreign_cost.html 移植）
計算 WATCHLIST（觀察名單）＋ tw_inst_daily 傳入的三大法人買超前 10 名（已去重）；被 tw_inst_daily.py 呼叫，產生 Excel 工作表與郵件表格。
"""
import datetime as dt
import pandas as pd

# 代號: (名稱, 2027 EPS 最低, EPS 最高, PE 最低, PE 最高)；目標價(最低) = EPS 最低 × PE 最低
WATCHLIST = {
    '2330': ('台積電', 145.34, 148.64, 18, 24), '2454': ('聯發科', 125.37, 132.18, 18, 25),
    '3017': ('奇鋐', 157.24, 173.39, 20, 28), '3443': ('創意', 80.98, 101.19, 30, 45),
    '3037': ('欣興', 29.27, 31.52, 20, 30), '3653': ('健策', 196.23, 196.23, 25, 35),
    '2383': ('台光電', 160.6, 204.85, 20, 30), '6223': ('旺矽', 105.2, 117.77, 30, 45),
    '1303': ('南亞', 17.25, 21.64, 15, 20), '2327': ('國巨', 30.7, 35.53, 15, 22),
    '2345': ('智邦', 107.53, 113.9, 18, 28), '3711': ('日月光投控', 28.44, 35.26, 15, 22),
    '2308': ('台達電', 62.5, 65.4, 20, 30), '2059': ('川湖', 500.02, 581.97, 18, 28),
    '8046': ('南電', 23.78, 54.37, 20, 30), '3189': ('景碩', 36.03, 42.41, 20, 30),
}
YEARS = 1                                        # 整體持股成本的計算期間（年）
ST_WIN = 60                                      # 短期外資成本天數
WEIGHTS = {'flow': 35, 'val': 25, 'st': 20, 'lt': 20}


def cl(v):
    return max(0.0, min(1.0, v))


def rebound_metrics(days, HR, sbl):
    n = len(days)
    if n < 5:
        return None
    net = [x['b'] - x['s'] for x in days]
    consec = 0
    for v in reversed(net):
        if v > 0: consec += 1
        else: break
    consec_sell = 0
    for v in reversed(net):
        if v < 0: consec_sell += 1
        else: break
    net5, net20 = sum(net[-5:]), sum(net[-20:])
    l3 = net[-3:]
    rising = len(l3) == 3 and l3[0] > 0 and l3[1] > l3[0] and l3[2] > l3[1]
    hrs = [HR.get(x['d']) for x in days]
    valid = [v for v in hrs if v is not None]
    hr_now = valid[-1] if valid else None
    last250 = [v for v in hrs[-250:] if v is not None]
    hr_max = max(last250) if last250 else None
    prev = [v for v in hrs[:-5] if v is not None]
    hr5 = prev[-1] if prev else None
    w = days[-60:]
    bq = sum(x['b'] for x in w)
    buy60 = sum(x['b'] * x['v'] for x in w) / bq if bq else None
    vol20 = sum(x['vol'] for x in days[-20:]) / min(20, n)
    sb = None
    s = sorted([x for x in (sbl or []) if x.get('SBLShortSalesCurrentDayBalance') is not None], key=lambda x: x['date'])
    if s:
        bal = float(s[-1]['SBLShortSalesCurrentDayBalance'])
        b5 = float(s[-6]['SBLShortSalesCurrentDayBalance']) if len(s) > 5 else None
        dtc = bal / vol20 if vol20 else None
        bal_sh = bal
        if dtc is not None and bal > 0 and dtc < 0.01:            # 單位為張時換算成股
            dtc *= 1000; bal_sh = bal * 1000
        sb = {'lots': bal_sh / 1000, 'chg5': bal / b5 - 1 if b5 else None, 'dtc': dtc}
    return dict(consec=consec, consec_sell=consec_sell, net5=net5 / 1000, net20=net20 / 1000, avg5=net5 / 5, avg20=net20 / min(20, n),
                rising=rising, hr_now=hr_now, hr_max=hr_max, hr5=hr5, buy60=buy60, sb=sb)


def rebound_score(m, close, upside):
    if not m:
        return None
    p = {'flow': min(m['consec'], 5) * 2 + (10 if m['net5'] > 0 else (5 if m['avg5'] > m['avg20'] else 0)),
         'hold': cl((m['hr_max'] - m['hr_now']) / 4) * 20 if m['hr_now'] is not None and m['hr_max'] is not None else None,
         'val': cl((upside + 0.1) / 0.5) * 20 if upside is not None else None}
    vs60 = close / m['buy60'] - 1 if m['buy60'] else None
    p['over'] = cl((vs60 + 0.2) / 0.2) * 20 if vs60 is not None else None
    sb = m['sb']
    p['short'] = (cl((sb['dtc'] or 0) / 3) * 10 + (0 if sb['chg5'] is None else 10 if sb['chg5'] < 0 else 5 if sb['chg5'] < 0.05 else 0)) if sb else None
    ks = [k for k in p if p[k] is not None]
    total = sum(p[k] for k in ks) / (len(ks) * 20) * 100 if ks else None
    sig = [f"連{m['consec']}日買超" if m['consec'] >= 3 else None, '買超放大' if m['rising'] else None,
           '借券下降' if sb and sb['chg5'] is not None and sb['chg5'] < 0 else None,
           '持股回升' if m['hr_now'] is not None and m['hr5'] is not None and m['hr_now'] > m['hr5'] else None]
    return {'p': p, 'total': total, 'sig': [x for x in sig if x], 'vs60': vs60}


def short_term(days, n):
    d = days[-n:]
    pos = cost = 0.0
    for x in d:
        net = x['b'] - x['s']
        if net > 0:
            cost = (pos * cost + net * x['v']) / (pos + net); pos += net
        elif net < 0:
            pos += net
            if pos <= 0: pos = cost = 0.0
    c = d[-1]['c']
    return {'cost': cost if pos > 0 else None, 'pnl': c / cost - 1 if pos > 0 else None}


def compute(sid, name, src, px, inst, sh, sbl, req_start):
    f = {}
    for x in inst:
        if x.get('name') in ('Foreign_Investor', 'Foreign_Dealer_Self'):
            o = f.setdefault(x['date'], [0.0, 0.0]); o[0] += float(x.get('buy') or 0); o[1] += float(x.get('sell') or 0)
    H, HR = {}, {}
    for x in sh:
        if x.get('ForeignInvestmentShares') is not None:
            H[x['date']] = float(x['ForeignInvestmentShares']); HR[x['date']] = float(x['ForeignInvestmentSharesRatio'])
    days = sorted([{'d': p['date'], 'c': float(p['close']), 'v': p['Trading_money'] / p['Trading_Volume'], 'vol': float(p['Trading_Volume']),
                    'b': f.get(p['date'], [0, 0])[0], 's': f.get(p['date'], [0, 0])[1], 'h': H.get(p['date'])}
                   for p in px if (p.get('Trading_Volume') or 0) > 0 and (p.get('close') or 0) > 0], key=lambda x: x['d'])
    if not days:
        return None
    rb = rebound_metrics(days, HR, sbl)
    st = short_term(days, ST_WIN)
    win = [x for x in days if x['d'] >= req_start] or days
    # A. 整體持股成本：期初部位 = 實際外資持股、成本 = 期初當日均價；持股增加按當日均價攤入，減少只扣部位
    first = next((x for x in win if x['h'] is not None), None)
    all_cost = hold = None
    if first:
        pos, cost, prev, started = first['h'], first['v'], first['h'], False
        for x in win:
            if x is first:
                started = True; continue
            if not started: continue
            delta = x['h'] - prev if x['h'] is not None and prev is not None else x['b'] - x['s']
            if delta > 0:
                cost = (pos * cost + delta * x['v']) / (pos + delta); pos += delta
            elif delta < 0:
                pos = max(0.0, pos + delta)
            if x['h'] is not None: prev = x['h']
        all_cost, hold = (cost if pos > 0 else None), pos / 1000
    bq = sum(x['b'] for x in win); sq = sum(x['s'] for x in win)
    last = win[-1]
    hr = next((HR[x['d']] for x in reversed(win) if x['d'] in HR), None)
    ev = WATCHLIST.get(sid)                                               # 非觀察名單沒有 EPS／本益比假設 → 不算目標價與估值分
    tgt, tgt_hi = (ev[1] * ev[3], ev[2] * ev[4]) if ev else (None, None)
    upside = tgt / last['c'] - 1 if tgt else None
    all_pnl = last['c'] / all_cost - 1 if all_cost else None
    rs = rebound_score(rb, last['c'], upside)
    # 綜合分
    p = rs['p'] if rs else {}
    fk = [k for k in ('flow', 'hold', 'short') if p.get(k) is not None]
    s = {'flow': sum(p[k] for k in fk) / (len(fk) * 20) * 100 if fk else None,
         'val': cl((upside + 0.1) / 0.5) * 100 if upside is not None else None,
         'st': 60.0 if st['cost'] is None else cl((st['pnl'] + 0.2) / 0.2) * 100,
         'lt': cl(1 - all_pnl) * 100 if all_pnl is not None else None}
    ks = [k for k in s if s[k] is not None and WEIGHTS[k] > 0]
    total = sum(s[k] * WEIGHTS[k] for k in ks) / sum(WEIGHTS[k] for k in ks) if ks else None
    return {'代號': sid, '名稱': name, '來源': src, '綜合分': total, '評等': grade(total), '籌碼轉向': s['flow'], '估值': s['val'], '短期成本壓力': s['st'], '長期成本支撐': s['lt'],
            '回補潛力': rs['total'] if rs else None,
            '賣壓衰竭': p.get('flow'), '持股降幅': p.get('hold'), '估值折價': p.get('val'), '套牢壓力': p.get('over'), '空單回補': p.get('short'),
            '確認訊號': '、'.join(rs['sig']) if rs else '', '訊號數': len(rs['sig']) if rs else 0,
            '收盤': last['c'], '目標價(最低)': tgt, '目標價(最高)': tgt_hi, '距目標價%': upside * 100 if upside is not None else None,
            f'{ST_WIN}日外資成本': st['cost'], f'{ST_WIN}日損益%': st['pnl'] * 100 if st['pnl'] is not None else None,
            f'{YEARS}年整體成本': all_cost, '整體損益%': all_pnl * 100 if all_pnl is not None else None,
            '外資持股(張)': hold, '持股比率%': hr, '1年最高持股比率%': rb['hr_max'] if rb else None,
            '連買(+)/連賣(-)': (rb['consec'] or -rb['consec_sell']) if rb else None, '5日淨買(張)': rb['net5'] if rb else None, '20日淨買(張)': rb['net20'] if rb else None,
            '期間買進均價': sum(x['b'] * x['v'] for x in win) / bq if bq else None, '期間賣出均價': sum(x['s'] * x['v'] for x in win) / sq if sq else None,
            '距60日買進均價%': rs['vs60'] * 100 if rs and rs['vs60'] is not None else None,
            '借券5日變化%': rb['sb']['chg5'] * 100 if rb and rb['sb'] and rb['sb']['chg5'] is not None else None,
            '回補天數': rb['sb']['dtc'] if rb and rb['sb'] else None, '資料起日': win[0]['d']}


def grade(t):
    return '' if t is None else '優先觀察' if t >= 70 else '觀察' if t >= 50 else '暫緩'


def build(api, sleep=None, extra=None):
    """回傳 (排名 DataFrame, 錯誤清單)。api(params) 為 tw_inst_daily.api；
    extra = {代號: (名稱, 來源說明)}，例如三大法人買超前 10 名，與觀察名單重複的會合併來源"""
    today = dt.datetime.now(dt.timezone(dt.timedelta(hours=8))).date()
    req = (today - dt.timedelta(days=round(365.25 * YEARS))).isoformat()
    stocks = {sid: [v[0], ['觀察名單']] for sid, v in WATCHLIST.items()}
    for sid, (nm, src) in (extra or {}).items():
        stocks.setdefault(sid, [nm, []])[1].append(src)
    rows, errs = [], []
    for sid, (name, srcs) in stocks.items():
        try:
            q = lambda ds, start: api({'dataset': ds, 'data_id': sid, 'start_date': start, 'end_date': today.isoformat()})
            px = q('TaiwanStockPrice', req)
            inst = q('TaiwanStockInstitutionalInvestorsBuySell', req)
            try: sh = q('TaiwanStockShareholding', req)
            except Exception: sh = []                                     # noqa
            try: sbl = q('TaiwanDailyShortSaleBalances', str(today - dt.timedelta(days=60)))
            except Exception: sbl = []                                    # noqa
            r = compute(sid, name, '、'.join(srcs), px, inst, sh, sbl, req)
            rows.append(r) if r else errs.append(f'{sid} 無資料')
        except Exception as e:                                            # noqa
            errs.append(f'{sid}：{e}')
        if sleep: sleep(0.3)
    df = pd.DataFrame(rows)
    if len(df):
        df = df.sort_values('綜合分', ascending=False, na_position='last').reset_index(drop=True)
        df.insert(0, '排名', range(1, len(df) + 1))
        for c in df.columns:
            if df[c].dtype.kind == 'f':
                df[c] = df[c].round(1 if ('分' in c or '%' in c or c in ('籌碼轉向', '估值', '短期成本壓力', '長期成本支撐', '回補潛力', '回補天數', '賣壓衰竭', '持股降幅', '估值折價', '套牢壓力', '空單回補')) else 2)
        df['外資持股(張)'] = df['外資持股(張)'].round(0)
    return df, errs


NOTE = [
    f'整體持股成本：近 {YEARS} 年，期初部位＝當天外資實際持股、成本以期初當日均價計；之後持股增加按當日均價（成交金額÷成交股數）加權攤入，減少只扣部位、不改成本。',
    f'{ST_WIN}日外資成本：期初部位設為 0，只追蹤近 {ST_WIN} 日外資淨買進的部位；空白代表近期淨賣超、部位已出清。',
    '股票範圍：觀察名單（WATCHLIST）＋近 1/3/5/10/20 日三大法人買超金額前 10 名，重複的只算一次，「來源」欄列出入選原因。',
    '目標價(最低)＝2027 年 EPS 最低 × 本益比最低，只有觀察名單有 EPS／本益比假設；其他股票估值分不計入，綜合分以其餘三項重新加權。',
    f'綜合分＝籌碼轉向 {WEIGHTS["flow"]}、估值 {WEIGHTS["val"]}、短期成本壓力 {WEIGHTS["st"]}、長期成本支撐 {WEIGHTS["lt"]} 加權（各 0–100），缺資料的項目不計入。70+ 優先觀察、50–70 觀察、<50 暫緩。',
    '回補潛力（另見「外資回補潛力」工作表）：賣壓衰竭（連買天數×2，最多 10＋近 5 日淨買超 10；仍淨賣但 5 日均量小於 20 日均量給 5）、持股降幅（持股比率自 1 年高點降 4 個百分點給滿分）、估值折價（距目標價 −10%→0、+40%→滿分，僅觀察名單）、套牢壓力（收盤高於近 60 日外資買進均價給滿分，低 20% 為 0）、空單回補（借券餘額÷20 日均量 ≥3 日給 10＋借券 5 日下降給 10、持平給 5），各 0–20 換算 100 分，缺資料的項目不計入。確認訊號（連 3 日買超、買超放大、借券下降、持股回升）出現 2 個以上才代表回補可能已開始。',
    '外資含外資自營商。僅供研究參考，不構成投資建議。']


RB_COLS = ['代號', '名稱', '來源', '回補潛力', '確認訊號', '訊號數', '賣壓衰竭', '持股降幅', '估值折價', '套牢壓力', '空單回補', '連買(+)/連賣(-)', '5日淨買(張)', '20日淨買(張)',
           '持股比率%', '1年最高持股比率%', '距目標價%', '距60日買進均價%', '借券5日變化%', '回補天數', '收盤']


def rebound_table(df):
    """外資回補潛力排行：依回補潛力分數排序"""
    if not len(df):
        return df
    r = df[df['回補潛力'].notna()].sort_values(['回補潛力', '訊號數'], ascending=False)[RB_COLS].reset_index(drop=True)
    r.insert(0, '排名', range(1, len(r) + 1))
    r.insert(5, '評等', r['回補潛力'].map(grade))
    return r
