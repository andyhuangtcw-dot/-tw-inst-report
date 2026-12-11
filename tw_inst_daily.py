# -*- coding: utf-8 -*-
"""台股三大法人買賣超＋融資日報：抓 FinMind 全市場資料 → 產生 Excel → 用 Gmail 寄出
環境變數（放 GitHub Secrets）：FINMIND_TOKEN、GMAIL_USER、GMAIL_APP_PASSWORD、MAIL_TO（多個收件人用逗號分隔）
版本：2026-12-11（失敗寄通知信、額度用完自動等待、開頭印出 FinMind 帳號狀態）／2026-12-10b（外資成本改近 1 年＋60 日；範圍＝觀察名單＋各期間三大法人買超前 10 名）／2026-12-10（合併外資成本綜合排名）／2026-12-09（排程改一天三次、寄過即跳過）／2026-12-04b（修正：期間漲跌用前一交易日收盤、無成交沿用最近收盤、排除已下市、三大同買與連買需 ≥1 張）
"""
import os, io, sys, time, smtplib, datetime as dt
from email.message import EmailMessage
import requests
import pandas as pd
import foreign_cost as fc

API = 'https://api.finmindtrade.com/api/v4/data'
PERIODS = (1, 3, 5, 10, 20)
MARGIN_DAYS = 60            # 推估融資成本用的交易日數（越長越準，但 API 呼叫越多）
MARGIN_RATIO = 0.6          # 融資成數（上市櫃一般 6 成；個股若被降成數會有誤差）
CALL_LINE = 120             # 追繳線：2026/11/24 起由 130% 降為 120%
LOT = 1000                  # 1 張 = 1000 股；買賣超不到 1 張（零股）視為 0
TOKEN = os.environ.get('FINMIND_TOKEN', '').strip()
TW = dt.timezone(dt.timedelta(hours=8))


def api(params, tries=3, quota_wait_min=70):
    """2026-12-11：額度用完（402）會等額度恢復再繼續（最多 70 分鐘），不再 9 秒內就放棄；錯誤訊息保留 FinMind 原文"""
    params = dict(params, token=TOKEN)
    last, waited, i = None, 0, 0
    while i < tries:
        try:
            r = requests.get(API, params=params, timeout=60)
            try:
                j = r.json()
            except Exception:  # noqa
                j = {}
            if j.get('status') == 200 or isinstance(j.get('data'), list):
                return j.get('data') or []
            msg = str(j.get('msg') or f'HTTP {r.status_code}')
            if (r.status_code == 402 or j.get('status') == 402 or 'upper limit' in msg.lower()) and waited < quota_wait_min * 60:
                print(f'⏳ FinMind 額度用完（{msg}），60 秒後重試（已等 {waited // 60} 分）', flush=True)
                time.sleep(60)
                waited += 60
                continue                                                 # 等額度不算重試次數
            last = RuntimeError(f"FinMind {params.get('dataset')}：{msg}（HTTP {r.status_code}）")
        except Exception as e:  # noqa
            last = e
        i += 1
        time.sleep(3 * i)
    raise last


def finmind_user_info():
    """FinMind 帳號狀態（等級、每小時上限、這小時已用）；失敗回傳錯誤文字"""
    try:
        j = requests.get('https://api.web.finmindtrade.com/v2/user_info', params={'token': TOKEN}, timeout=30).json()
        keep = {k: j.get(k) for k in ('status', 'msg', 'level', 'level_title', 'api_request_limit', 'api_request_limit_hour', 'user_count') if k in j}
        return '、'.join(f'{k}={v}' for k, v in keep.items()) or str(j)[:200]
    except Exception as e:  # noqa
        return f'查詢失敗：{e}'


def send_fail_mail(err):
    """2026-12-11：日報跑失敗也寄一封通知（以前失敗就沒信，只能去 Actions 看）"""
    try:
        user, pw = os.environ['GMAIL_USER'], os.environ['GMAIL_APP_PASSWORD']
        to = [x.strip() for x in os.environ.get('MAIL_TO', user).split(',') if x.strip()]
        msg = EmailMessage()
        msg['Subject'] = f'❌ 台股三大法人日報失敗 {dt.datetime.now(TW):%Y-%m-%d %H:%M}'
        msg['From'], msg['To'] = user, ', '.join(to)
        msg.set_content(f'錯誤：{err}\n\nFinMind 帳號狀態：{finmind_user_info()}\n\n'
                        '常見原因：FinMind Token 過期或換過（更新 GitHub Secrets 的 FINMIND_TOKEN）、贊助方案到期（全市場一次抓的資料集需要贊助等級）、'
                        '這小時額度被其他程式用完、FinMind 主機維護。詳細紀錄見 GitHub → Actions。')
        with smtplib.SMTP_SSL('smtp.gmail.com', 465) as s:
            s.login(user, pw)
            s.send_message(msg)
        print('已寄出失敗通知')
    except Exception as e:  # noqa
        print('失敗通知也寄不出去：', e)


def trading_dates(n=20):
    end = dt.datetime.now(TW).date()
    rows = api({'dataset': 'TaiwanStockPrice', 'data_id': '2330', 'start_date': str(end - dt.timedelta(days=int(n * 1.6) + 30)), 'end_date': str(end)})
    return sorted({r['date'] for r in rows})[-n:]


def load(dataset, date):
    return api({'dataset': dataset, 'start_date': date, 'end_date': date})


def build_day(inst, px, date):
    rows = {}
    for r in inst:
        nm, net = str(r.get('name', '')), (r.get('buy') or 0) - (r.get('sell') or 0)
        a = rows.setdefault(r['stock_id'], [0.0, 0.0, 0.0])
        if 'Foreign' in nm or '外資' in nm:
            a[0] += net
        elif 'Investment_Trust' in nm or '投信' in nm:
            a[1] += net
        elif 'Dealer' in nm or '自營' in nm:
            a[2] += net
    df = pd.DataFrame([(k, *v) for k, v in rows.items()], columns=['id', 'f', 't', 'd'])
    p = px_frame(px)
    if len(p):
        df = df.merge(p[['id', 'close', 'vol']], on='id', how='left')
    else:
        df['close'], df['vol'] = None, None
    df['date'] = date
    return df


def px_frame(px):
    p = pd.DataFrame(px)
    if not len(p):
        return pd.DataFrame(columns=['id', 'close', 'vol', 'vwap'])
    p = p.rename(columns={'stock_id': 'id', 'Trading_Volume': 'vol'})
    p['close'] = pd.to_numeric(p['close'], errors='coerce')
    p.loc[p['close'] <= 0, 'close'] = float('nan')                     # 收盤記成 0（無成交）視為缺值
    p['vwap'] = (p['Trading_money'] / p['vol']).where(p['vol'] > 0, p['close'])
    return p[['id', 'close', 'vol', 'vwap']]


def margin_frame(rows, date):
    m = pd.DataFrame(rows)
    if not len(m):
        return pd.DataFrame()
    m = m.rename(columns={'stock_id': 'id', 'MarginPurchaseBuy': 'buy', 'MarginPurchaseSell': 'sell', 'MarginPurchaseCashRepayment': 'repay',
                          'MarginPurchaseYesterdayBalance': 'ybal', 'MarginPurchaseTodayBalance': 'bal', 'MarginPurchaseLimit': 'limit',
                          'ShortSaleTodayBalance': 'sbal', 'Note': 'note'})
    for c in ('buy', 'sell', 'repay', 'ybal', 'bal', 'limit', 'sbal'):
        m[c] = pd.to_numeric(m.get(c), errors='coerce').fillna(0)
    if 'note' not in m:
        m['note'] = ''
    m['date'] = date
    return m[['id', 'date', 'buy', 'sell', 'repay', 'ybal', 'bal', 'limit', 'sbal', 'note']]


def margin_metrics(M, P, dates):
    """每檔：融資餘額、各期間增減、使用率、估計融資成本與維持率（單位：張、元）"""
    if not len(M):
        return pd.DataFrame()
    X = M.merge(P, on=['id', 'date'], how='left').sort_values(['id', 'date'])
    out = []
    for sid, g in X.groupby('id', sort=False):
        g = g[g.close.notna()]
        if not len(g):
            continue
        # 平均成本法：期初餘額以第一天均價計；之後融資買進按當日均價攤入，賣出／現償只扣張數
        pos, cost = g.ybal.iloc[0], g.vwap.iloc[0]
        for b, v, bal in zip(g.buy, g.vwap, g.bal):
            if b > 0 and pd.notna(v):
                cost = (pos * cost + b * v) / (pos + b) if pos + b > 0 else v
            pos = bal
        last = g.iloc[-1]
        row = {'id': sid, 'm_bal': last.bal, 'm_amt': last.bal * 1000 * last.close / 1e8, 'm_limit': last.limit,
               'm_use': last.bal / last.limit * 100 if last.limit > 0 else float('nan'),
               'm_cost': cost if last.bal > 0 else float('nan'),
               'm_maint': last.close / (cost * MARGIN_RATIO) * 100 if last.bal > 0 and cost else float('nan'),
               's_bal': last.sbal, 'sm_ratio': last.sbal / last.bal * 100 if last.bal > 0 else float('nan'), 'm_note': str(last.note or '').strip()}
        bymd = dict(zip(g.date, g.ybal))
        for n in PERIODS:
            d0 = dates[-n] if n <= len(dates) else dates[0]
            yb = bymd.get(d0)
            row[f'm_chg{n}'] = last.bal - yb if yb is not None else float('nan')
            row[f'm_chg{n}_pct'] = (last.bal / yb - 1) * 100 if yb else float('nan')
        out.append(row)
    R = pd.DataFrame(out).set_index('id')
    R['m_risk'] = pd.cut(R.m_maint, [-1, CALL_LINE, 140, 160, 1e9], labels=['已破追繳線', '接近追繳', '偏低', '']).astype(str).replace('nan', '')
    return R


def aggregate(D, dates, all_dates, n, info, MM, C, last_trade):
    """C：收盤價矩陣（列=代號、欄=日期，無成交沿用前一個收盤）；last_trade：各檔最後成交日"""
    ds = dates[-n:]
    x = D[D.date.isin(ds)].drop(columns=['close'], errors='ignore')
    x = x.merge(C.stack().rename('close').reset_index(), on=['id', 'date'], how='left')
    for k in ('f', 't', 'd'):
        x[k + '_amt'] = x[k] * x.close
    g = x.groupby('id').agg(f=('f', 'sum'), t=('t', 'sum'), d=('d', 'sum'), f_amt=('f_amt', 'sum'), t_amt=('t_amt', 'sum'),
                            d_amt=('d_amt', 'sum'), vol=('vol', 'sum'))
    i0 = all_dates.index(ds[0])                                          # 期間漲跌 = 最新收盤 ÷ 期間前一交易日收盤 − 1
    last = C[dates[-1]].reindex(g.index)
    base = C[all_dates[i0 - 1]].reindex(g.index) if i0 >= 1 else pd.Series(float('nan'), index=g.index)
    g['close'] = last
    g['chg'] = ((last / base - 1) * 100).where(base > 0)
    lt = last_trade.reindex(g.index)
    g['px_note'] = lt.map(lambda v: '' if v == dates[-1] else ('近期無成交' if pd.isna(v) else f'最後成交 {v[5:]}'))
    g['tot'] = g.f + g.t + g.d
    g['tot_amt'] = g.f_amt + g.t_amt + g.d_amt
    g['pct_vol'] = g.tot / g.vol * 100
    # 連買天數（外資、投信）
    piv = {k: D.pivot_table(index='id', columns='date', values=k, aggfunc='sum').reindex(columns=dates) for k in ('f', 't')}
    for k, col in (('f', 'f_streak'), ('t', 't_streak')):
        m = (piv[k].fillna(0) >= LOT).iloc[:, ::-1]                    # 買超 ≥1 張才算一天
        g[col] = m.cumprod(axis=1).sum(axis=1).reindex(g.index).fillna(0).astype(int)
    # 融資
    if len(MM):
        g = g.join(MM[['m_bal', 'm_use', 'm_cost', 'm_maint', 'm_risk', f'm_chg{n}', f'm_chg{n}_pct']].rename(columns={f'm_chg{n}': 'm_chg', f'm_chg{n}_pct': 'm_chg_pct'}), how='left')
    else:
        for c in ('m_bal', 'm_use', 'm_cost', 'm_maint', 'm_risk', 'm_chg', 'm_chg_pct'):
            g[c] = float('nan') if c != 'm_risk' else ''
    g = g.join(info, how='left').reset_index()
    g = g[~g.id.str.match(r'^0') & (g.id.str.len() == 4)]          # 排除 ETF／權證／特別股
    g = g[g['name'].notna()]                                        # 排除已下市（不在最新股票清單）
    g = g[(g[['f', 't', 'd']].abs() >= LOT).any(axis=1)]            # 至少一方買賣超 ≥1 張
    return g


def all3(g):
    return (g.f >= LOT) & (g.t >= LOT) & (g.d >= LOT)                  # 三大法人各自買超都要 ≥1 張


def to_sheet(g):
    out = pd.DataFrame({
        '代號': g['id'], '名稱': g['name'], '產業': g['ind'], '市場': g['mkt'], '收盤': g.close, '期間漲跌%': g.chg.round(2),
        '外資(億)': (g.f_amt / 1e8).round(2), '投信(億)': (g.t_amt / 1e8).round(2), '自營商(億)': (g.d_amt / 1e8).round(2), '三大合計(億)': (g.tot_amt / 1e8).round(2),
        '外資(張)': (g.f / 1000).round(0), '投信(張)': (g.t / 1000).round(0), '自營商(張)': (g.d / 1000).round(0), '三大合計(張)': (g.tot / 1000).round(0),
        '合計佔成交量%': g.pct_vol.round(2), '外資連買天數': g.f_streak, '投信連買天數': g.t_streak,
        '三大同買': all3(g).map({True: '是', False: ''}), '收盤備註': g.px_note,
        '融資餘額(張)': g.m_bal.round(0), '融資增減(張)': g.m_chg.round(0), '融資增減%': g.m_chg_pct.round(2),
        '融資使用率%': g.m_use.round(2), '估計融資成本': g.m_cost.round(2), '估計維持率%': g.m_maint.round(1), '維持率警示': g.m_risk.fillna('')})
    return out.sort_values('三大合計(億)', ascending=False)


def margin_sheet(MM, info):
    if not len(MM):
        return pd.DataFrame()
    g = MM.join(info, how='left').reset_index()
    g = g[~g.id.str.match(r'^0') & (g.id.str.len() == 4) & (g.m_bal > 0) & g['name'].notna()]
    out = pd.DataFrame({'代號': g.id, '名稱': g['name'], '產業': g['ind'], '市場': g['mkt'],
                        '融資餘額(張)': g.m_bal.round(0), '融資餘額(億)': g.m_amt.round(2)})
    for n in PERIODS:
        out[f'{n}日增減(張)'] = g[f'm_chg{n}'].round(0)
        out[f'{n}日增減%'] = g[f'm_chg{n}_pct'].round(2)
    out['融資限額(張)'] = g.m_limit.round(0)
    out['融資使用率%'] = g.m_use.round(2)
    out['估計融資成本'] = g.m_cost.round(2)
    out['估計維持率%'] = g.m_maint.round(1)
    out['維持率警示'] = g.m_risk
    out['融券餘額(張)'] = g.s_bal.round(0)
    out['券資比%'] = g.sm_ratio.round(2)
    out['交易所註記'] = g.m_note
    return out.sort_values('5日增減(張)', ascending=False)


def html_table(df, cols, neutral_extra=()):
    th = ''.join(f'<th style="padding:4px 8px;border-bottom:1px solid #ccc;text-align:left">{c}</th>' for c in cols)
    trs = ''
    neutral = ('代號', '收盤', '融資餘額(張)', '融資使用率%', '估計融資成本', '估計維持率%', '融資限額(張)', '融資餘額(億)') + tuple(neutral_extra)
    for _, r in df.iterrows():
        tds = ''
        for c in cols:
            v = r[c]
            color = ''
            if isinstance(v, (int, float)) and pd.notna(v):
                if c in neutral:
                    v = f'{v:,.1f}' if '%' in c or '成本' in c or '億' in c else f'{v:,.0f}'
                else:
                    color = 'color:#c62828' if v > 0 else 'color:#2e7d32' if v < 0 else ''
                    v = f'{v:+,.2f}' if '億' in c or '%' in c else f'{v:+,.0f}'
            if c == '維持率警示' and v:
                color = 'color:#c62828;font-weight:bold'
            tds += f'<td style="padding:4px 8px;border-bottom:1px solid #eee;{color}">{"" if (not isinstance(v, str) and pd.isna(v)) else v}</td>'
        trs += f'<tr>{tds}</tr>'
    return f'<table style="border-collapse:collapse;font-size:13px">{"<tr>" + th + "</tr>"}{trs}</table>'


def main():
    if not TOKEN:
        sys.exit('缺少 FINMIND_TOKEN')
    print('FinMind 帳號狀態：', finmind_user_info(), flush=True)
    today = dt.datetime.now(TW).date().isoformat()
    n_all = max(max(PERIODS), MARGIN_DAYS)
    # 18:00 執行時法人資料通常已公布；萬一還沒有就等 15 分鐘再試（最多 2 次）
    for attempt in range(3):
        all_dates = trading_dates(n_all)
        inst_last = load('TaiwanStockInstitutionalInvestorsBuySell', all_dates[-1])
        if inst_last and all_dates[-1] == today:
            break
        if os.environ.get('FORCE_SEND'):
            break
        if dt.datetime.now(TW).weekday() >= 5:
            print('週末，不寄送'); return
        print(f'{today} 的資料還沒好（最新 {all_dates[-1]}，法人 {len(inst_last)} 筆），15 分鐘後重試')
        if attempt < 2:
            time.sleep(900)
    if all_dates[-1] != today and not os.environ.get('FORCE_SEND'):
        print(f'今天 {today} 不是交易日或資料到現在還沒公布，不寄送（手動執行時設 FORCE_SEND=1 可寄最新交易日）'); return
    dates = all_dates[-max(PERIODS):]
    info_rows = api({'dataset': 'TaiwanStockInfo'})
    info = pd.DataFrame(info_rows).drop_duplicates('stock_id').set_index('stock_id')
    info = pd.DataFrame({'name': info.stock_name, 'ind': info.industry_category,
                         'mkt': info.type.map({'twse': '上市', 'tpex': '上櫃', 'emerging': '興櫃'}).fillna(info.type)})
    frames, pframes, mframes, m_err = [], [], [], None
    for d in all_dates:
        px = load('TaiwanStockPrice', d)
        p = px_frame(px); p['date'] = d; pframes.append(p)
        if d in dates:
            frames.append(build_day(load('TaiwanStockInstitutionalInvestorsBuySell', d), px, d))
        if m_err is None:
            try:
                mframes.append(margin_frame(load('TaiwanStockMarginPurchaseShortSale', d), d))
            except Exception as e:  # noqa  融資資料抓不到時，日報照寄、只是少了融資欄位
                m_err = str(e)
        time.sleep(0.3)
    D = pd.concat(frames, ignore_index=True)
    P = pd.concat(pframes, ignore_index=True)
    M = pd.concat(mframes, ignore_index=True) if mframes and not m_err else pd.DataFrame()
    MM = margin_metrics(M, P, dates) if len(M) else pd.DataFrame()
    C = P.pivot_table(index='id', columns='date', values='close').reindex(columns=all_dates).ffill(axis=1)
    last_trade = P[P.close.notna() & (P.vol > 0)].groupby('id').date.max()
    # 大盤融資維持率（證交所公布值）
    mkt_maint = None
    try:
        mm = api({'dataset': 'TaiwanTotalExchangeMarginMaintenance', 'start_date': all_dates[-10], 'end_date': all_dates[-1]})
        if mm:
            mkt_maint = sorted(mm, key=lambda r: r['date'])[-1]
    except Exception:  # noqa
        pass
    aggs = {n: aggregate(D, dates, all_dates, n, info, MM, C, last_trade) for n in PERIODS}
    msheet = margin_sheet(MM, info)
    # 外資成本綜合排名（觀察名單），失敗不影響日報
    top = {}                                                             # 近 1/3/5/10/20 日三大法人買超金額前 10 名（去重、合併來源）
    for n in PERIODS:
        for _, r in to_sheet(aggs[n]).head(10).iterrows():
            if r['三大合計(億)'] > 0:
                top.setdefault(r['代號'], [r['名稱'], []])[1].append(f'{n}日')
    extra = {k: (v[0], '買超前10（' + '/'.join(v[1]) + '）') for k, v in top.items()}
    try:
        fcdf, fc_err = fc.build(api, time.sleep, extra)
    except Exception as e:  # noqa
        fcdf, fc_err = pd.DataFrame(), [str(e)]
    # ── 摘要 ──
    summ = []
    for n in PERIODS:
        g = aggs[n]
        row = {'期間': f'近{n}日（{dates[-n]}～{dates[-1]}）', '外資(億)': round(g.f_amt.sum() / 1e8, 1), '投信(億)': round(g.t_amt.sum() / 1e8, 1),
               '自營商(億)': round(g.d_amt.sum() / 1e8, 1), '三大合計(億)': round(g.tot_amt.sum() / 1e8, 1),
               '三大同買檔數': int(all3(g).sum())}
        if len(MM):
            row['融資增減(張)'] = int(MM.loc[MM.index.isin(info.index), f'm_chg{n}'].sum())
        summ.append(row)
    # ── Excel ──
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine='openpyxl') as xw:
        pd.DataFrame(summ).to_excel(xw, sheet_name='摘要', index=False)
        for n in PERIODS:
            to_sheet(aggs[n]).to_excel(xw, sheet_name=f'近{n}日', index=False)
        if len(msheet):
            msheet.to_excel(xw, sheet_name='融資', index=False)
        if len(fcdf):
            fcdf.to_excel(xw, sheet_name='外資成本排名', index=False)
            fc.rebound_table(fcdf).to_excel(xw, sheet_name='外資回補潛力', index=False)
            pd.DataFrame({'說明': fc.NOTE + ([f'抓取失敗：{"；".join(fc_err)}'] if fc_err else [])}).to_excel(xw, sheet_name='外資成本說明', index=False)
        pd.DataFrame({'說明': [
            '融資餘額／增減：單位張；增減 = 最新餘額 − 期間第一天的前日餘額。',
            '融資使用率 = 融資餘額 ÷ 融資限額。越接近 100% 代表額度快用滿，交易所註記「@」表示已進入融資分配。',
            f'估計融資成本：近 {MARGIN_DAYS} 個交易日，期初餘額以第一天均價計，之後融資買進按當日均價（成交金額÷成交股數）加權攤入，賣出與現償只扣張數。',
            f'估計維持率 = 收盤 ÷（估計融資成本 × 融資成數 {MARGIN_RATIO:.0%}）。交易所不公布個股維持率，券商實際看的是「整戶」維持率，本欄僅為個股層級推估。',
            f'警示：低於 {CALL_LINE}%「已破追繳線」（2026/11/24 起追繳線由 130% 降為 {CALL_LINE}%）、低於 140%「接近追繳」、低於 160%「偏低」。',
            '個股若被調降融資成數、或期初餘額成本與第一天均價差很多，推估值會有誤差。']}).to_excel(xw, sheet_name='說明', index=False)
        for ws in xw.book.worksheets:
            ws.freeze_panes = 'C2'
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = 12
        xw.book['說明'].column_dimensions['A'].width = 120
        if '外資成本說明' in xw.book.sheetnames:
            xw.book['外資成本說明'].column_dimensions['A'].width = 120
    xlsx = buf.getvalue()
    # ── 郵件內文 ──
    s5 = to_sheet(aggs[5]); s1 = to_sheet(aggs[1])
    cols = ['代號', '名稱', '產業', '期間漲跌%', '外資(億)', '投信(億)', '自營商(億)', '三大合計(億)', '外資連買天數', '投信連買天數', '融資增減(張)']
    both3 = s5[s5['三大同買'] == '是'].head(15)
    body = (f'<div style="font-family:Arial,\'Microsoft JhengHei\',sans-serif">'
            f'<h3>台股三大法人買賣超＋融資日報｜{dates[-1]}</h3>'
            + html_table(pd.DataFrame(summ), list(summ[0].keys()))
            + '<h4>近1日 買超前15（三大合計金額）</h4>' + html_table(s1.head(15), cols)
            + '<h4>近1日 賣超前15</h4>' + html_table(s1.tail(15).iloc[::-1], cols)
            + '<h4>近5日 買超前15</h4>' + html_table(s5.head(15), cols)
            + '<h4>近5日 賣超前15</h4>' + html_table(s5.tail(15).iloc[::-1], cols)
            + '<h4>近5日 三大法人同買（依合計金額）</h4>' + html_table(both3, cols))
    if len(msheet):
        mt = msheet[msheet['融資餘額(張)'] >= 500]                                    # 排除融資太小的冷門股
        mcols = ['代號', '名稱', '產業', '融資餘額(張)', '1日增減(張)', '5日增減(張)', '5日增減%', '20日增減%', '融資使用率%', '估計融資成本', '估計維持率%', '維持率警示']
        head = '<h3 style="margin-top:24px">融資籌碼</h3>'
        if mkt_maint:
            v = mkt_maint.get('TotalExchangeMarginMaintenance')
            head += f'<p>大盤融資維持率（證交所，{mkt_maint["date"]}）：<b>{v:.2f}%</b>（追繳線 {CALL_LINE}%）</p>' if v else ''
        body += (head
                 + '<h4>近5日 融資增加前15（散戶加碼／追價）</h4>' + html_table(mt.head(15), mcols)
                 + '<h4>近5日 融資減少前15（去槓桿／斷頭）</h4>' + html_table(mt.sort_values('5日增減(張)').head(15), mcols)
                 + '<h4>融資使用率最高15（額度將滿）</h4>' + html_table(mt.sort_values('融資使用率%', ascending=False).head(15), mcols)
                 + '<h4>估計維持率最低15（追繳／斷頭風險）</h4>' + html_table(mt.sort_values('估計維持率%').head(15), mcols))
    elif m_err:
        body += f'<p style="color:#c62828">融資資料抓取失敗：{m_err}</p>'
    if len(fcdf):
        fcols = ['排名', '代號', '名稱', '來源', '綜合分', '評等', '確認訊號', '收盤', '目標價(最低)', '距目標價%', f'{fc.ST_WIN}日外資成本', f'{fc.ST_WIN}日損益%',
                 f'{fc.YEARS}年整體成本', '整體損益%', '5日淨買(張)']
        body += ('<h3 style="margin-top:24px">外資成本 × 目標價｜綜合排名（觀察名單＋三大法人買超前10）</h3>'
                 + html_table(fcdf, fcols, neutral_extra=('排名', '綜合分', '目標價(最低)', f'{fc.ST_WIN}日外資成本', f'{fc.YEARS}年整體成本'))
                 + '<p style="color:#888;font-size:12px">綜合分：籌碼轉向35／估值25／短期成本壓力20／長期成本支撐20；非觀察名單沒有目標價，估值不計入、其餘三項重新加權。70+ 優先觀察、50–70 觀察。'
                   f'{fc.YEARS}年整體成本以外資實際持股錨定；{fc.ST_WIN}日外資成本空白＝近期部位已出清。細項見附件「外資成本排名」。</p>'
                 + (f'<p style="color:#c62828;font-size:12px">外資成本抓取失敗：{"；".join(fc_err)}</p>' if fc_err else ''))
        rb = fc.rebound_table(fcdf)
        rcols = ['排名', '代號', '名稱', '回補潛力', '評等', '確認訊號', '賣壓衰竭', '持股降幅', '估值折價', '套牢壓力', '空單回補', '連買(+)/連賣(-)', '5日淨買(張)', '距60日買進均價%', '借券5日變化%']
        body += ('<h3 style="margin-top:24px">外資回補潛力排行（前 15）</h3>'
                 + html_table(rb.head(15), rcols, neutral_extra=('排名', '回補潛力', '賣壓衰竭', '持股降幅', '估值折價', '套牢壓力', '空單回補'))
                 + '<p style="color:#888;font-size:12px">五項各 0–20 分換算 100 分；確認訊號（連 3 日以上買超、買超放大、借券下降、持股回升）出現 2 個以上，才代表回補可能已開始。完整名單見附件「外資回補潛力」。</p>')
    elif fc_err:
        body += f'<p style="color:#c62828">外資成本排名抓取失敗：{"；".join(fc_err[:5])}</p>'
    body += ('<p style="color:#888;font-size:12px">金額＝每日淨買賣股數×當日收盤價加總（估算；無成交日沿用前一收盤）。三大同買、連買天數皆以買超 ≥1 張計。外資＝外資及陸資＋外資自營商；自營商＝自行買賣＋避險。'
             f'估計維持率＝收盤÷（近{MARGIN_DAYS}日推估融資成本×{MARGIN_RATIO:.0%}），交易所不公布個股維持率，券商實際以整戶計算，僅供參考。'
             '已排除 ETF／權證。完整名單見附件 Excel（近1/3/5/10/20日、融資）。</p></div>')
    user, pw = os.environ['GMAIL_USER'], os.environ['GMAIL_APP_PASSWORD']
    to = [x.strip() for x in os.environ.get('MAIL_TO', user).split(',') if x.strip()]
    msg = EmailMessage()
    msg['Subject'] = f'台股三大法人＋融資日報 {dates[-1]}'
    msg['From'], msg['To'] = user, ', '.join(to)
    msg.set_content('請用支援 HTML 的郵件程式開啟；完整資料見附件。')
    msg.add_alternative(body, subtype='html')
    msg.add_attachment(xlsx, maintype='application', subtype='vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                       filename=f'三大法人與融資_{dates[-1]}.xlsx')
    if os.environ.get('DRY_RUN'):                                                # 本機測試：只輸出檔案不寄信
        open('preview.html', 'w', encoding='utf-8').write(body); open('preview.xlsx', 'wb').write(xlsx)
        print('DRY_RUN：已輸出 preview.html / preview.xlsx'); return
    with smtplib.SMTP_SSL('smtp.gmail.com', 465) as s:
        s.login(user, pw)
        s.send_message(msg)
    open('sent.flag', 'w').write(dates[-1])                              # 給 workflow 記錄「今天已寄」，之後的排程就跳過
    print(f'已寄出 {dates[-1]} 日報給 {len(to)} 位收件人')


if __name__ == '__main__':
    try:
        main()
    except Exception as _e:  # noqa
        import traceback
        traceback.print_exc()
        if not os.environ.get('DRY_RUN'):
            send_fail_mail(f'{type(_e).__name__}: {_e}')
        sys.exit(1)
