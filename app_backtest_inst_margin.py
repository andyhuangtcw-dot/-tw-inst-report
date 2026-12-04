"""
三大法人同買 × 融資維持率 回測 — Streamlit 版
用法（與 backtest_inst_margin.py 放同一資料夾）：
  pip install streamlit pandas numpy requests openpyxl
  streamlit run app_backtest_inst_margin.py
"""
import io, os, time
import numpy as np
import pandas as pd
import streamlit as st
import backtest_inst_margin as bt

st.set_page_config(page_title="法人同買×融資維持率 回測", layout="wide")
st.title("三大法人同買 × 融資維持率 回測")

# 檢查兩個檔案版本是否一致
if not all(hasattr(bt, x) for x in ["is_control", "gnum", "fetch_trade_value", "fetch_market_mr"]) or "up_n" not in bt.DEF:
    st.error("backtest_inst_margin.py 是舊版，請把新版的 backtest_inst_margin.py 也上傳到 GitHub 覆蓋。")
    st.stop()

# ───────────── 側邊欄參數 ─────────────
with st.sidebar:
    st.header("資料")
    demo = st.toggle("使用模擬資料（測試流程）", value=False)
    # 雲端 Secrets 的 Token 只在後端使用，不回填到網頁欄位，避免外流
    env_token = os.getenv("FINMIND_TOKEN", "")
    token = st.text_input("FinMind Token", "", type="password", disabled=demo,
                          placeholder="已設定 Secrets，可留空" if env_token else "") or env_token
    c1, c2 = st.columns(2)
    start = c1.date_input("開始", pd.Timestamp("2023-01-01")).strftime("%Y-%m-%d")
    end = c2.date_input("結束", pd.Timestamp.today()).strftime("%Y-%m-%d")
    ids_txt = st.text_input("指定股票（逗號分隔，空白=全市場）", "")
    rank_label = st.radio("選股方式", ["成交值前 N 大", "清單順序"], horizontal=True,
                          help="成交值依證交所/櫃買中心最新一日資料排序")
    max_stocks = st.number_input("最多檔數 N（0=不限）", 0, 3000, 300, step=50,
                                 help="免費帳號每小時有次數限制，建議先小量測試")
    sleep_s = st.number_input("API 間隔秒數", 0.0, 10.0, 0.5, step=0.5)

    st.header("訊號條件")
    mr_low = st.slider("低維持率門檻 (%)", 110, 180, int(bt.DEF["mr_low"]), step=5)
    c5, c6 = st.columns(2)
    mu_low = c5.number_input("低融資使用率 (%)", 1.0, 50.0, bt.DEF["mu_low"], step=1.0)
    mu_high = c6.number_input("高融資使用率 (%)", 5.0, 100.0, bt.DEF["mu_high"], step=5.0)
    streak = st.slider("三大連續同買天數", 2, 10, bt.DEF["streak_n"])
    up_n = st.slider("組22：法人連買 & 融資連增天數", 2, 10, bt.DEF["up_n"])
    c7, c8 = st.columns(2)
    mkt_mr_low = c7.number_input("大盤維持率低檔 (%)", 100.0, 200.0, bt.DEF["mkt_mr_low"], step=5.0,
                                 help="大盤融資維持率低於此值視為低檔時機")
    mkt_lb = c8.number_input("低檔有效天數", 1, 60, bt.DEF["mkt_lookback"],
                             help="跌破門檻後幾個交易日內都算低檔時機")
    hold = st.multiselect("持有天數（交易日）", [3, 5, 10, 20, 40, 60, 120, 180, 240, 360], bt.DEF["hold_days"],
                          help="長天數需要較長資料期間：訊號日後不足 N 個交易日的訊號不計入")
    min_vol = st.number_input("20日均量下限 (張)", 0, 100000, bt.DEF["min_vol"], step=100)
    min_margin = st.number_input("融資餘額下限 (張)", 0, 100000, bt.DEF["min_margin"], step=100)
    cooldown = st.number_input("同股冷卻天數", 0, 60, bt.DEF["cooldown"])
    cost = st.number_input("來回交易成本 (%)", 0.0, 2.0, bt.DEF["cost"], step=0.05)
    c3, c4 = st.columns(2)
    loan_twse = c3.number_input("上市融資成數", 0.3, 0.8, bt.DEF["loan_twse"], step=0.05)
    loan_tpex = c4.number_input("上櫃融資成數", 0.3, 0.8, bt.DEF["loan_tpex"], step=0.05)
    run_btn = st.button("開始回測", type="primary", width="stretch")

P = dict(bt.DEF, up_n=int(up_n), mkt_mr_low=float(mkt_mr_low), mkt_lookback=int(mkt_lb), mr_low=float(mr_low), mu_low=float(mu_low), mu_high=float(mu_high), streak_n=int(streak), hold_days=sorted(hold) or [5],
         min_vol=min_vol, min_margin=min_margin, cooldown=int(cooldown), cost=cost,
         loan_twse=loan_twse, loan_tpex=loan_tpex)

with st.expander("說明", expanded=False):
    st.markdown("""
- **融資使用率** = 融資餘額 / 融資限額 × 100%（FinMind 原始資料，非估算）。
- **上攻組 20～26**：融資使用率低（籌碼乾淨）＋三大合計買超＋融資餘額比 5 日前增加（散戶開始跟進）。25 為不看法人的對照，26 為高使用率的對照。
- **動能組 13～15**：三大同買且收盤創 20 日新高。
- **時機組 16～19**：大盤融資維持率近 N 日曾低於門檻時才進場；優先用 FinMind 大盤融資維持率，抓不到時用樣本股估算。
- **維持率為估算值**：融資平均成本法（新增融資以當日收盤計成本），維持率 = 收盤 /(平均成本×成數)。
- **進出場**：訊號日隔天開盤買進，持有 H 日後收盤賣出，已扣交易成本。
- **超額%**：相對同一天所有股票（基準組）的平均報酬。
- **倖存者偏差**：股票清單為目前上市櫃，已下市股票不在內，結果偏樂觀。
- 訊號數 < 50 的組別，勝率參考價值低。
""")

# ───────────── 抓資料 ─────────────
def fetch_all():
    if demo:
        return bt.demo_data()
    if not token:
        st.error("請輸入 FinMind Token"); st.stop()
    ids = [s.strip() for s in ids_txt.split(",") if s.strip()] or None
    uni = bt.load_universe(token, max_stocks or None, ids, "value" if rank_label.startswith("成交值") else "list")
    if uni.empty:
        st.error("股票清單為空，請確認 Token 或代號"); st.stop()
    bar = st.progress(0.0, text=f"抓取資料 0/{len(uni)}")
    data = {}
    for i, r in uni.iterrows():
        had = os.path.exists(os.path.join(bt.CACHE, f"px_{r.stock_id}_{start}_{end}.pkl"))
        df = bt.load_stock(r.stock_id, token, start, end)
        if df is not None and len(df) > P["warmup"] + 30:
            data[r.stock_id] = (df, r.type, r.stock_name)
        if not had:
            time.sleep(sleep_s)
        bar.progress((i + 1) / len(uni), text=f"抓取資料 {i+1}/{len(uni)}：{r.stock_id} {r.stock_name}")
    bar.empty()
    return data


if run_btn:
    data = fetch_all()
    if not data:
        st.error("沒有可用資料"); st.stop()
    with st.spinner(f"計算 {len(data)} 檔訊號…"):
        mkt = pd.Series(dtype=float) if demo else bt.fetch_market_mr(token, start, end)
        summ, sig, mmr, src = bt.run(data, P, mkt)
    st.session_state.update(summ=summ, sig=sig, P=P, n=len(data), mmr=mmr, src=src)

if "summ" not in st.session_state:
    st.info("在左側設定參數後按「開始回測」。第一次可先開「使用模擬資料」確認流程。")
    st.stop()

summ, sig, Pr = st.session_state.summ, st.session_state.sig, st.session_state.P
H_list = Pr["hold_days"]

# ───────────── 結果 ─────────────
st.subheader(f"摘要（{st.session_state.n} 檔）")
H = st.radio("檢視持有天數", H_list, horizontal=True, index=min(1, len(H_list) - 1))
base = summ[summ["組別"].map(bt.gnum) == 0].iloc[0]
k = st.columns(4)
best = summ[summ[f"{H}日樣本"] >= 50].sort_values(f"{H}日超額%", ascending=False)
k[0].metric(f"基準 {H}日勝率", f"{base[f'{H}日勝率%']}%")
k[1].metric(f"基準 {H}日平均", f"{base[f'{H}日平均%']}%")
if len(best):
    b = best.iloc[0]
    k[2].metric("超額最佳組（訊號≥50）", b["組別"].split(" ", 1)[0] + " 組",
                f"{b[f'{H}日超額%']:+.2f}%")
    k[3].metric("該組勝率", f"{b[f'{H}日勝率%']}%",
                f"{b[f'{H}日勝率%'] - base[f'{H}日勝率%']:+.1f} vs 基準")

cols = ["組別", "訊號數", f"{H}日樣本", "股票數", f"{H}日勝率%", f"{H}日平均%", f"{H}日中位%", f"{H}日超額%", f"{H}日贏大盤%"]
view = summ[cols].copy()

def warn_small(row):
    return ["color: #999" if row[f"{H}日樣本"] < 50 else "" for _ in row]

st.dataframe(
    view.style.apply(warn_small, axis=1)
        .map(lambda v: f"color: {'#d62728' if v > 0 else '#2ca02c' if v < 0 else ''}; font-weight: 600"
             if pd.notna(v) else "", subset=[f"{H}日超額%"])
        .format(precision=2),
    width="stretch", hide_index=True)
st.caption(f"灰字＝{H}日樣本 < 50，樣本不足。「{H}日樣本」＝訊號日後已滿 {H} 個交易日、可計算報酬的筆數。")

c1, c2 = st.columns(2)
c1.markdown(f"**{H}日勝率 %**")
c1.bar_chart(summ.set_index("組別")[f"{H}日勝率%"], horizontal=True)
c2.markdown(f"**{H}日超額報酬 %**")
c2.bar_chart(summ.set_index("組別")[f"{H}日超額%"], horizontal=True)

with st.expander("全部持有天數完整表"):
    st.dataframe(summ, width="stretch", hide_index=True)

# 大盤融資維持率
mmr, src, Pr_ = st.session_state.mmr, st.session_state.src, st.session_state.P
st.subheader("大盤融資維持率")
st.caption(f"來源：{src}　門檻 {Pr_['mkt_mr_low']:g}%　｜　期間最低 {mmr.min():.1f}%、最新 {mmr.iloc[-1]:.1f}%　｜　"
           f"低於門檻天數 {(mmr < Pr_['mkt_mr_low']).sum()} / {len(mmr)}")
mdf = pd.DataFrame({"大盤維持率%": mmr, "門檻": Pr_["mkt_mr_low"]})
mdf.index = pd.to_datetime(mdf.index)
st.line_chart(mdf, height=220)
if (mmr < Pr_["mkt_mr_low"]).sum() == 0:
    st.warning("整段期間大盤維持率都沒有低於門檻，時機組 16～19 不會有訊號。請調高門檻。")

# 逐年穩定度
st.subheader("逐年穩定度")
g_pick = st.selectbox("組別", [g for g in summ["組別"] if bt.gnum(g) != 0], index=3)
d = sig[sig["group"] == g_pick].copy()
d["年"] = d["date"].str[:4]
yr = d.groupby("年").agg(訊號數=(f"r{H}", "size"),
                        勝率=(f"r{H}", lambda s: round((s.dropna() > 0).mean() * 100, 1)),
                        平均報酬=(f"r{H}", lambda s: round(s.mean(), 2)),
                        超額=(f"x{H}", lambda s: round(s.mean(), 2))).reset_index()
st.dataframe(yr, width="stretch", hide_index=True)

# 訊號明細
st.subheader("訊號明細")
det = sig[~sig["group"].map(bt.is_control)]
f1, f2 = st.columns([2, 1])
gsel = f1.multiselect("組別篩選", sorted(det["group"].unique()), default=[g_pick] if g_pick in det["group"].values else None)
q = f2.text_input("代號/名稱搜尋", "")
if gsel: det = det[det["group"].isin(gsel)]
if q: det = det[det["stock_id"].str.contains(q) | det["name"].str.contains(q)]
show = ["date", "stock_id", "name", "group", "close", "mr", "mu", "mbal", "mbal_chg5", "net3", "streak", "mmr"] + [f"r{h}" for h in H_list] + [f"x{h}" for h in H_list]
st.dataframe(det[show].sort_values("date", ascending=False).round(2)
             .rename(columns={"mr": "維持率%", "mu": "融資使用率%", "mbal": "融資餘額(張)", "mbal_chg5": "融資5日增減(張)", "net3": "三大合計(張)", "streak": "連買天數", "mmr": "大盤維持率%"}), width="stretch", hide_index=True, height=400)

# 最新一天符合條件的股票（觀察清單）
last = sig["date"].max()
st.subheader(f"最新訊號（{last}）")
latest = sig[(sig["date"] == last) & ~sig["group"].map(bt.is_control)]
if latest.empty:
    st.write("最新交易日沒有符合條件的股票。")
else:
    st.dataframe(latest.pivot_table(index=["stock_id", "name"], columns="group", values="close", aggfunc="size")
                 .fillna(0).astype(int).replace({1: "✓", 0: ""}), width="stretch")

# 下載
buf = io.BytesIO()
with pd.ExcelWriter(buf, engine="openpyxl") as w:
    summ.to_excel(w, sheet_name="摘要", index=False)
    pd.DataFrame([Pr]).T.rename(columns={0: "值"}).to_excel(w, sheet_name="參數")
    st.session_state.mmr.rename("大盤維持率%").to_frame().to_excel(w, sheet_name="大盤維持率")
    sig[~sig["group"].map(bt.is_control)].to_excel(w, sheet_name="訊號明細", index=False)
st.download_button("下載 Excel", buf.getvalue(), "回測結果_法人同買_融資維持率.xlsx",
                   "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
