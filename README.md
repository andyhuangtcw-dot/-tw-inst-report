# 台股三大法人＋融資日報

每個交易日台北時間 18:05 起自動寄出（FinMind 晚更新時最晚約 21:40） Email（HTML 內文＋Excel 附件）。

## 內容
- 三大法人買賣超：近 1／3／5／10／20 日（張數、金額、佔成交量、連買天數、三大同買）
- 融資：餘額與增減、融資使用率、估計融資成本與維持率（追繳線 120%）、大盤融資維持率
- 外資成本 × 目標價綜合排名：觀察名單 16 檔＋近 1/3/5/10/20 日三大法人買超前 10 名（去重）；近 1 年外資整體持股成本、60 日外資成本、回補潛力、2027 目標價（僅觀察名單）
- Excel 工作表：摘要、近1日～近20日、融資、外資成本排名、外資成本說明、說明

## 檔案
| 檔案 | 用途 |
|---|---|
| `tw_inst_daily.py` | 主程式 |
| `foreign_cost.py` | 外資成本綜合排名（觀察名單與 EPS／本益比假設在 `WATCHLIST`） |
| `requirements.txt` | 套件 |
| `.github/workflows/tw_inst_daily.yml` | 排程：週一～五 台北 18:03／19:33／21:03，當天寄過即跳過 |

## Secrets（Settings → Secrets and variables → Actions）
| 名稱 | 內容 |
|---|---|
| `FINMIND_TOKEN` | FinMind API Token（需可查全市場單日資料的方案） |
| `GMAIL_USER` | 寄件 Gmail |
| `GMAIL_APP_PASSWORD` | Gmail 應用程式密碼（16 碼，非登入密碼） |
| `MAIL_TO` | 收件人，多位用逗號分隔 |

## 參數（`tw_inst_daily.py` 開頭）
- `MARGIN_DAYS = 60`：推估融資成本的天數；API 額度吃緊可改 30
- `MARGIN_RATIO = 0.6`：融資成數
- `CALL_LINE = 120`：追繳線

`foreign_cost.py` 開頭：
- `WATCHLIST`：觀察名單，格式 `代號: (名稱, EPS最低, EPS最高, PE最低, PE最高)`，增刪股票或更新 EPS 都改這裡
- `YEARS = 1`、`ST_WIN = 60`、`WEIGHTS`：整體成本年數、短期成本天數、綜合分權重

## 本機測試（不寄信）
```bash
pip install -r requirements.txt
FINMIND_TOKEN=xxx GMAIL_USER=x GMAIL_APP_PASSWORD=x FORCE_SEND=1 DRY_RUN=1 python tw_inst_daily.py
# 產生 preview.html、preview.xlsx
```
