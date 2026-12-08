# 台股三大法人＋融資日報

每個交易日台北時間約 18:05–18:35 自動寄出 Email（HTML 內文＋Excel 附件）。

## 內容
- 三大法人買賣超：近 1／3／5／10／20 日（張數、金額、佔成交量、連買天數、三大同買）
- 融資：餘額與增減、融資使用率、估計融資成本與維持率（追繳線 120%）、大盤融資維持率
- Excel 工作表：摘要、近1日～近20日、融資、說明

## 檔案
| 檔案 | 用途 |
|---|---|
| `tw_inst_daily.py` | 主程式 |
| `requirements.txt` | 套件 |
| `.github/workflows/tw_inst_daily.yml` | 排程：週一～五 UTC 10:03 = 台北 18:03 |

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

## 本機測試（不寄信）
```bash
pip install -r requirements.txt
FINMIND_TOKEN=xxx GMAIL_USER=x GMAIL_APP_PASSWORD=x FORCE_SEND=1 DRY_RUN=1 python tw_inst_daily.py
# 產生 preview.html、preview.xlsx
```
