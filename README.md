# astock-etf-shares

自动归档上交所（SSE）与深交所（SZSE）公开披露的全市场 ETF 日度份额快照，防止本地电脑休眠或关机导致深市单日快照漏抓。

## 说明

- **无任何敏感信息**：本仓库仅包含公开抓取脚本与公开交易所 ETF 份额 CSV，不包含持仓、策略代码、Webhook 或 Token。
- **数据口径**：UTF-8 CSV，表头为 `trade_date,code,name,exchange,shares_wan,etf_type,src,fetched_at`，`shares_wan` 单位统一为「万份」。
- **防污染校验**：深市真实日期严格从 `metadata.cols.dqgm` 解析；与上一交易日重叠 >= 200 且完全一致 >= 98% 时自动拒绝写入（`[SKIP-DUP]`）。

## 目录结构

```text
.
├── .github/workflows/daily_etf_shares.yml   # 工作日北京时间 08:15 / 09:00 自动运行
├── scripts/fetch_cloud_shares.py            # 轻量抓取脚本（标准库 + openpyxl）
└── data/
    ├── sse/YYYY-MM-DD.csv                   # 上交所 ETF 份额归档
    ├── szse/YYYY-MM-DD.csv                  # 深交所 ETF 份额归档
    └── status.json                          # 最近一次运行状态
```

## 手动验证方法

1. 在 GitHub 仓库页面打开 **Actions** → **Daily ETF Shares Snapshot**。
2. 点击 **Run workflow** 手动触发一次，确认任务绿灯完成且 `data/status.json`、`data/sse/`、`data/szse/` 正常更新（验证 GitHub 云端 IP 未被交易所拦截）。
