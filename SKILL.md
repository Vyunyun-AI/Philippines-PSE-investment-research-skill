---
name: pse-investment-research
description: End-to-end Philippine PSE stock research workflow for public-data stock pools. Use when collecting PSE EDGE, company IR, delayed market data, or user CSV/XLSX inputs to screen Philippine stocks, classify conditional actions, generate Chinese Markdown/PDF research reports, investment action tables, and Decision Logs.
---

# PSE Investment Research

## Purpose

Use this skill to run a disciplined, reproducible Philippine Stock Exchange research workflow. It is designed for personal research support, not stock promotion or return prediction.

## Guardrails

- Use only public, verifiable information.
- Prioritize PSE EDGE, PSE website, company IR pages, annual reports, quarterly reports, disclosures, and reliable financial media.
- Do not invent prices, financial data, disclosure contents, foreign flow data, or rumors.
- Mark missing or unverifiable fields as `数据不足` or `待验证`.
- Keep conclusions conservative and conditional.
- Allowed action labels only: `Buy Watch`, `Small Buy`, `Add`, `Hold`, `Trim`, `Sell`, `Avoid`, `Need More Data`.
- Always include this risk warning in Chinese: `以上内容仅为个人投资研究辅助，不构成投资建议；投资决策和风险由我自行承担。`

## Required Python Packages

The script expects Python 3.10+ and these packages:

- `pandas`
- `openpyxl`
- `reportlab`

If a local Codex runtime already provides these packages, use that runtime. Otherwise install them in the user environment before running.

## Input Files

Create a stock pool CSV/XLSX with these columns:

`Ticker, Company, Sector, Close Price, Market Cap, PE, PB, Dividend Yield, Revenue Growth, Net Income Growth, ROE, Debt Level, Volume, Recent Disclosure, Investment Thesis, Risk Notes, Holding Cost, Holding Weight, Original Reason`

Use `config/watchlist_template.csv` as a starting template. Update `config/ticker_map.csv` with:

- `Ticker`
- `EDGE Company ID`
- `Yahoo Symbol`
- `Company IR URL`
- `Notes`

The PSE EDGE `cmpy_id` is important because it lets the workflow fetch stock data, financial report pages, disclosures, and dividends.

## Run Workflow

From the project/workspace directory where the user wants outputs:

```powershell
python .\path\to\pse-investment-research\scripts\pse_research.py run --input .\data\stock_pool.csv
```

Optional flags:

```powershell
python .\path\to\pse-investment-research\scripts\pse_research.py run --input .\data\stock_pool.xlsx --output-dir .\reports
python .\path\to\pse-investment-research\scripts\pse_research.py run --input .\data\stock_pool.csv --offline
python .\path\to\pse-investment-research\scripts\pse_research.py run --input .\data\stock_pool.csv --as-of 2026-05-25
```

## Outputs

The workflow creates:

- `pse_research_report_YYYY-MM-DD.md`
- `pse_research_comprehensive_YYYY-MM-DD.pdf`
- `enriched_stock_pool_YYYY-MM-DD.csv`
- `investment_action_table_YYYY-MM-DD.csv`
- `decision_log_YYYY-MM-DD.csv`

## Report Structure

The Markdown and PDF reports must include:

一、市场环境判断  
二、股票池筛选结果  
三、特别关注股票深度分析  
四、股票池逐项分析  
五、买入观察清单  
六、卖出/减仓观察清单  
七、投资行动表  
八、风险提示  
九、下次需要补充的数据

## Special Attention Stocks

Give deeper support for stocks that meet any of these conditions:

- Current category is `A. 可考虑买入`
- Current category is `B. 等待回调`
- Current category is `D. 减仓/回避`
- Quality score is high and liquidity score is sufficient
- Quality, valuation, and liquidity are all acceptable

For each special attention stock, include:

- One-sentence conclusion
- Classification and action
- Key data: price, 52-week range, liquidity, growth, ROE, debt level
- Investment logic
- Main risks
- Evidence sources and PSE EDGE links
- Buy/sell/review conditions
- Questions that still need verification

## Validation Checklist

Before presenting results:

- Confirm no unconditional buy/sell language appears.
- Confirm missing data is labeled.
- Confirm action labels are from the allowed list.
- Confirm important conclusions have evidence or say `待验证`.
- Confirm the PDF file exists and is non-empty.
