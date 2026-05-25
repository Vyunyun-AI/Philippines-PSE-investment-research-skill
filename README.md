# PSE Investment Research Skill

A Codex skill and reproducible workflow for Philippine Stock Exchange (PSE) personal investment research using public, verifiable data.

This project helps users collect public PSE EDGE/company data, enrich a stock pool, classify stocks into conditional research actions, and generate Chinese Markdown/PDF research reports, action tables, and decision logs.

It is designed for disciplined research support, not stock recommendation, trading signals, or return prediction.

## What It Generates

Running the workflow creates:

- `pse_research_report_YYYY-MM-DD.md`
- `pse_research_comprehensive_YYYY-MM-DD.pdf`
- `enriched_stock_pool_YYYY-MM-DD.csv`
- `investment_action_table_YYYY-MM-DD.csv`
- `decision_log_YYYY-MM-DD.csv`

## Data Sources

The workflow prioritizes public and verifiable sources:

- PSE EDGE company pages
- PSE EDGE financial reports
- PSE EDGE disclosures
- PSE EDGE dividends and rights pages
- Company investor relations pages
- User-provided CSV/XLSX stock pools
- Optional delayed third-party chart data where available

If data cannot be verified, the workflow marks it as `数据不足` or `待验证`.

## Repository Structure

```text
pse-investment-research-skill/
  SKILL.md
  README.md
  LICENSE
  requirements.txt
  .gitignore
  agents/
    openai.yaml
  config/
    scoring_rules.json
    ticker_map.csv
    watchlist_template.csv
  scripts/
    pse_research.py
```

## Install

Use Python 3.10+.

```bash
pip install -r requirements.txt
```

## Quick Start

Create a `data` directory and copy the template stock pool:

```bash
mkdir -p data
cp config/watchlist_template.csv data/stock_pool.csv
```

Run the workflow:

```bash
python scripts/pse_research.py run --input data/stock_pool.csv
```

Outputs will be written to:

```text
reports/
```

You can choose a custom output directory:

```bash
python scripts/pse_research.py run --input data/stock_pool.csv --output-dir reports
```

Offline mode skips web fetching and uses only the input file:

```bash
python scripts/pse_research.py run --input data/stock_pool.csv --offline
```

## Input Stock Pool Columns

The input CSV/XLSX should include:

```text
Ticker, Company, Sector, Close Price, Market Cap, PE, PB, Dividend Yield,
Revenue Growth, Net Income Growth, ROE, Debt Level, Volume,
Recent Disclosure, Investment Thesis, Risk Notes,
Holding Cost, Holding Weight, Original Reason
```

The workflow preserves user-provided fields and supplements them with public data where possible.

## Ticker Mapping

Edit:

```text
config/ticker_map.csv
```

Important fields:

- `Ticker`
- `EDGE Company ID`
- `Yahoo Symbol`
- `Company IR URL`
- `Notes`

The `EDGE Company ID` is the `cmpy_id` used by PSE EDGE URLs.

Example:

```text
AC,57,AC.PS,https://www.ayala.com/investors,
```

## Action Labels

The workflow only uses these action labels:

- `Buy Watch`
- `Small Buy`
- `Add`
- `Hold`
- `Trim`
- `Sell`
- `Avoid`
- `Need More Data`

All conclusions are conditional.

## Risk Warning

以上内容仅为个人投资研究辅助，不构成投资建议；投资决策和风险由使用者自行承担。

## License

MIT License.
