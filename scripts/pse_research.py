#!/usr/bin/env python
from __future__ import annotations

import argparse
import csv
import datetime as dt
import html
import json
import math
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from pathlib import Path
from typing import Any

import pandas as pd
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.platypus import PageBreak, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle


ROOT = Path(__file__).resolve().parents[1]
WORKSPACE = Path.cwd()
CONFIG = ROOT / "config"
DEFAULT_REPORTS = WORKSPACE / "reports"

PSE_EDGE = "https://edge.pse.com.ph"
YAHOO_CHART = "https://query1.finance.yahoo.com/v8/finance/chart/{symbol}"

REQUIRED_COLUMNS = [
    "Ticker",
    "Company",
    "Sector",
    "Close Price",
    "Market Cap",
    "PE",
    "PB",
    "Dividend Yield",
    "Revenue Growth",
    "Net Income Growth",
    "ROE",
    "Debt Level",
    "Volume",
    "Recent Disclosure",
    "Investment Thesis",
    "Risk Notes",
]


def today_str() -> str:
    return dt.date.today().isoformat()


def read_table(path: Path) -> pd.DataFrame:
    if not path.exists():
        raise FileNotFoundError(f"Input file not found: {path}")
    if path.suffix.lower() in {".xlsx", ".xls"}:
        return pd.read_excel(path)
    if path.suffix.lower() in {".csv", ".txt"}:
        return pd.read_csv(path)
    raise ValueError(f"Unsupported input format: {path.suffix}")


def write_csv(rows: list[dict[str, Any]], path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    keys: list[str] = []
    for row in rows:
        for key in row:
            if key not in keys:
                keys.append(key)
    with path.open("w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=keys)
        writer.writeheader()
        writer.writerows(rows)


def load_json(path: Path) -> dict[str, Any]:
    if not path.exists():
        return {}
    return json.loads(path.read_text(encoding="utf-8"))


def load_ticker_map(path: Path) -> dict[str, dict[str, str]]:
    if not path.exists():
        return {}
    rows = read_table(path).fillna("").to_dict("records")
    out: dict[str, dict[str, str]] = {}
    for row in rows:
        ticker = str(row.get("Ticker", "")).strip().upper()
        if ticker:
            cleaned = {str(k): "" if pd.isna(v) else str(v).strip() for k, v in row.items()}
            edge_id = cleaned.get("EDGE Company ID", "")
            if edge_id.endswith(".0"):
                cleaned["EDGE Company ID"] = edge_id[:-2]
            out[ticker] = cleaned
    return out


def normalize_input(df: pd.DataFrame) -> pd.DataFrame:
    rename = {c: c.strip() for c in df.columns}
    df = df.rename(columns=rename)
    for col in REQUIRED_COLUMNS:
        if col not in df.columns:
            df[col] = ""
    df["Ticker"] = df["Ticker"].astype(str).str.strip().str.upper()
    return df


def num(value: Any) -> float | None:
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    s = str(value).strip().replace(",", "").replace("%", "")
    negative = s.startswith("(") and s.endswith(")")
    if negative:
        s = s[1:-1]
    if not s or s.lower() in {"nan", "none", "n/a", "-", "数据不足"}:
        return None
    try:
        n = float(s)
        return -n if negative else n
    except ValueError:
        return None


def pct(value: Any) -> float | None:
    n = num(value)
    if n is None:
        return None
    if abs(n) <= 1 and "%" not in str(value):
        return n * 100
    return n


def fetch_text(url: str, timeout: int = 25) -> tuple[str | None, str | None]:
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": "Mozilla/5.0 personal-investment-research/1.0",
            "Accept": "text/html,application/json;q=0.9,*/*;q=0.8",
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            raw = resp.read()
        return raw.decode("utf-8", errors="replace"), None
    except (urllib.error.URLError, TimeoutError, OSError) as exc:
        return None, str(exc)


def strip_tags(text: str) -> str:
    text = re.sub(r"<script\b.*?</script>", " ", text, flags=re.I | re.S)
    text = re.sub(r"<style\b.*?</style>", " ", text, flags=re.I | re.S)
    text = re.sub(r"<[^>]+>", " ", text)
    return re.sub(r"\s+", " ", html.unescape(text)).strip()


def find_after(label: str, text: str, stop_labels: list[str]) -> str:
    escaped = re.escape(label)
    stops = "|".join(re.escape(x) for x in stop_labels if x != label)
    pattern = rf"{escaped}\s+(.+?)(?=\s+(?:{stops})\s+|$)"
    match = re.search(pattern, text, flags=re.I)
    return match.group(1).strip() if match else ""


def fetch_edge_stock(cmpy_id: str) -> dict[str, Any]:
    if not cmpy_id:
        return {}
    url = f"{PSE_EDGE}/companyPage/stockData.do?cmpy_id={urllib.parse.quote(cmpy_id)}"
    html_text, err = fetch_text(url)
    if not html_text:
        return {"EDGE Stock Error": err or "fetch failed", "EDGE Stock URL": url}
    text = strip_tags(html_text)
    labels = [
        "As of",
        "Status",
        "Market Capitalization",
        "Issue Type",
        "Outstanding Shares",
        "Last Traded Price",
        "Open",
        "Previous Close and Date",
        "Change(% Change)",
        "High",
        "P/E Ratio",
        "Value",
        "Low",
        "Sector P/E Ratio",
        "Volume",
        "Average Price",
        "Book Value",
        "52-Week High",
        "52-Week Low",
        "P/BV Ratio",
    ]
    fields = {f"EDGE {label}": find_after(label, text, labels) for label in labels}
    targeted_patterns = {
        "EDGE Market Capitalization": r"Market Capitalization\s+([0-9,.]+)\s+Issue Type",
        "EDGE Last Traded Price": r"Last Traded Price\s+([0-9,.]+)\s+Open",
        "EDGE Open": r"Last Traded Price\s+[0-9,.]+\s+Open\s+([0-9,.]+)\s+Previous Close",
        "EDGE High": r"Change\(% Change\).*?\s+High\s+([0-9,.]+)\s+P/E Ratio",
        "EDGE Value": r"P/E Ratio\s*(?:[-0-9,.]*)?\s+Value\s+([0-9,.]+)\s+Low",
        "EDGE Low": r"Value\s+[0-9,.]+\s+Low\s+([0-9,.]+)\s+Sector P/E Ratio",
        "EDGE Volume": r"Volume\s+([0-9,.]+)\s+Average Price",
        "EDGE Average Price": r"Average Price\s+([0-9,.]+)\s+Book Value",
        "EDGE 52-Week High": r"52-Week High\s+([0-9,.]+)\s+52-Week Low",
        "EDGE 52-Week Low": r"52-Week Low\s+([0-9,.]+)\s+P/BV Ratio",
    }
    for key, pattern in targeted_patterns.items():
        match = re.search(pattern, text, flags=re.I | re.S)
        if match:
            fields[key] = match.group(1)
    fields["EDGE Stock URL"] = url
    return fields


def fetch_edge_page(cmpy_id: str, page: str, label: str) -> dict[str, str]:
    if not cmpy_id:
        return {}
    if page.startswith("/"):
        url = f"{PSE_EDGE}{page}?cmpy_id={urllib.parse.quote(cmpy_id)}"
    else:
        url = f"{PSE_EDGE}/companyPage/{page}?cmpy_id={urllib.parse.quote(cmpy_id)}"
    html_text, err = fetch_text(url)
    if not html_text:
        return {f"{label} Error": err or "fetch failed", f"{label} URL": url}
    text = strip_tags(html_text)
    return {f"{label} Summary": text[:5000], f"{label} URL": url}


def edge_metric_pair(label: str, text: str) -> tuple[float | None, float | None]:
    pattern = rf"{re.escape(label)}\s+(\(?[-0-9,.]+\)?)\s+(\(?[-0-9,.]+\)?)"
    match = re.search(pattern, text, flags=re.I)
    if not match:
        return None, None
    return num(match.group(1)), num(match.group(2))


def derive_edge_financials(row: dict[str, Any]) -> dict[str, Any]:
    text = str(row.get("EDGE Financial Reports Summary", ""))
    if not text:
        return {}
    revenue, prev_revenue = edge_metric_pair("Gross Revenue", text)
    net_income, prev_net_income = edge_metric_pair("Net Income/(Loss) After Tax", text)
    liabilities, _ = edge_metric_pair("Total Liabilities", text)
    equity, _ = edge_metric_pair("Stockholders' Equity", text)
    out: dict[str, Any] = {}
    if revenue is not None and prev_revenue not in {None, 0}:
        out["EDGE Revenue Growth"] = round((revenue - prev_revenue) / abs(prev_revenue) * 100, 2)
    if net_income is not None and prev_net_income not in {None, 0}:
        out["EDGE Net Income Growth"] = round((net_income - prev_net_income) / abs(prev_net_income) * 100, 2)
    if net_income is not None and equity not in {None, 0}:
        out["EDGE ROE"] = round(net_income / equity * 100, 2)
    if liabilities is not None and equity not in {None, 0}:
        ratio = liabilities / equity
        out["EDGE Debt To Equity"] = round(ratio, 2)
        if ratio <= 0.75:
            out["EDGE Debt Level"] = "低"
        elif ratio <= 1.5:
            out["EDGE Debt Level"] = "中等"
        else:
            out["EDGE Debt Level"] = "高"
    return out


def fetch_yahoo_chart(symbol: str) -> dict[str, Any]:
    if not symbol:
        return {}
    url = YAHOO_CHART.format(symbol=urllib.parse.quote(symbol)) + "?range=1y&interval=1d"
    text, err = fetch_text(url)
    if not text:
        return {"Yahoo Error": err or "fetch failed", "Yahoo URL": url}
    try:
        data = json.loads(text)
        result = data["chart"]["result"][0]
        quote = result["indicators"]["quote"][0]
        closes = [x for x in quote.get("close", []) if x is not None]
        volumes = [x for x in quote.get("volume", []) if x is not None]
        if not closes:
            return {"Yahoo Error": "no closes", "Yahoo URL": url}
        last = closes[-1]
        ma20 = sum(closes[-20:]) / min(20, len(closes))
        ma50 = sum(closes[-50:]) / min(50, len(closes))
        ma200 = sum(closes[-200:]) / min(200, len(closes))
        avg_value = last * (sum(volumes[-20:]) / min(20, len(volumes))) if volumes else None
        return {
            "Yahoo Symbol": symbol,
            "Yahoo Last Close": round(last, 4),
            "Yahoo 52W High": round(max(closes), 4),
            "Yahoo 52W Low": round(min(closes), 4),
            "Yahoo MA20": round(ma20, 4),
            "Yahoo MA50": round(ma50, 4),
            "Yahoo MA200": round(ma200, 4),
            "Yahoo Avg Daily Value 20D": round(avg_value, 2) if avg_value else "",
            "Yahoo URL": url,
        }
    except (KeyError, IndexError, json.JSONDecodeError) as exc:
        return {"Yahoo Error": str(exc), "Yahoo URL": url}


def merge_auto_data(row: dict[str, Any], ticker_map: dict[str, dict[str, str]], offline: bool) -> dict[str, Any]:
    ticker = str(row.get("Ticker", "")).upper()
    mapped = ticker_map.get(ticker, {})
    merged = dict(row)
    merged["Data Sources"] = "User file"
    merged["EDGE Company ID"] = mapped.get("EDGE Company ID", "")
    merged["Company IR URL"] = mapped.get("Company IR URL", "")

    if offline:
        merged["Auto Fetch Status"] = "offline mode"
        return merged

    edge_id = mapped.get("EDGE Company ID", "")
    if edge_id:
        for fields in [
            fetch_edge_stock(edge_id),
            fetch_edge_page(edge_id, "financial_reports_view.do", "EDGE Financial Reports"),
            fetch_edge_page(edge_id, "/companyDisclosures/form.do", "EDGE Company Disclosures"),
            fetch_edge_page(edge_id, "dividends_and_rights_form.do", "EDGE Dividends Rights"),
        ]:
            merged.update(fields)
            time.sleep(0.4)
        merged.update(derive_edge_financials(merged))
        merged["Data Sources"] += "; PSE EDGE"

    yahoo_symbol = mapped.get("Yahoo Symbol", f"{ticker}.PS")
    yahoo = fetch_yahoo_chart(yahoo_symbol)
    if yahoo:
        merged.update(yahoo)
        merged["Data Sources"] += "; Yahoo delayed chart"

    return merged


def first_number(*values: Any) -> float | None:
    for value in values:
        n = num(value)
        if n is not None:
            return n
    return None


def first_text(*values: Any) -> str:
    missing = {"", "nan", "none", "n/a", "-", "数据不足", "待验证"}
    for value in values:
        if value is None or (isinstance(value, float) and math.isnan(value)):
            continue
        text = str(value).strip()
        if text.lower() not in missing:
            return text
    return ""


def text_has_any(text: Any, keywords: list[str]) -> list[str]:
    hay = str(text or "").lower()
    return [kw for kw in keywords if kw.lower() in hay]


def score_row(row: dict[str, Any], rules: dict[str, Any]) -> dict[str, Any]:
    close = first_number(row.get("Close Price"), row.get("EDGE Last Traded Price"), row.get("Yahoo Last Close"))
    pe = first_number(row.get("PE"), row.get("EDGE P/E Ratio"))
    pb = first_number(row.get("PB"), row.get("EDGE P/BV Ratio"))
    dy = pct(row.get("Dividend Yield"))
    rev = pct(first_text(row.get("Revenue Growth"), row.get("EDGE Revenue Growth")))
    ni = pct(first_text(row.get("Net Income Growth"), row.get("EDGE Net Income Growth")))
    roe = pct(first_text(row.get("ROE"), row.get("EDGE ROE")))
    volume = first_number(row.get("Volume"), row.get("EDGE Volume"))
    value = first_number(row.get("EDGE Value"), row.get("Yahoo Avg Daily Value 20D"))
    high52 = first_number(row.get("52W High"), row.get("EDGE 52-Week High"), row.get("Yahoo 52W High"))
    low52 = first_number(row.get("52W Low"), row.get("EDGE 52-Week Low"), row.get("Yahoo 52W Low"))

    quality = 0
    if rev is not None and rev > 0:
        quality += 1
    if ni is not None and ni > 0:
        quality += 1
    if roe is not None and roe >= 10:
        quality += 1
    if first_text(row.get("Debt Level"), row.get("EDGE Debt Level")).lower() in {"low", "moderate", "低", "中等"}:
        quality += 1

    valuation = 0
    if pe is not None and 0 < pe <= 18:
        valuation += 1
    if pb is not None and 0 < pb <= 2:
        valuation += 1
    if dy is not None and dy >= 3:
        valuation += 1

    liquidity = 0
    if value is not None and value >= rules.get("liquidity_min_value_php", 1_000_000):
        liquidity = 2
    elif volume is not None and volume > 0:
        liquidity = 1

    price_position = "数据不足"
    if close and high52 and low52 and high52 > low52:
        pos = (close - low52) / (high52 - low52)
        if pos <= 0.33:
            price_position = "接近52周低位区域"
        elif pos >= 0.8:
            price_position = "接近52周高位区域"
        else:
            price_position = "52周区间中部"
    else:
        pos = None

    all_notes = " ".join(
        str(row.get(k, ""))
        for k in ["Recent Disclosure", "Risk Notes", "Investment Thesis"]
    )
    risk_hits = text_has_any(all_notes, rules.get("risk_keywords", []))
    catalyst_hits = text_has_any(all_notes, rules.get("catalyst_keywords", []))

    missing_core = sum(x is None for x in [close, pe, pb, rev, ni, roe])
    if missing_core >= 4:
        category, action = "E. 数据不足，继续跟踪", "Need More Data"
    elif risk_hits and (quality <= 1 or liquidity == 0):
        category, action = "D. 减仓/回避", "Avoid"
    elif quality >= 3 and valuation >= 1 and liquidity >= 1 and price_position != "接近52周高位区域":
        category, action = "A. 可考虑买入", "Buy Watch"
    elif quality >= 2 and liquidity >= 1 and price_position == "接近52周高位区域":
        category, action = "B. 等待回调", "Buy Watch"
    elif quality >= 2:
        category, action = "C. 持有观察", "Hold"
    else:
        category, action = "D. 减仓/回避", "Avoid"

    return {
        "Computed Close": close if close is not None else "",
        "Computed PE": pe if pe is not None else "",
        "Computed PB": pb if pb is not None else "",
        "Computed Dividend Yield": dy if dy is not None else "",
        "Computed Revenue Growth": rev if rev is not None else "",
        "Computed Net Income Growth": ni if ni is not None else "",
        "Computed ROE": roe if roe is not None else "",
        "Computed Value": value if value is not None else "",
        "Price Position": price_position,
        "Quality Score": quality,
        "Valuation Score": valuation,
        "Liquidity Score": liquidity,
        "Catalyst Flags": "; ".join(catalyst_hits) or "待验证",
        "Risk Flags": "; ".join(risk_hits) or "未发现自动关键词",
        "Current Category": category,
        "Suggested Action": action,
    }


def market_environment(enriched: list[dict[str, Any]]) -> str:
    psei_rows = [r for r in enriched if str(r.get("Ticker", "")).upper() in {"PSEI", "^PSEI", "PSEI.PS"}]
    if not psei_rows:
        return (
            "PSEi趋势：数据不足，未在输入或自动抓取结果中取得可复核指数序列。\n"
            "成交活跃度：以个股成交额/成交量作替代观察，整体市场成交额待补充。\n"
            "外资流入/流出：数据不足，需补充PSE日度/周度外资买卖数据或券商统计。\n"
            "宏观因素：利率、汇率、通胀、政策与地缘风险需在当次研究时用公开来源复核。\n"
            "仓位倾向：在市场数据不足时默认偏防守，优先观察和分批布局，不一次性满仓。"
        )
    row = psei_rows[0]
    close = num(row.get("Yahoo Last Close") or row.get("Close Price"))
    ma50 = num(row.get("Yahoo MA50"))
    ma200 = num(row.get("Yahoo MA200"))
    trend = "数据不足"
    if close and ma50 and ma200:
        if close > ma50 > ma200:
            trend = "上涨"
        elif close < ma50 < ma200:
            trend = "下跌"
        else:
            trend = "震荡"
    return (
        f"PSEi趋势：{trend}。参考收盘 {close or '数据不足'}，MA50 {ma50 or '数据不足'}，MA200 {ma200 or '数据不足'}。\n"
        "市场成交是否活跃：需结合PSE市场总成交额复核，当前脚本仅给出股票池流动性替代判断。\n"
        "外资流入/流出：数据不足，需补充公开外资净买卖数据。\n"
        "宏观因素：利率、汇率、通胀、政策与地缘风险需在当次研究时用公开来源复核。\n"
        "仓位倾向：若指数稳定且股票池成交改善，可分批布局；若指数跌破均线且外资持续流出，偏观望/防守。"
    )


def safe(value: Any) -> str:
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return "数据不足"
    text = str(value).strip()
    return text if text else "数据不足"


def buy_conditions(row: dict[str, Any]) -> str:
    close = row.get("Computed Close") or "数据不足"
    pos = safe(row.get("Price Position"))
    max_weight = "5%"
    if row.get("Liquidity Score") == 0:
        max_weight = "2%"
    if row.get("Liquidity Score") == 2 and row.get("Quality Score", 0) >= 3:
        max_weight = "10%"
    return (
        f"- 观察价区间：围绕当前参考价 {close}，结合支撑/阻力二次确认；价格位置：{pos}。\n"
        "- 初始买入条件：PSEi稳定、成交不恶化、无重大负面公告，且估值/基本面数据继续成立。\n"
        "- 加仓条件：后续财报确认收入或利润改善，成交放大，且股价突破或回踩关键位不破。\n"
        "- 不买/取消条件：出现停牌、稀释、债务压力、亏损扩大或披露与投资逻辑相反。\n"
        f"- 最大仓位建议：{max_weight}，采用分批，不一次性满仓。\n"
        "- 止损或复核条件：跌破原定逻辑位、基本面假设失效，或出现未预期重大负面公告。"
    )


def sell_conditions(row: dict[str, Any]) -> str:
    return (
        "- 继续持有理由：基本面和原始投资逻辑未被公告或财报否定，且估值未明显透支。\n"
        "- 减仓条件：接近52周高位且估值明显扩张，或成交放大但上涨乏力。\n"
        "- 清仓条件：核心盈利能力恶化、债务/再融资压力显著上升、重大负面公告改变投资逻辑。\n"
        "- 止盈条件：达到原定目标区间，或出现更高确定性的替代机会。\n"
        "- 止损条件：跌破关键逻辑位且无法用基本面解释，或风险公告被确认。\n"
        "- 需要复核的关键假设：收入/利润增长、ROE、负债水平、股息可持续性、行业景气。"
    )


def evidence(row: dict[str, Any]) -> str:
    bits = [
        f"PE={safe(row.get('Computed PE'))}",
        f"PB={safe(row.get('Computed PB'))}",
        f"ROE={safe(row.get('Computed ROE'))}",
        f"收入增长={safe(row.get('Computed Revenue Growth'))}",
        f"利润增长={safe(row.get('Computed Net Income Growth'))}",
        f"流动性评分={safe(row.get('Liquidity Score'))}",
        f"来源={safe(row.get('Data Sources'))}",
    ]
    return "；".join(bits)


def attention_rows(rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
    selected = []
    for row in rows:
        category = row.get("Current Category")
        quality = num(row.get("Quality Score")) or 0
        liquidity = num(row.get("Liquidity Score")) or 0
        valuation = num(row.get("Valuation Score")) or 0
        important = category in {"A. 可考虑买入", "B. 等待回调", "D. 减仓/回避"}
        high_quality = quality >= 4 and liquidity >= 2
        balanced = quality >= 3 and liquidity >= 2 and valuation >= 1
        if important or high_quality or balanced:
            selected.append(row)
    selected.sort(
        key=lambda r: (
            0 if r.get("Current Category") in {"A. 可考虑买入", "B. 等待回调"} else 1,
            0 if r.get("Current Category") == "D. 减仓/回避" else 1,
            -(num(r.get("Quality Score")) or 0),
            r.get("Ticker", ""),
        )
    )
    return selected[:8]


def detailed_analysis(row: dict[str, Any]) -> str:
    ticker = safe(row.get("Ticker"))
    category = safe(row.get("Current Category"))
    action = safe(row.get("Suggested Action"))
    close = safe(row.get("Computed Close"))
    high52 = safe(row.get("EDGE 52-Week High") or row.get("Yahoo 52W High"))
    low52 = safe(row.get("EDGE 52-Week Low") or row.get("Yahoo 52W Low"))
    value = safe(row.get("Computed Value"))
    quality = safe(row.get("Quality Score"))
    valuation = safe(row.get("Valuation Score"))
    liquidity = safe(row.get("Liquidity Score"))
    position = safe(row.get("Price Position"))
    source = safe(row.get("Data Sources"))
    thesis = safe(row.get("Investment Thesis"))
    risks = safe(row.get("Risk Notes"))
    flags = safe(row.get("Risk Flags"))

    if category in {"A. 可考虑买入", "B. 等待回调"}:
        conclusion = f"{ticker} 进入买入观察，但仅在价格和市场条件同时确认后考虑分批。"
        next_action = buy_conditions(row)
    elif category == "D. 减仓/回避":
        conclusion = f"{ticker} 当前更适合谨慎复核或回避，除非后续财报修复核心指标。"
        next_action = sell_conditions(row)
    else:
        conclusion = f"{ticker} 当前适合持有观察，重点看基本面延续性和估值修复空间。"
        next_action = sell_conditions(row)

    return (
        f"一句话结论：{conclusion}\n"
        f"分类与动作：{category}；建议动作 {action}。\n"
        f"关键数据支撑：参考价 {close}；52周高/低 {high52}/{low52}；价格位置 {position}；"
        f"成交额/流动性参考 {value}；质量/估值/流动性评分 {quality}/{valuation}/{liquidity}。\n"
        f"基本面观察：收入增长 {safe(row.get('Computed Revenue Growth'))}；"
        f"净利润增长 {safe(row.get('Computed Net Income Growth'))}；ROE {safe(row.get('Computed ROE'))}；"
        f"债务水平 {safe(row.get('Debt Level') or row.get('EDGE Debt Level'))}。\n"
        f"投资逻辑：{thesis}\n"
        f"主要风险：{risks}；自动风险标记：{flags}。\n"
        f"证据来源：{source}；PSE EDGE股票页 {safe(row.get('EDGE Stock URL'))}；"
        f"财报页 {safe(row.get('EDGE Financial Reports URL'))}。\n"
        "需要继续验证的问题：PE/PB是否可从年报或可靠行情源补齐；近期公告是否存在非经常性收益、再融资、重大项目延期或监管事项；"
        "价格支撑/阻力需用券商、TradingView或Investagrams图表二次确认。\n"
        f"{next_action}"
    )


def report_markdown(rows: list[dict[str, Any]], as_of: str) -> str:
    lines: list[str] = []
    lines.append(f"# 菲律宾PSE股票池研究报告（{as_of}）\n")
    lines.append("## 一、市场环境判断\n")
    lines.append(market_environment(rows) + "\n")

    lines.append("## 二、股票池筛选结果\n")
    for category in [
        "A. 可考虑买入",
        "B. 等待回调",
        "C. 持有观察",
        "D. 减仓/回避",
        "E. 数据不足，继续跟踪",
    ]:
        tickers = [r["Ticker"] for r in rows if r.get("Current Category") == category]
        lines.append(f"- {category}：{', '.join(tickers) if tickers else '无'}")
    lines.append("")

    lines.append("## 三、特别关注股票深度分析\n")
    attention = attention_rows(rows)
    if attention:
        lines.append("筛选规则：进入 Buy Watch、进入 Avoid、或质量评分较高且流动性充足的股票，会进入本节深度分析。")
        lines.append("")
        for row in attention:
            lines.append(f"### {safe(row.get('Ticker'))} - {safe(row.get('Company'))}")
            for block_line in detailed_analysis(row).splitlines():
                if block_line.startswith("- "):
                    lines.append(block_line)
                else:
                    lines.append(f"- {block_line}")
            lines.append("")
    else:
        lines.append("暂无特别关注股票；当前股票池以数据补充和持续跟踪为主。\n")

    lines.append("## 四、股票池逐项分析\n")
    focus = rows[:]
    focus.sort(key=lambda r: (r.get("Suggested Action") == "Need More Data", r.get("Ticker", "")))
    for row in focus:
        lines.append(f"### {safe(row.get('Ticker'))} - {safe(row.get('Company'))}")
        lines.append(f"- 分类：{safe(row.get('Current Category'))}")
        lines.append(f"- 核心理由：质量评分 {safe(row.get('Quality Score'))}，估值评分 {safe(row.get('Valuation Score'))}，流动性评分 {safe(row.get('Liquidity Score'))}，价格位置 {safe(row.get('Price Position'))}。")
        lines.append(f"- 关键数据：{evidence(row)}")
        lines.append(f"- 最近公告或事件：{safe(row.get('Recent Disclosure') or row.get('EDGE Company Disclosures Summary'))[:260]}")
        lines.append(f"- 主要风险：{safe(row.get('Risk Notes'))}；自动风险标记：{safe(row.get('Risk Flags'))}")
        lines.append(f"- 下一步观察点：复核最新PSE EDGE公告、下一期财报、成交额、52周位置、股息/再融资信息。")
        if row.get("Current Category") in {"A. 可考虑买入", "B. 等待回调"}:
            lines.append("\n" + buy_conditions(row))
        else:
            lines.append("\n" + sell_conditions(row))
        lines.append("")

    lines.append("## 五、买入观察清单\n")
    candidates = [r for r in rows if r.get("Current Category") in {"A. 可考虑买入", "B. 等待回调"}]
    if candidates:
        for row in candidates:
            lines.append(f"- {row['Ticker']}：{safe(row.get('Suggested Action'))}。触发条件：PSEi稳定、公告无重大负面、价格接近支撑或突破后回踩确认、基本面数据继续成立。")
    else:
        lines.append("- 暂无，或数据不足以形成买入观察条件。")
    lines.append("")

    lines.append("## 六、卖出/减仓观察清单\n")
    trim = [r for r in rows if r.get("Suggested Action") in {"Trim", "Sell", "Avoid"}]
    if trim:
        for row in trim:
            lines.append(f"- {row['Ticker']}：关注基本面恶化、估值透支、跌破逻辑位、重大负面公告或流动性恶化。")
    else:
        lines.append("- 当前自动规则未识别明确减仓/卖出对象；持仓股票仍需用成本、目标价和原始买入理由复核。")
    lines.append("")

    lines.append("## 七、投资行动表\n")
    lines.append("| Ticker | Company | 当前分类 | 建议动作 | 触发条件 | 关键依据 | 主要风险 | 下次复核日期 |")
    lines.append("|---|---|---|---|---|---|---|---|")
    review_date = (dt.date.fromisoformat(as_of) + dt.timedelta(days=30)).isoformat()
    for row in rows:
        trigger = "条件未满足前仅观察；需PSEi稳定、成交不恶化、公告无重大负面。"
        lines.append(
            f"| {safe(row.get('Ticker'))} | {safe(row.get('Company'))} | {safe(row.get('Current Category'))} | "
            f"{safe(row.get('Suggested Action'))} | {trigger} | {evidence(row)} | "
            f"{safe(row.get('Risk Flags'))} | {review_date} |"
        )

    lines.append("\n## 八、风险提示\n")
    lines.append("以上内容仅为个人投资研究辅助，不构成投资建议；投资决策和风险由我自行承担。")

    lines.append("\n## 九、下次需要补充的数据\n")
    lines.append("- PSEi最近一年日线、市场总成交额、涨跌家数、行业指数表现。")
    lines.append("- 外资净买入/卖出数据，最好包含日度和周度。")
    lines.append("- 每只股票最新PSE EDGE公告链接、年报/季报链接、财报关键表。")
    lines.append("- 持仓成本、仓位、原始买入理由、目标价或复核条件。")
    lines.append("- 手工确认的支撑位、阻力位、52周高低位和异常成交说明。")
    return "\n".join(lines) + "\n"


def register_pdf_font() -> str:
    candidates = [
        Path("C:/Windows/Fonts/msyh.ttc"),
        Path("C:/Windows/Fonts/simsun.ttc"),
        Path("C:/Windows/Fonts/simhei.ttf"),
        Path("C:/Windows/Fonts/arialuni.ttf"),
    ]
    for path in candidates:
        if path.exists():
            pdfmetrics.registerFont(TTFont("CJKFont", str(path)))
            return "CJKFont"
    return "Helvetica"


def paragraph_text(text: Any) -> str:
    raw = safe(text)
    raw = html.escape(raw)
    return raw.replace("\n", "<br/>")


def add_wrapped_table(story: list[Any], rows: list[list[Any]], widths: list[float], styles: dict[str, ParagraphStyle]) -> None:
    wrapped = []
    for row in rows:
        wrapped.append([Paragraph(paragraph_text(cell), styles["TableCell"]) for cell in row])
    table = Table(wrapped, colWidths=widths, repeatRows=1)
    table.setStyle(
        TableStyle(
            [
                ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#E8EEF7")),
                ("TEXTCOLOR", (0, 0), (-1, 0), colors.HexColor("#1F2937")),
                ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#CBD5E1")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
                ("LEFTPADDING", (0, 0), (-1, -1), 4),
                ("RIGHTPADDING", (0, 0), (-1, -1), 4),
                ("TOPPADDING", (0, 0), (-1, -1), 4),
                ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
            ]
        )
    )
    story.append(table)
    story.append(Spacer(1, 0.25 * cm))


def write_pdf_report(rows: list[dict[str, Any]], as_of: str, path: Path) -> None:
    font = register_pdf_font()
    base = getSampleStyleSheet()
    styles = {
        "Title": ParagraphStyle(
            "Title",
            parent=base["Title"],
            fontName=font,
            fontSize=18,
            leading=24,
            alignment=TA_CENTER,
            spaceAfter=14,
        ),
        "Heading": ParagraphStyle(
            "Heading",
            parent=base["Heading2"],
            fontName=font,
            fontSize=13,
            leading=18,
            textColor=colors.HexColor("#0F172A"),
            spaceBefore=10,
            spaceAfter=8,
        ),
        "SubHeading": ParagraphStyle(
            "SubHeading",
            parent=base["Heading3"],
            fontName=font,
            fontSize=11,
            leading=15,
            textColor=colors.HexColor("#1D4ED8"),
            spaceBefore=8,
            spaceAfter=5,
        ),
        "Body": ParagraphStyle("Body", parent=base["BodyText"], fontName=font, fontSize=9.5, leading=14),
        "TableCell": ParagraphStyle("TableCell", parent=base["BodyText"], fontName=font, fontSize=7.2, leading=9),
    }

    doc = SimpleDocTemplate(
        str(path),
        pagesize=A4,
        rightMargin=1.25 * cm,
        leftMargin=1.25 * cm,
        topMargin=1.2 * cm,
        bottomMargin=1.2 * cm,
        title=f"菲律宾PSE股票池综合研究报告 {as_of}",
    )
    story: list[Any] = []
    story.append(Paragraph(f"菲律宾PSE股票池综合研究报告（{as_of}）", styles["Title"]))
    story.append(Paragraph("一、市场环境判断", styles["Heading"]))
    story.append(Paragraph(paragraph_text(market_environment(rows)), styles["Body"]))

    story.append(Paragraph("二、股票池筛选结果", styles["Heading"]))
    summary_rows = [["分类", "股票"]]
    for category in ["A. 可考虑买入", "B. 等待回调", "C. 持有观察", "D. 减仓/回避", "E. 数据不足，继续跟踪"]:
        tickers = [r["Ticker"] for r in rows if r.get("Current Category") == category]
        summary_rows.append([category, ", ".join(tickers) if tickers else "无"])
    add_wrapped_table(story, summary_rows, [4.0 * cm, 13.5 * cm], styles)

    story.append(Paragraph("三、特别关注股票深度分析", styles["Heading"]))
    attention = attention_rows(rows)
    if attention:
        story.append(Paragraph("筛选规则：Buy Watch、Avoid、或质量评分较高且流动性充足的股票进入本节。", styles["Body"]))
        for row in attention:
            story.append(Paragraph(f"{safe(row.get('Ticker'))} - {safe(row.get('Company'))}", styles["SubHeading"]))
            story.append(Paragraph(paragraph_text(detailed_analysis(row)), styles["Body"]))
    else:
        story.append(Paragraph("暂无特别关注股票；当前股票池以数据补充和持续跟踪为主。", styles["Body"]))

    story.append(PageBreak())
    story.append(Paragraph("四、投资行动表", styles["Heading"]))
    action_table = [["Ticker", "分类", "动作", "关键依据", "主要风险"]]
    for row in rows:
        action_table.append(
            [
                safe(row.get("Ticker")),
                safe(row.get("Current Category")),
                safe(row.get("Suggested Action")),
                evidence(row),
                safe(row.get("Risk Flags")),
            ]
        )
    add_wrapped_table(story, action_table, [1.5 * cm, 3.0 * cm, 2.0 * cm, 8.5 * cm, 2.5 * cm], styles)

    story.append(Paragraph("五、下次需要补充的数据", styles["Heading"]))
    story.append(
        Paragraph(
            paragraph_text(
                "PSEi最近一年日线、市场总成交额、涨跌家数、行业指数表现。\n"
                "外资净买入/卖出数据，最好包含日度和周度。\n"
                "每只股票最新PSE EDGE公告链接、年报/季报链接、财报关键表。\n"
                "持仓成本、仓位、原始买入理由、目标价或复核条件。\n"
                "手工确认的支撑位、阻力位、52周高低位和异常成交说明。"
            ),
            styles["Body"],
        )
    )
    story.append(Paragraph("六、风险提示", styles["Heading"]))
    story.append(Paragraph("以上内容仅为个人投资研究辅助，不构成投资建议；投资决策和风险由我自行承担。", styles["Body"]))
    doc.build(story)


def action_rows(rows: list[dict[str, Any]], as_of: str) -> list[dict[str, Any]]:
    review_date = (dt.date.fromisoformat(as_of) + dt.timedelta(days=30)).isoformat()
    out = []
    for row in rows:
        out.append(
            {
                "Ticker": row.get("Ticker", ""),
                "Company": row.get("Company", ""),
                "当前分类": row.get("Current Category", ""),
                "建议动作": row.get("Suggested Action", ""),
                "触发条件": "PSEi稳定、成交不恶化、公告无重大负面，且个股价格/基本面条件满足",
                "关键依据": evidence(row),
                "主要风险": row.get("Risk Flags", ""),
                "下次复核日期": review_date,
            }
        )
    return out


def decision_log_rows(rows: list[dict[str, Any]], as_of: str) -> list[dict[str, Any]]:
    review_date = (dt.date.fromisoformat(as_of) + dt.timedelta(days=30)).isoformat()
    out = []
    for row in rows:
        out.append(
            {
                "Date": as_of,
                "Ticker": row.get("Ticker", ""),
                "Action": row.get("Suggested Action", ""),
                "Price": row.get("Computed Close", ""),
                "Reason": row.get("Current Category", ""),
                "Evidence": evidence(row),
                "Risk": row.get("Risk Flags", ""),
                "Review Date": review_date,
                "Result": "待复盘",
            }
        )
    return out


def run(args: argparse.Namespace) -> int:
    as_of = args.as_of or today_str()
    rules = load_json(CONFIG / "scoring_rules.json")
    ticker_map = load_ticker_map(Path(args.ticker_map))
    df = normalize_input(read_table(Path(args.input)))
    rows = df.fillna("").to_dict("records")

    enriched = []
    for row in rows:
        merged = merge_auto_data(row, ticker_map, args.offline)
        merged.update(score_row(merged, rules))
        enriched.append(merged)

    output_dir = Path(args.output_dir) if args.output_dir else DEFAULT_REPORTS
    output_dir.mkdir(parents=True, exist_ok=True)
    report_path = output_dir / f"pse_research_report_{as_of}.md"
    pdf_path = output_dir / f"pse_research_comprehensive_{as_of}.pdf"
    enriched_path = output_dir / f"enriched_stock_pool_{as_of}.csv"
    action_path = output_dir / f"investment_action_table_{as_of}.csv"
    decision_path = output_dir / f"decision_log_{as_of}.csv"

    report_path.write_text(report_markdown(enriched, as_of), encoding="utf-8")
    write_pdf_report(enriched, as_of, pdf_path)
    write_csv(enriched, enriched_path)
    write_csv(action_rows(enriched, as_of), action_path)
    write_csv(decision_log_rows(enriched, as_of), decision_path)

    print(f"Report: {report_path}")
    print(f"PDF report: {pdf_path}")
    print(f"Enriched data: {enriched_path}")
    print(f"Action table: {action_path}")
    print(f"Decision log: {decision_path}")
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description="PSE personal investment research workflow")
    sub = parser.add_subparsers(dest="command")
    run_p = sub.add_parser("run", help="collect, score, and generate report")
    run_p.add_argument("--input", required=True, help="stock pool CSV/XLSX")
    run_p.add_argument("--ticker-map", default=str(CONFIG / "ticker_map.csv"), help="ticker mapping CSV")
    run_p.add_argument("--output-dir", default="", help="directory for generated reports; default: ./reports")
    run_p.add_argument("--as-of", default="", help="report date YYYY-MM-DD")
    run_p.add_argument("--offline", action="store_true", help="skip network fetch and use input only")
    run_p.set_defaults(func=run)
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    if not hasattr(args, "func"):
        parser.print_help()
        return 2
    return args.func(args)


if __name__ == "__main__":
    sys.exit(main())
