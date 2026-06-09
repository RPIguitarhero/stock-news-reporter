#!/usr/bin/env python3
"""Gather news about major stock-price moves and write DOCX reports."""

from __future__ import annotations

import argparse
import html
import json
import logging
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any
from urllib.parse import quote_plus

import feedparser
import matplotlib
import requests
import yfinance as yf
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402


APP_DIR = Path(__file__).resolve().parent
DEFAULT_CONFIG_PATH = APP_DIR / "config.json"
DEFAULT_STATE_PATH = APP_DIR / ".stock_news_state.json"
USER_AGENT = "StockNewsReporter/1.0 (+local personal news report)"

REGIONS = {
    "us": {
        "name": "United States",
        "rss": ("en-US", "US", "US:en"),
        "symbols": ["AAPL", "MSFT", "NVDA", "AMZN", "GOOGL", "META", "TSLA", "BRK-B", "JPM", "LLY"],
    },
    "uk": {
        "name": "United Kingdom",
        "rss": ("en-GB", "GB", "GB:en"),
        "symbols": ["SHEL.L", "AZN.L", "HSBA.L", "ULVR.L", "BP.L", "GSK.L", "RIO.L", "DGE.L"],
    },
    "europe": {
        "name": "Europe",
        "rss": ("en-GB", "GB", "GB:en"),
        "symbols": ["ASML.AS", "MC.PA", "SAP.DE", "SIE.DE", "TTE.PA", "OR.PA", "AIR.PA"],
    },
    "china": {
        "name": "China / Hong Kong",
        "rss": ("en-US", "US", "US:en"),
        "symbols": ["0700.HK", "9988.HK", "3690.HK", "1810.HK", "9618.HK", "BABA", "PDD"],
    },
    "japan": {
        "name": "Japan",
        "rss": ("en-US", "US", "US:en"),
        "symbols": ["7203.T", "6758.T", "9984.T", "8306.T", "6861.T", "8035.T"],
    },
    "india": {
        "name": "India",
        "rss": ("en-IN", "IN", "IN:en"),
        "symbols": ["RELIANCE.NS", "TCS.NS", "HDFCBANK.NS", "BHARTIARTL.NS", "ICICIBANK.NS", "INFY.NS"],
    },
}

DEFAULT_CONFIG = {
    "regions": ["us"],
    "extra_symbols": [],
    "move_threshold_percent": 4.0,
    "check_interval_minutes": 60,
    "summary_granularity": "medium",
    "include_charts": True,
    "max_news_per_stock": 5,
    "max_movers": 15,
    "lookback_days": 7,
    "report_directory": "reports",
}

DETAIL_LIMITS = {"brief": 260, "medium": 650, "detailed": 1400}


@dataclass
class Mover:
    symbol: str
    company: str
    previous_close: float
    latest_close: float
    change_percent: float
    history: Any


@dataclass
class NewsItem:
    title: str
    link: str
    source: str
    published: str
    summary: str
    symbol: str
    company: str


def load_config(path: Path) -> dict[str, Any]:
    if not path.exists():
        save_json(path, DEFAULT_CONFIG)
        logging.info("Created default configuration at %s", path)
    with path.open("r", encoding="utf-8") as handle:
        config = DEFAULT_CONFIG | json.load(handle)
    validate_config(config)
    return config


def save_json(path: Path, data: dict[str, Any]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8") as handle:
        json.dump(data, handle, indent=2)


def validate_config(config: dict[str, Any]) -> None:
    if not config["regions"]:
        raise ValueError("At least one region must be configured")
    unknown = set(config["regions"]) - set(REGIONS)
    if unknown:
        raise ValueError(f"Unknown regions: {', '.join(sorted(unknown))}")
    if config["summary_granularity"] not in DETAIL_LIMITS:
        raise ValueError("summary_granularity must be brief, medium, or detailed")
    if float(config["move_threshold_percent"]) <= 0:
        raise ValueError("move_threshold_percent must be greater than zero")
    if int(config["check_interval_minutes"]) <= 0:
        raise ValueError("check_interval_minutes must be greater than zero")


def symbols_for_config(config: dict[str, Any]) -> list[str]:
    symbols = list(config.get("extra_symbols", []))
    for region in config["regions"]:
        symbols.extend(REGIONS[region]["symbols"])
    return list(dict.fromkeys(symbols))


def fetch_mover(symbol: str, threshold: float) -> Mover | None:
    ticker = yf.Ticker(symbol)
    history = ticker.history(period="1mo", auto_adjust=False)
    closes = history["Close"].dropna()
    if len(closes) < 2:
        return None
    previous, latest = float(closes.iloc[-2]), float(closes.iloc[-1])
    change = ((latest - previous) / previous) * 100
    if abs(change) < threshold:
        return None
    try:
        company = ticker.get_info().get("shortName") or symbol
    except Exception:
        company = symbol
    return Mover(symbol, company, previous, latest, change, history)


def find_movers(config: dict[str, Any]) -> list[Mover]:
    symbols = symbols_for_config(config)
    threshold = float(config["move_threshold_percent"])
    movers: list[Mover] = []
    with ThreadPoolExecutor(max_workers=min(10, len(symbols))) as executor:
        futures = {executor.submit(fetch_mover, symbol, threshold): symbol for symbol in symbols}
        for future in as_completed(futures):
            symbol = futures[future]
            try:
                mover = future.result()
                if mover:
                    movers.append(mover)
            except Exception as exc:
                logging.warning("Could not check %s: %s", symbol, exc)
    movers.sort(key=lambda item: abs(item.change_percent), reverse=True)
    return movers[: int(config["max_movers"])]


def strip_html(value: str) -> str:
    text = re.sub(r"<[^>]+>", " ", html.unescape(value or ""))
    return re.sub(r"\s+", " ", text).strip()


def shorten_summary(value: str, granularity: str) -> str:
    clean = strip_html(value)
    limit = DETAIL_LIMITS[granularity]
    if len(clean) <= limit:
        return clean
    shortened = clean[:limit].rsplit(" ", 1)[0]
    return shortened.rstrip(".,;:") + "..."


def google_news_url(query: str, region: str, lookback_days: int) -> str:
    language, country, edition = REGIONS[region]["rss"]
    full_query = f'{query} stock when:{lookback_days}d'
    return (
        "https://news.google.com/rss/search"
        f"?q={quote_plus(full_query)}&hl={language}&gl={country}&ceid={edition}"
    )


def fetch_news_for_mover(mover: Mover, region: str, config: dict[str, Any]) -> list[NewsItem]:
    url = google_news_url(f'"{mover.company}" OR "{mover.symbol}"', region, int(config["lookback_days"]))
    response = requests.get(url, headers={"User-Agent": USER_AGENT}, timeout=20)
    response.raise_for_status()
    feed = feedparser.parse(response.content)
    items: list[NewsItem] = []
    for entry in feed.entries[: int(config["max_news_per_stock"])]:
        source = entry.get("source", {}).get("title", "Unknown source")
        items.append(
            NewsItem(
                title=strip_html(entry.get("title", "Untitled")),
                link=entry.get("link", ""),
                source=source,
                published=entry.get("published", "Publication time unavailable"),
                summary=shorten_summary(entry.get("summary", ""), config["summary_granularity"]),
                symbol=mover.symbol,
                company=mover.company,
            )
        )
    return items


def region_for_symbol(symbol: str, configured_regions: list[str]) -> str:
    for region in configured_regions:
        if symbol in REGIONS[region]["symbols"]:
            return region
    return configured_regions[0]


def gather_news(movers: list[Mover], config: dict[str, Any]) -> list[NewsItem]:
    news: list[NewsItem] = []
    with ThreadPoolExecutor(max_workers=min(8, max(1, len(movers)))) as executor:
        futures = {
            executor.submit(
                fetch_news_for_mover,
                mover,
                region_for_symbol(mover.symbol, config["regions"]),
                config,
            ): mover
            for mover in movers
        }
        for future in as_completed(futures):
            mover = futures[future]
            try:
                news.extend(future.result())
            except Exception as exc:
                logging.warning("Could not fetch news for %s: %s", mover.symbol, exc)
    return news


def load_seen_links(path: Path) -> set[str]:
    if not path.exists():
        return set()
    try:
        with path.open("r", encoding="utf-8") as handle:
            return set(json.load(handle).get("seen_links", []))
    except (json.JSONDecodeError, OSError):
        return set()


def save_seen_links(path: Path, links: set[str]) -> None:
    save_json(path, {"seen_links": sorted(links)[-5000:]})


def add_hyperlink(paragraph: Any, text: str, url: str) -> None:
    part = paragraph.part
    relationship_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), relationship_id)
    run = OxmlElement("w:r")
    properties = OxmlElement("w:rPr")
    color = OxmlElement("w:color")
    color.set(qn("w:val"), "0563C1")
    underline = OxmlElement("w:u")
    underline.set(qn("w:val"), "single")
    properties.extend([color, underline])
    run.append(properties)
    text_element = OxmlElement("w:t")
    text_element.text = text
    run.append(text_element)
    hyperlink.append(run)
    paragraph._p.append(hyperlink)


def create_mover_chart(movers: list[Mover], path: Path) -> None:
    ordered = sorted(movers, key=lambda item: item.change_percent)
    colors = ["#c0392b" if item.change_percent < 0 else "#16834a" for item in ordered]
    fig, axis = plt.subplots(figsize=(9, max(3.5, len(ordered) * 0.42)))
    axis.barh([item.symbol for item in ordered], [item.change_percent for item in ordered], color=colors)
    axis.axvline(0, color="#555555", linewidth=0.8)
    axis.set_xlabel("Latest daily change (%)")
    axis.set_title("Major Stock Price Moves")
    axis.grid(axis="x", alpha=0.25)
    fig.tight_layout()
    fig.savefig(path, dpi=160)
    plt.close(fig)


def create_history_chart(mover: Mover, path: Path) -> None:
    fig, axis = plt.subplots(figsize=(8, 3.2))
    axis.plot(mover.history.index, mover.history["Close"], color="#2864a5", linewidth=2)
    axis.set_title(f"{mover.company} ({mover.symbol}) - One-Month Close")
    axis.set_ylabel("Price")
    axis.grid(alpha=0.25)
    fig.autofmt_xdate()
    fig.tight_layout()
    fig.savefig(path, dpi=150)
    plt.close(fig)


def generate_report(movers: list[Mover], news: list[NewsItem], config: dict[str, Any]) -> Path:
    report_dir = Path(config["report_directory"]).expanduser()
    if not report_dir.is_absolute():
        report_dir = APP_DIR / report_dir
    report_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    report_path = report_dir / f"stock_news_{stamp}.docx"
    chart_dir = report_dir / ".report_charts"
    chart_dir.mkdir(exist_ok=True)

    document = Document()
    document.core_properties.title = "Major Stock Price Change News"
    document.add_heading("Major Stock Price Change News", 0)
    document.add_paragraph(
        f"Generated {datetime.now().astimezone().strftime('%Y-%m-%d %H:%M %Z')} | "
        f"Regions: {', '.join(REGIONS[r]['name'] for r in config['regions'])} | "
        f"Move threshold: {float(config['move_threshold_percent']):g}%"
    )

    document.add_heading("Market Move Summary", level=1)
    if not movers:
        document.add_paragraph("No tracked stocks crossed the configured move threshold.")
    else:
        table = document.add_table(rows=1, cols=5)
        table.style = "Light Shading Accent 1"
        headers = ["Symbol", "Company", "Previous", "Latest", "Change"]
        for cell, label in zip(table.rows[0].cells, headers):
            cell.text = label
        for mover in movers:
            cells = table.add_row().cells
            values = [
                mover.symbol,
                mover.company,
                f"{mover.previous_close:,.2f}",
                f"{mover.latest_close:,.2f}",
                f"{mover.change_percent:+.2f}%",
            ]
            for cell, value in zip(cells, values):
                cell.text = value

    if config["include_charts"] and movers:
        mover_chart = chart_dir / f"moves_{stamp}.png"
        create_mover_chart(movers, mover_chart)
        document.add_picture(str(mover_chart), width=Inches(6.6))

    document.add_heading("Related News", level=1)
    news_by_symbol: dict[str, list[NewsItem]] = {}
    for item in news:
        news_by_symbol.setdefault(item.symbol, []).append(item)

    if not news:
        document.add_paragraph("No matching news articles were found.")
    for mover in movers:
        related = news_by_symbol.get(mover.symbol, [])
        if not related:
            continue
        document.add_heading(
            f"{mover.company} ({mover.symbol}) {mover.change_percent:+.2f}%",
            level=2,
        )
        if config["include_charts"]:
            history_chart = chart_dir / f"{re.sub(r'[^A-Za-z0-9_.-]', '_', mover.symbol)}_{stamp}.png"
            create_history_chart(mover, history_chart)
            document.add_picture(str(history_chart), width=Inches(6.2))
        for item in related:
            paragraph = document.add_paragraph(style="List Bullet")
            title_run = paragraph.add_run(item.title)
            title_run.bold = True
            paragraph.add_run(f"\n{item.source} | {item.published}")
            if item.summary:
                paragraph.add_run(f"\n{item.summary}")
            if item.link:
                paragraph.add_run("\n")
                add_hyperlink(paragraph, "Open article", item.link)

    styles = document.styles
    styles["Normal"].font.name = "Aptos"
    styles["Normal"].font.size = Pt(10)
    document.save(report_path)
    return report_path


def run_update(config: dict[str, Any], only_new: bool) -> Path:
    logging.info("Checking %d symbols for major moves...", len(symbols_for_config(config)))
    movers = find_movers(config)
    logging.info("Found %d stocks above the configured threshold.", len(movers))
    news = gather_news(movers, config) if movers else []

    seen = load_seen_links(DEFAULT_STATE_PATH)
    if only_new:
        news = [item for item in news if item.link not in seen]
    seen.update(item.link for item in news if item.link)
    save_seen_links(DEFAULT_STATE_PATH, seen)

    report = generate_report(movers, news, config)
    logging.info("Created report: %s", report)
    return report


def prompt(current: Any, label: str) -> str:
    value = input(f"{label} [{current}]: ").strip()
    return value if value else str(current)


def configure(path: Path) -> None:
    config = load_config(path)
    print("Available regions:", ", ".join(REGIONS))
    regions = prompt(",".join(config["regions"]), "Regions (comma separated)")
    config["regions"] = [item.strip().lower() for item in regions.split(",") if item.strip()]
    symbols = prompt(",".join(config["extra_symbols"]), "Extra ticker symbols (comma separated)")
    config["extra_symbols"] = [item.strip().upper() for item in symbols.split(",") if item.strip()]
    config["move_threshold_percent"] = float(
        prompt(config["move_threshold_percent"], "Major move threshold (%)")
    )
    config["check_interval_minutes"] = int(
        prompt(config["check_interval_minutes"], "Watch interval (minutes)")
    )
    config["summary_granularity"] = prompt(
        config["summary_granularity"], "Summary detail (brief/medium/detailed)"
    ).lower()
    charts = prompt("yes" if config["include_charts"] else "no", "Include charts (yes/no)")
    config["include_charts"] = charts.lower() in {"yes", "y", "true", "1"}
    config["report_directory"] = prompt(config["report_directory"], "Report save directory")
    validate_config(config)
    save_json(path, config)
    print(f"Saved configuration to {path}")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--config", type=Path, default=DEFAULT_CONFIG_PATH, help="Path to JSON configuration")
    parser.add_argument("--verbose", action="store_true", help="Show detailed status messages")
    subparsers = parser.add_subparsers(dest="command", required=True)
    subparsers.add_parser("configure", help="Interactively edit configuration")
    update_parser = subparsers.add_parser("update", help="Gather news and create one report now")
    update_parser.add_argument("--only-new", action="store_true", help="Exclude news already reported")
    watch_parser = subparsers.add_parser("watch", help="Continuously check and create reports")
    watch_parser.add_argument("--run-immediately", action="store_true", help="Run once before the first wait")
    return parser


def main() -> int:
    args = build_parser().parse_args()
    logging.basicConfig(
        level=logging.DEBUG if args.verbose else logging.INFO,
        format="%(asctime)s | %(levelname)s | %(message)s",
        datefmt="%H:%M:%S",
    )
    try:
        if args.command == "configure":
            configure(args.config)
            return 0

        config = load_config(args.config)
        if args.command == "update":
            run_update(config, args.only_new)
            return 0

        interval_seconds = int(config["check_interval_minutes"]) * 60
        if args.run_immediately:
            run_update(config, only_new=True)
        logging.info("Watching every %s minutes. Press Ctrl+C to stop.", config["check_interval_minutes"])
        while True:
            time.sleep(interval_seconds)
            try:
                run_update(config, only_new=True)
            except Exception:
                logging.exception("Update failed; the watcher will try again next interval.")
    except KeyboardInterrupt:
        logging.info("Stopped.")
        return 0
    except Exception as exc:
        logging.error("%s", exc)
        return 1


if __name__ == "__main__":
    sys.exit(main())
