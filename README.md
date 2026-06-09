# Stock News Reporter

A Windows-friendly Python CLI that detects major daily moves among widely followed
stocks, finds related regional news, and creates timestamped Microsoft Word
(`.docx`) reports with optional charts.

It uses common open-source libraries and does not require a paid API key:

- `yfinance` for recent market prices
- `requests` and `feedparser` for Google News RSS results
- `python-docx` for Word reports
- `matplotlib` for charts

## Windows 11 Setup

Install Python 3.11 or newer, then open PowerShell in this folder:

```powershell
py -m venv .venv
.\.venv\Scripts\Activate.ps1
py -m pip install -r requirements.txt
```

If PowerShell blocks virtual-environment activation, run:

```powershell
Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
.\.venv\Scripts\Activate.ps1
```

## Configure

Run the interactive configuration editor:

```powershell
py stock_news_reporter.py configure
```

Configuration options include:

- Regions: `us`, `uk`, `europe`, `china`, `japan`, and `india`
- Extra Yahoo Finance ticker symbols
- Percentage move that counts as major
- Scheduled check interval
- Summary granularity: `brief`, `medium`, or `detailed`
- Whether reports include charts
- Report save directory

The first command creates `config.json`. Advanced options such as
`max_news_per_stock`, `max_movers`, and `lookback_days` can be edited directly
in that JSON file. See `config.example.json` for the full format.

## Create A One-Time Report

Gather current price movers and related news immediately:

```powershell
py stock_news_reporter.py update
```

Exclude articles already included in an earlier run:

```powershell
py stock_news_reporter.py update --only-new
```

## Check Continuously

Start a long-running watcher using the configured interval:

```powershell
py stock_news_reporter.py watch --run-immediately
```

Leave the PowerShell window open. Stop it with `Ctrl+C`.

For unattended use, create a Windows Task Scheduler task that runs:

```text
C:\full\path\to\.venv\Scripts\python.exe C:\full\path\to\stock_news_reporter.py watch --run-immediately
```

Set the task's **Start in** directory to this project folder.

## Notes

- Default regional symbol lists intentionally focus on large, widely followed
  companies. Add any desired symbols through `configure` or `config.json`.
- News summaries are based on RSS descriptions, so their length and content
  depend on the publisher's feed.
- Market data and Google News RSS are public services and may occasionally
  throttle requests or change behavior.
- This tool is for news monitoring, not investment advice.
