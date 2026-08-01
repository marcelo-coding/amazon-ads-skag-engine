# Amazon Ads SKAG Optimization Engine

A rules based bid optimization engine for Amazon Sponsored Products built around single keyword ad groups, shipped in two forms: a multi account Google Apps Script engine that runs from a Google Sheet dashboard, and a standalone Python optimizer that runs daily from Task Scheduler.

I run single keyword campaigns because they make bid decisions attributable, and once every keyword lives in its own campaign the optimization itself becomes a pure data problem, so this engine encodes the decision rules and applies them on a schedule instead of leaving them to daily manual review.

## How the engine decides

The engine pulls spend, clicks, orders, and cost per click for every target over a configurable lookback window, then sorts targets into bleeders and performers. Bleeders, meaning targets with clicks but no orders, get their bids cut in tiers that scale with how many wasted clicks have accumulated, so light bleeders get a trim while heavy bleeders get cut hard. Performers get bid adjustments proportional to how far their ACoS sits from the target ACoS, anchored to observed CPC with an offset so bids track what clicks actually cost rather than drifting on their own, and a hard CPC cap plus a never bid below floor rule keep every adjustment inside guardrails.

## Apps Script version (multi account)

`apps-script/Code.gs` runs the engine across many accounts from one spreadsheet. The Accounts tab is a horizontal dashboard with one row per account carrying per account overrides for lookback, bid offset, CPC cap, and include or exclude filters, along with a kill switch column and a per row Run Now checkbox. The engine authenticates with Login with Amazon credentials stored in Script Properties, never in source, resolves profile ids from a Profiles tab, and writes a per run log with step by step status columns so a stalled account shows exactly where it stopped. Campaign rename logic rebuilds names deterministically and progressively shortens them to respect the 128 character API limit.

To set it up, create a Google Sheet, paste `Code.gs` into its bound Apps Script project, add `ADS_CLIENT_ID`, `ADS_CLIENT_SECRET`, and `ADS_REFRESH_TOKEN` as Script Properties, lay out the Accounts and Profiles tabs as described in the header comment, and attach a time based trigger.

## Python version (single account daily runner)

`python/daily_skag_optimization.py` is the same no spend pass as a standalone script for a single profile, reading its configuration from an Excel workbook with dropdowns so a non technical operator can adjust lookback, bid offset, and filters without touching code. Credentials come from the environment variables `AMZN_ADS_CLIENT_ID`, `AMZN_ADS_CLIENT_SECRET`, and `AMZN_ADS_REFRESH_TOKEN`, and the script is designed to run daily under Windows Task Scheduler.

## License

MIT
