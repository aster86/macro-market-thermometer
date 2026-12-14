# Macro Market Thermometer (주간 시장 온도계)

An automated macro, credit, and equity valuation benchmark tool that maps 12 core market indicators onto their historical percentile ranges (2000–present, `0 = Crisis` to `100 = Overheat`) and tracks 5 credit-stress regime triggers.

![Macro Market Thermometer Range Bar](docs/시장온도계-레인지바-latest.png)

## Features

- **12 Historical Percentile Indicators** (0 = Crisis ↔ 100 = Overheat):
  - **Credit Spreads**: US High Yield OAS (`BAMLH0A0HYM2`), Moody's Baa−10Y (`BAA10Y`), Baa−Aaa (`BAA` − `AAA`)
  - **Rates & Curve**: US 10Y Treasury (`DGS10`), 10Y Real Yield (`DFII10`), 10Y−2Y Spread (`T10Y2Y`)
  - **Volatility & Drawdown**: VIX (`VIXCLS`), S&P 500 Drawdown (`^GSPC`), Nasdaq Drawdown (`^IXIC`)
  - **Debt & Valuation**: Federal Debt/GDP (`GFDEGDQ188S`), Shiller CAPE, CAPE Earnings Yield − 10Y Real Yield
- **Regime Trajectory Tracking**: Plots historical crisis/overheat regime markers (2000 Dot-com, 2008 GFC, 2020 COVID, 2022 Tightening) alongside the recent 4-point trajectory (`3M → 1M → 1W → Now`).
- **5 Credit Stress Triggers**: Monitors HY OAS (`320↓ / 450↑ bp`), IG OAS (`90↓ / 130↑ bp`), CCC Yield (`16%↑`), Baa−10Y (`180↑ bp`), and 10Y−2Y re-inversion.
- **Zero-Key Public Data Pipeline**: Fetches directly from FRED CSV endpoints, Yahoo Finance chart API, and Robert Shiller's dataset with automatic fallback and JSON summary output (`market/weekly_summary.json`).

## Quick Start

```bash
pip install -r requirements.txt

# Fetch latest data, compute percentiles & triggers, and generate chart + JSON
python3 market/weekly_thermometer.py

# Run using locally cached CSVs only
python3 market/weekly_thermometer.py --offline

# Generate JSON summary only (skip chart rendering)
python3 market/weekly_thermometer.py --no-chart
```

## Outputs

- `docs/시장온도계-레인지바-latest.png` — High-resolution (2160×3720) mobile-friendly range-bar chart with automated regime interpretation.
- `market/weekly_summary.json` — Machine-readable summary including WoW/MoM value & percentile deltas, trigger states, and data freshness warnings.

## License

MIT License — see [LICENSE](LICENSE) for details.
