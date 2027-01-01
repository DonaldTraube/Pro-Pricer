# OpenARCH-R Pro Pricer

Python desktop application for ROM (Rough Order of Magnitude) pricing and labor planning on government and commercial contracts.

## What it does

- Builds and manages bills of materials with historical price tracking
- Calculates labor category (LCAT) costs with wrap rates (fringe, overhead, G&A, profit)
- Supports time-phased labor allocations across a period of performance
- Applies risk buffers and margin targets
- Integrates with QuickBooks for price history (optional; credentials required)
- Exports professional ROM summaries to Excel
- Includes a dashboard for cost and margin visibility

## Features

- **ROM Build tab** — import or enter BOM lines, apply surcharges based on lead time, and calculate risk-adjusted totals
- **Labor tab** — define labor categories, base rates, and wrap rates; allocate hours by period
- **Time Phase tab** — spread costs across the period of performance
- **Dashboard** — summary charts of material, labor, and total cost
- **Project save/load** — persist a full pricing scenario as JSON

## Requirements

```
tkinter (included with Python)
openpyxl
python-dateutil
matplotlib
requests
```

Install with:

```bash
pip install openpyxl python-dateutil matplotlib requests
```

## Run

```bash
python pro_pricer.py
```

## QuickBooks integration (optional)

The app can pull historical prices from QuickBooks Online. Set these environment variables before running:

```bash
export QBO_CLIENT_ID="your_client_id"
export QBO_CLIENT_SECRET="your_client_secret"
```

Tokens are stored locally in `~/.openarch_qbo_tokens.json`.

## Notes

This is a personal project built to support contract pricing and labor forecasting. It demonstrates Python desktop application development, financial modeling, data cleaning, and integration with external APIs.
