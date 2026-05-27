# Laptop Price Comparison Scraper

Compares laptop prices between **Tokopedia** and **Bukalapak** for a list of 30 laptop models. Outputs a formatted Excel spreadsheet with prices, sellers, ratings, and URLs from both marketplaces.

## Features

- Searches both Tokopedia and Bukalapak for each laptop model
- Fuzzy matching to find the best product match
- CAPTCHA/block detection with automatic retry on a fresh page
- Checkpoint/resume — if interrupted or crashed, re-run to pick up where you left off
- Outputs formatted `.xlsx` with:
  - Price, seller, rating, and URL for each marketplace
  - Price difference calculation
  - Green highlighting on the cheapest source
  - Auto-filter and frozen headers
- Marks unfound products as `NOT FOUND` (never skips them)
- Rate limiting to avoid being blocked

## Requirements

- Python 3.10+
- Chromium browser (installed via Playwright)
- **Residential IP recommended** — datacenter IPs are blocked by both sites

## Setup

```bash
pip install -r requirements.txt
python -m playwright install chromium
```

## Usage

```bash
# Run the scraper (outputs laptop_price_comparison.xlsx)
python scraper.py

# Custom output path
python scraper.py --output results/may_2026.xlsx

# Debug mode — saves screenshots and page source to ./debug/
python scraper.py --debug

# Resume after crash — just re-run, checkpoint is automatic
python scraper.py
```

### CLI Options

| Flag | Description |
|------|-------------|
| `--output`, `-o` | Output Excel file path (default: `laptop_price_comparison.xlsx`) |
| `--debug` | Save screenshots and page source to `./debug/` for inspection |

## Output

The script generates an Excel file with columns:

| Column | Description |
|--------|-------------|
| Laptop Model | The search query model name |
| Tokopedia Price (Rp) | Best matching product price on Tokopedia |
| Tokopedia Seller | Seller/shop name |
| Tokopedia Rating | Product rating |
| Tokopedia URL | Direct link to the product |
| Bukalapak Price (Rp) | Best matching product price on Bukalapak |
| Bukalapak Seller | Seller/shop name |
| Bukalapak Rating | Product rating |
| Bukalapak URL | Direct link to the product |
| Price Difference (Rp) | Absolute price difference |
| Cheapest Source | Which marketplace has the lower price (highlighted green) |

## Customizing Laptop Models

Edit `laptop_models.txt` — one model per line:

```
ASUS ROG Strix G16 2024
Lenovo IdeaPad Slim 3 15IRH8
Apple MacBook Air M3
```

## Troubleshooting

**All results show NOT FOUND:**
- You are likely running from a datacenter/cloud IP. Both Tokopedia and Bukalapak block non-residential IPs.
- Run from your local machine with a residential internet connection.

**CAPTCHA detected:**
- The scraper retries automatically with a fresh browser page.
- If CAPTCHAs persist, increase the delay between requests in `REQUEST_DELAY_RANGE`.

**Crashed mid-run:**
- Progress is saved to `.checkpoint.json` after each model.
- Re-run the same command to resume from where it stopped.

## Tech Stack

- [Playwright](https://playwright.dev/python/) — headless browser automation
- [RapidFuzz](https://github.com/maxbachmann/RapidFuzz) — fuzzy string matching
- [openpyxl](https://openpyxl.readthedocs.io/) — Excel file generation
