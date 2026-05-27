import argparse
import json
import time
import random
import logging
import re
from pathlib import Path
from datetime import datetime
from urllib.parse import quote_plus

from rapidfuzz import fuzz
from openpyxl import Workbook
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)

LAPTOP_MODELS_FILE = Path(__file__).parent / "laptop_models.txt"
OUTPUT_FILE = Path(__file__).parent / "laptop_price_comparison.xlsx"
DEBUG_DIR = Path(__file__).parent / "debug"
CHECKPOINT_FILE = Path(__file__).parent / ".checkpoint.json"

FUZZY_MATCH_THRESHOLD = 45
REQUEST_DELAY_RANGE = (2, 5)
MAX_RETRIES = 2

CAPTCHA_SIGNALS = [
    "captcha", "verify", "robot", "unusual traffic",
    "blocked", "challenge", "recaptcha", "hcaptcha",
]


def load_laptop_models() -> list[str]:
    with open(LAPTOP_MODELS_FILE) as f:
        return [line.strip() for line in f if line.strip()]


def _rate_limit():
    time.sleep(random.uniform(*REQUEST_DELAY_RANGE))


def _parse_price(price_str: str) -> int:
    if not price_str:
        return 0
    return int(re.sub(r"[^\d]", "", price_str) or 0)


def _is_blocked(page) -> bool:
    try:
        text = page.evaluate("document.body ? document.body.innerText.toLowerCase() : ''")
        return any(sig in text for sig in CAPTCHA_SIGNALS)
    except Exception:
        return False


def _save_checkpoint(results: list[dict]):
    CHECKPOINT_FILE.write_text(json.dumps(results, ensure_ascii=False, indent=2))
    log.info("Checkpoint saved (%d models)", len(results))


def _load_checkpoint() -> list[dict]:
    if CHECKPOINT_FILE.exists():
        data = json.loads(CHECKPOINT_FILE.read_text())
        log.info("Resuming from checkpoint (%d models already done)", len(data))
        return data
    return []


def _clear_checkpoint():
    if CHECKPOINT_FILE.exists():
        CHECKPOINT_FILE.unlink()


def _best_match(query: str, products: list[dict], source: str) -> dict | None:
    query_lower = query.lower()
    best = None
    best_score = 0

    for p in products:
        name = p.get("name", "")
        score = fuzz.token_set_ratio(query_lower, name.lower())
        if score > best_score:
            best_score = score
            best = p

    if best and best_score >= FUZZY_MATCH_THRESHOLD:
        price_int = best.get("priceInt", 0)
        shop_name = best.get("shop", {}).get("name", "N/A") or "N/A"
        rating = best.get("rating", 0)
        if isinstance(rating, str):
            try:
                rating = float(rating)
            except ValueError:
                rating = 0

        url = best.get("url", "")
        log.info(
            "%s match for '%s': '%s' (score=%d, price=Rp%s)",
            source.capitalize(), query, best.get("name", ""),
            best_score, f"{price_int:,}",
        )
        return {
            "name": best.get("name", ""),
            "price": price_int,
            "seller": shop_name,
            "rating": rating,
            "url": url,
            "match_score": best_score,
        }

    log.warning("%s: no good match for '%s' (best_score=%d)", source, query, best_score)
    return None


# ============================================================================
# Playwright-based scrapers (works from residential IPs)
# ============================================================================

TOKOPEDIA_SEARCH_URL = "https://www.tokopedia.com/search?q={query}&st=product"
BUKALAPAK_SEARCH_URL = "https://www.bukalapak.com/products?search%5Bkeywords%5D={query}"


def _create_browser(pw):
    browser = pw.chromium.launch(
        headless=True,
        args=[
            "--disable-setuid-sandbox",
            "--disable-blink-features=AutomationControlled",
            "--disable-dev-shm-usage",
        ],
    )
    context = browser.new_context(
        viewport={"width": 1366, "height": 768},
        user_agent=(
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) "
            "Chrome/125.0.0.0 Safari/537.36"
        ),
        locale="id-ID",
        timezone_id="Asia/Jakarta",
    )
    context.add_init_script("""
        Object.defineProperty(navigator, 'webdriver', { get: () => false });
        Object.defineProperty(navigator, 'plugins', { get: () => [1, 2, 3, 4, 5] });
        Object.defineProperty(navigator, 'languages', { get: () => ['id-ID', 'id', 'en-US', 'en'] });
        window.chrome = { runtime: {} };
    """)
    return browser, context


def search_tokopedia_pw(context, page, query: str, debug: bool = False) -> dict | None:
    from playwright.sync_api import TimeoutError as PwTimeout
    url = TOKOPEDIA_SEARCH_URL.format(query=quote_plus(query))

    for attempt in range(1, MAX_RETRIES + 1):
        try:
            page.goto(url, wait_until="domcontentloaded", timeout=45000)
            page.wait_for_timeout(4000)
            page.evaluate("window.scrollTo(0, 1000)")
            page.wait_for_timeout(2000)

            if _is_blocked(page):
                log.warning("Tokopedia: CAPTCHA/block detected for '%s' (attempt %d/%d)", query, attempt, MAX_RETRIES)
                if attempt < MAX_RETRIES:
                    page.close()
                    page = context.new_page()
                    _rate_limit()
                    continue
                return None

            if debug:
                DEBUG_DIR.mkdir(exist_ok=True)
                slug = re.sub(r"[^a-z0-9]+", "_", query.lower())[:40]
                page.screenshot(path=str(DEBUG_DIR / f"tp_{slug}.png"))
                with open(DEBUG_DIR / f"tp_{slug}.txt", "w") as f:
                    f.write(page.content())

            products = _extract_tokopedia_products(page)
            if products:
                return _best_match(query, products, source="tokopedia")

            if attempt < MAX_RETRIES:
                log.warning("Tokopedia: 0 products for '%s', retrying with fresh page (%d/%d)", query, attempt, MAX_RETRIES)
                page.close()
                page = context.new_page()
                _rate_limit()
                continue

            log.warning("Tokopedia: no results for '%s' after %d attempts", query, MAX_RETRIES)
            return None

        except PwTimeout:
            log.error("Tokopedia timeout for '%s' (attempt %d/%d)", query, attempt, MAX_RETRIES)
            if attempt < MAX_RETRIES:
                page.close()
                page = context.new_page()
                _rate_limit()
                continue
            return None
        except Exception as e:
            log.error("Tokopedia failed for '%s': %s", query, e)
            return None

    return None


def _extract_tokopedia_products(page) -> list[dict]:
    products = []

    try:
        result = page.evaluate("""() => {
            const products = [];
            // Try multiple selector strategies for Tokopedia's dynamic class names
            const selectors = [
                '[data-testid="master-product-card"]',
                '[data-testid="divProductWrapper"]',
                'div[data-testid="lstCL2ProductList"] > div',
                '.pcv3__container',
                '.prd_container-card',
            ];

            let cards = [];
            for (const sel of selectors) {
                cards = document.querySelectorAll(sel);
                if (cards.length > 0) break;
            }

            for (const card of cards) {
                try {
                    // Product name
                    const nameEl = card.querySelector('[data-testid="spnSRPProdName"]')
                        || card.querySelector('[data-testid="linkProductName"]')
                        || card.querySelector('.prd_link-product-name')
                        || card.querySelector('span[class*="_0VGbC"]')
                        || card.querySelector('span[class*="OWMci"]');

                    // Price
                    const priceEl = card.querySelector('[data-testid="spnSRPProdPrice"]')
                        || card.querySelector('[data-testid="linkProductPrice"]')
                        || card.querySelector('.prd_link-product-price')
                        || card.querySelector('span[class*="nVCJk"]')
                        || card.querySelector('span[class*="h66vau"]');

                    // Shop name
                    const shopEl = card.querySelector('[data-testid="spnSRPProdShop"]')
                        || card.querySelector('[data-testid="linkProductShopName"]')
                        || card.querySelector('.prd_link-shop-name')
                        || card.querySelector('span[class*="ywdpwd"]');

                    // URL
                    const linkEl = card.querySelector('a[data-testid="lnkProductContainer"]')
                        || card.querySelector('a[href*="tokopedia.com"]')
                        || card.querySelector('a');

                    // Rating
                    const ratingEl = card.querySelector('[data-testid="spnSRPProdRating"]')
                        || card.querySelector('span[class*="t70v7i"]')
                        || card.querySelector('.prd_rating');

                    const name = nameEl ? nameEl.innerText.trim() : '';
                    const priceText = priceEl ? priceEl.innerText.trim() : '';
                    const shop = shopEl ? shopEl.innerText.trim() : '';
                    const url = linkEl ? linkEl.href : '';
                    const rating = ratingEl ? ratingEl.innerText.trim() : '0';

                    if (name && priceText && priceText.includes('Rp')) {
                        products.push({ name, priceText, shop, url, rating });
                    }
                } catch(e) {}
            }

            // Fallback: try to find products from any visible price elements
            if (products.length === 0) {
                const allLinks = document.querySelectorAll('a[href*="/promo/"], a[href*="tokopedia.com/"]');
                for (const a of allLinks) {
                    const spans = a.querySelectorAll('span');
                    let name = '', priceText = '';
                    for (const s of spans) {
                        const text = s.innerText.trim();
                        if (text.startsWith('Rp') && !priceText) priceText = text;
                        else if (text.length > 10 && !text.startsWith('Rp') && !name) name = text;
                    }
                    if (name && priceText) {
                        products.push({ name, priceText, shop: '', url: a.href, rating: '0' });
                    }
                }
            }

            return products;
        }""")

        for p in result:
            price_int = _parse_price(p.get("priceText", ""))
            if price_int < 500000:
                continue
            try:
                rating = float(p.get("rating", "0").replace(",", "."))
            except ValueError:
                rating = 0

            url = p.get("url", "")
            if url and not url.startswith("http"):
                url = f"https://www.tokopedia.com{url}"

            products.append({
                "name": p["name"],
                "priceInt": price_int,
                "url": url,
                "shop": {"name": p.get("shop", "")},
                "rating": rating,
            })

    except Exception as e:
        log.debug("Tokopedia extraction error: %s", e)

    log.info("Tokopedia: extracted %d products", len(products))
    return products


def search_bukalapak_pw(context, page, query: str, debug: bool = False) -> dict | None:
    from playwright.sync_api import TimeoutError as PwTimeout
    url = BUKALAPAK_SEARCH_URL.format(query=quote_plus(query))

    for attempt in range(1, MAX_RETRIES + 1):
        try:
            page.goto(url, wait_until="domcontentloaded", timeout=45000)
            page.wait_for_timeout(4000)
            page.evaluate("window.scrollTo(0, 800)")
            page.wait_for_timeout(2000)

            if _is_blocked(page):
                log.warning("Bukalapak: CAPTCHA/block detected for '%s' (attempt %d/%d)", query, attempt, MAX_RETRIES)
                if attempt < MAX_RETRIES:
                    page.close()
                    page = context.new_page()
                    _rate_limit()
                    continue
                return None

            if debug:
                DEBUG_DIR.mkdir(exist_ok=True)
                slug = re.sub(r"[^a-z0-9]+", "_", query.lower())[:40]
                page.screenshot(path=str(DEBUG_DIR / f"bl_{slug}.png"))
                with open(DEBUG_DIR / f"bl_{slug}.txt", "w") as f:
                    f.write(page.content())

            products = _extract_bukalapak_products(page)
            if products:
                return _best_match(query, products, source="bukalapak")

            if attempt < MAX_RETRIES:
                log.warning("Bukalapak: 0 products for '%s', retrying with fresh page (%d/%d)", query, attempt, MAX_RETRIES)
                page.close()
                page = context.new_page()
                _rate_limit()
                continue

            log.warning("Bukalapak: no results for '%s' after %d attempts", query, MAX_RETRIES)
            return None

        except PwTimeout:
            log.error("Bukalapak timeout for '%s' (attempt %d/%d)", query, attempt, MAX_RETRIES)
            if attempt < MAX_RETRIES:
                page.close()
                page = context.new_page()
                _rate_limit()
                continue
            return None
        except Exception as e:
            log.error("Bukalapak failed for '%s': %s", query, e)
            return None

    return None


def _extract_bukalapak_products(page) -> list[dict]:
    products = []

    try:
        result = page.evaluate("""() => {
            const products = [];
            const selectors = [
                '[class*="product-card"]',
                'article[class*="product"]',
                '.bl-product-card-new',
                '[data-testid="product-card"]',
                '.bl-product-card',
            ];

            let cards = [];
            for (const sel of selectors) {
                cards = document.querySelectorAll(sel);
                if (cards.length > 0) break;
            }

            for (const card of cards) {
                try {
                    const nameEl = card.querySelector('[class*="product-card__name"]')
                        || card.querySelector('[class*="bl-product-card-new__name"]')
                        || card.querySelector('[class*="product-name"]')
                        || card.querySelector('p.bl-text')
                        || card.querySelector('a.bl-link');

                    const priceEl = card.querySelector('[class*="product-card__price"]')
                        || card.querySelector('[class*="bl-product-card-new__price"]')
                        || card.querySelector('[class*="product-price"]')
                        || card.querySelector('p.bl-text--semi-bold');

                    const shopEl = card.querySelector('[class*="product-card__store"]')
                        || card.querySelector('[class*="bl-product-card-new__store"]');

                    const urlEl = card.querySelector('a[href*="/p/"]')
                        || card.querySelector('a');

                    const ratingEl = card.querySelector('[class*="rating"]');

                    const name = nameEl ? nameEl.innerText.trim() : '';
                    const priceText = priceEl ? priceEl.innerText.trim() : '';
                    const shop = shopEl ? shopEl.innerText.trim() : '';
                    const url = urlEl ? urlEl.href : '';
                    const rating = ratingEl ? ratingEl.innerText.trim() : '0';

                    if (name && priceText) {
                        products.push({ name, priceText, shop, url, rating });
                    }
                } catch(e) {}
            }

            // Fallback: try __NEXT_DATA__
            if (products.length === 0) {
                const scriptEl = document.getElementById('__NEXT_DATA__');
                if (scriptEl) {
                    try {
                        const data = JSON.parse(scriptEl.textContent);
                        const walk = (obj, depth) => {
                            if (depth > 8) return;
                            if (Array.isArray(obj)) {
                                obj.forEach(item => walk(item, depth + 1));
                            } else if (obj && typeof obj === 'object') {
                                if (obj.name && (obj.price || obj.price_int)) {
                                    const price = obj.price_int || obj.price || 0;
                                    products.push({
                                        name: obj.name,
                                        priceText: String(price),
                                        shop: obj.store_name || obj.seller_name || '',
                                        url: obj.url || '',
                                        rating: String(obj.rating?.average_rate || obj.rating || 0),
                                    });
                                }
                                Object.values(obj).forEach(v => walk(v, depth + 1));
                            }
                        };
                        walk(data, 0);
                    } catch(e) {}
                }
            }

            return products;
        }""")

        for p in result:
            price_int = _parse_price(p.get("priceText", ""))
            if price_int < 500000:
                continue
            try:
                rating_str = p.get("rating", "0")
                m = re.search(r"[\d.]+", rating_str)
                rating = float(m.group()) if m else 0
            except (ValueError, AttributeError):
                rating = 0

            url = p.get("url", "")
            if url and not url.startswith("http"):
                url = f"https://www.bukalapak.com{url}"

            products.append({
                "name": p["name"],
                "priceInt": price_int,
                "url": url,
                "shop": {"name": p.get("shop", "")},
                "rating": rating,
            })

    except Exception as e:
        log.debug("Bukalapak extraction error: %s", e)

    log.info("Bukalapak: extracted %d products", len(products))
    return products


# ============================================================================
# Excel output
# ============================================================================

GREEN_FILL = PatternFill(start_color="92D050", end_color="92D050", fill_type="solid")
HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
THIN_BORDER = Border(
    left=Side(style="thin"), right=Side(style="thin"),
    top=Side(style="thin"), bottom=Side(style="thin"),
)

COLUMNS = [
    "Laptop Model",
    "Tokopedia Price (Rp)",
    "Tokopedia Seller",
    "Tokopedia Rating",
    "Tokopedia URL",
    "Bukalapak Price (Rp)",
    "Bukalapak Seller",
    "Bukalapak Rating",
    "Bukalapak URL",
    "Price Difference (Rp)",
    "Cheapest Source",
]

IDR_FORMAT = '#,##0'


def _fmt_price(val):
    if val is None or val == 0:
        return "NOT FOUND"
    return val


def build_excel(results: list[dict], output_path: Path | None = None):
    output = output_path or OUTPUT_FILE
    wb = Workbook()
    ws = wb.active
    ws.title = "Price Comparison"

    for col_idx, col_name in enumerate(COLUMNS, 1):
        cell = ws.cell(row=1, column=col_idx, value=col_name)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", wrap_text=True)
        cell.border = THIN_BORDER

    for row_idx, r in enumerate(results, 2):
        tp = r.get("tokopedia")
        bp = r.get("bukalapak")

        tp_price = tp["price"] if tp else None
        bp_price = bp["price"] if bp else None

        diff = None
        cheapest = ""
        if tp_price and bp_price:
            diff = abs(tp_price - bp_price)
            if tp_price < bp_price:
                cheapest = "Tokopedia"
            elif bp_price < tp_price:
                cheapest = "Bukalapak"
            else:
                cheapest = "Same Price"
        elif tp_price:
            cheapest = "Tokopedia (only)"
        elif bp_price:
            cheapest = "Bukalapak (only)"
        else:
            cheapest = "NOT FOUND"

        row_data = [
            r["model"],
            _fmt_price(tp_price),
            tp["seller"] if tp else "NOT FOUND",
            tp["rating"] if tp else "NOT FOUND",
            tp["url"] if tp else "NOT FOUND",
            _fmt_price(bp_price),
            bp["seller"] if bp else "NOT FOUND",
            bp["rating"] if bp else "NOT FOUND",
            bp["url"] if bp else "NOT FOUND",
            _fmt_price(diff),
            cheapest,
        ]

        for col_idx, val in enumerate(row_data, 1):
            cell = ws.cell(row=row_idx, column=col_idx, value=val)
            cell.border = THIN_BORDER
            cell.alignment = Alignment(wrap_text=True)

        for col in (2, 6, 10):
            c = ws.cell(row=row_idx, column=col)
            if isinstance(c.value, (int, float)) and c.value > 0:
                c.number_format = IDR_FORMAT

        if cheapest == "Tokopedia" or cheapest == "Tokopedia (only)":
            ws.cell(row=row_idx, column=2).fill = GREEN_FILL
        elif cheapest == "Bukalapak" or cheapest == "Bukalapak (only)":
            ws.cell(row=row_idx, column=6).fill = GREEN_FILL
        elif cheapest == "Same Price":
            ws.cell(row=row_idx, column=2).fill = GREEN_FILL
            ws.cell(row=row_idx, column=6).fill = GREEN_FILL

    col_widths = [30, 18, 22, 10, 55, 18, 22, 10, 55, 18, 18]
    for i, w in enumerate(col_widths, 1):
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = w

    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"

    ws_info = wb.create_sheet("Info")
    ws_info["A1"] = "Report Generated"
    ws_info["B1"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    ws_info["A2"] = "Models Searched"
    ws_info["B2"] = len(results)
    ws_info["A3"] = "Sources"
    ws_info["B3"] = "Tokopedia & Bukalapak"
    ws_info["A4"] = "Found on Tokopedia"
    ws_info["B4"] = sum(1 for r in results if r.get("tokopedia"))
    ws_info["A5"] = "Found on Bukalapak"
    ws_info["B5"] = sum(1 for r in results if r.get("bukalapak"))

    for row in ws_info.iter_rows(min_row=1, max_row=5, max_col=2):
        for cell in row:
            cell.border = THIN_BORDER
    ws_info.column_dimensions["A"].width = 22
    ws_info.column_dimensions["B"].width = 35

    wb.save(output)
    log.info("Excel saved to %s", output)


# ============================================================================
# Main execution
# ============================================================================


def run_playwright_mode(models: list[str], debug: bool = False, output: Path = OUTPUT_FILE):
    from playwright.sync_api import sync_playwright

    results = _load_checkpoint()
    done_models = {r["model"] for r in results}
    remaining = [m for m in models if m not in done_models]
    total = len(models)

    if not remaining:
        log.info("All %d models already completed (checkpoint). Rebuilding Excel.", total)
        build_excel(results, output_path=output)
        _clear_checkpoint()
        return results

    with sync_playwright() as pw:
        browser, context = _create_browser(pw)
        page_tp = context.new_page()
        page_bp = context.new_page()

        try:
            for model in remaining:
                idx = len(results) + 1
                log.info("--- [%d/%d] Searching: %s ---", idx, total, model)

                log.info("Searching Tokopedia...")
                tp_result = search_tokopedia_pw(context, page_tp, model, debug=debug)
                _rate_limit()

                log.info("Searching Bukalapak...")
                bp_result = search_bukalapak_pw(context, page_bp, model, debug=debug)
                _rate_limit()

                results.append({
                    "model": model,
                    "tokopedia": tp_result,
                    "bukalapak": bp_result,
                })

                _save_checkpoint(results)

                found_tp = f"Rp{tp_result['price']:,}" if tp_result else "NOT FOUND"
                found_bp = f"Rp{bp_result['price']:,}" if bp_result else "NOT FOUND"
                log.info("Result: Tokopedia=%s, Bukalapak=%s", found_tp, found_bp)

        except KeyboardInterrupt:
            log.warning("Interrupted. Progress saved to checkpoint (%d/%d done).", len(results), total)
            log.warning("Run again to resume.")
            browser.close()
            return results

        browser.close()

    build_excel(results, output_path=output)
    _clear_checkpoint()
    return results


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Compare laptop prices between Tokopedia and Bukalapak.",
    )
    parser.add_argument(
        "--output", "-o",
        type=Path,
        default=OUTPUT_FILE,
        help="Output Excel file path (default: %(default)s)",
    )
    parser.add_argument(
        "--debug",
        action="store_true",
        help="Save screenshots and page source to ./debug/ for inspection",
    )
    return parser.parse_args()


def main():
    args = parse_args()
    models = load_laptop_models()
    log.info("Loaded %d laptop models", len(models))
    log.info("Running Playwright scraper (headless browser)...")
    log.info("Tip: Run from a residential IP for best results.")
    log.info("     Datacenter IPs may be blocked by Tokopedia/Bukalapak.")

    results = run_playwright_mode(models, debug=args.debug, output=args.output)

    found_tp = sum(1 for r in results if r["tokopedia"])
    found_bp = sum(1 for r in results if r["bukalapak"])
    log.info("=== Summary ===")
    log.info("Total models:        %d", len(models))
    log.info("Found on Tokopedia:  %d/%d", found_tp, len(models))
    log.info("Found on Bukalapak:  %d/%d", found_bp, len(models))
    log.info("Output file:         %s", args.output)


if __name__ == "__main__":
    main()
