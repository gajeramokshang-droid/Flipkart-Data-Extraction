import os
import re
import smtplib
import ssl
from datetime import datetime
from email.message import EmailMessage
from pathlib import Path
from typing import Any
from urllib.parse import urlencode

import pandas as pd
from playwright.sync_api import (
    Error as PlaywrightError,
    TimeoutError as PlaywrightTimeoutError,
    sync_playwright,
)

# --- CONFIGURATION ---
SEARCH_QUERY = "Electronics"
PAGES_TO_SCRAPE = 10

BASE_DIR = Path(__file__).resolve().parent
HISTORY_PATH = BASE_DIR / "flipkart_price_history.csv"
REPORT_PATH = BASE_DIR / (
    f"Flipkart_Daily_Price_Report_{datetime.now().astimezone().strftime('%Y-%m-%d')}.xlsx"
)

PRICE_CHANGE_COLUMNS = [
    "Product ID",
    "Product Name",
    "Category",
    "Discount (%)",
    "Variant Availability",
    "Price Change (INR)",
    "Change",
    "Old Selling Price (INR)",
    "New Selling Price (INR)",
    "Old MRP (INR)",
    "New MRP (INR)",
    "Product URL",
]


def get_email_settings() -> tuple[str, str, str]:
    required = {
        "BOAT_GMAIL_ADDRESS": os.environ.get("BOAT_GMAIL_ADDRESS", "").strip(),
        "BOAT_GMAIL_APP_PASSWORD": os.environ.get(
            "BOAT_GMAIL_APP_PASSWORD", ""
        ).replace(" ", ""),
        "BOAT_REPORT_TO": os.environ.get("BOAT_REPORT_TO", "").strip(),
    }
    missing = [name for name, value in required.items() if not value]
    if missing:
        raise RuntimeError(
            "Set these Windows user environment variables before running: "
            + ", ".join(missing)
        )

    return (
        required["BOAT_GMAIL_ADDRESS"],
        required["BOAT_GMAIL_APP_PASSWORD"],
        required["BOAT_REPORT_TO"],
    )


def parse_price(price_text: str) -> float | None:
    match = re.search(r"\d[\d,]*(?:\.\d+)?", price_text)
    return float(match.group().replace(",", "")) if match else None


def parse_flipkart_discount(text_lines: list[str]) -> float | None:
    match = re.search(r"\b(\d+(?:\.\d+)?)\s*%\s*off\b", " ".join(text_lines), re.IGNORECASE)
    return float(match.group(1)) if match else None


def fetch_flipkart_products() -> list[dict[str, Any]]:
    products: list[dict[str, Any]] = []

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(
            user_agent=(
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) "
                "Chrome/131.0.0.0 Safari/537.36"
            ),
            viewport={"width": 1366, "height": 768},
        )
        page = context.new_page()

        for page_num in range(1, PAGES_TO_SCRAPE + 1):
            query = urlencode({"q": SEARCH_QUERY, "page": page_num})
            url = f"https://www.flipkart.com/search?{query}"
            print(f"Fetching page {page_num}: {url}")
            try:
                page.goto(url, wait_until="domcontentloaded", timeout=60000)
                page.wait_for_selector("div[data-id]", timeout=15000)
                cards = page.locator("div[data-id]").all()
            except PlaywrightError as exc:
                raise RuntimeError(
                    f"Could not read Flipkart results on page {page_num}: {exc}"
                ) from exc

            # Dismiss login modal if shown
            try:
                page.locator("button:has-text('✕')").click(timeout=2000)
            except PlaywrightTimeoutError:
                pass

            print(f"Found {len(cards)} cards on page {page_num}")

            for card in cards:
                try:
                    product_id = card.get_attribute("data-id")
                    if not product_id:
                        continue

                    text_lines = [
                        line.strip()
                        for line in card.inner_text().split("\n")
                        if line.strip()
                    ]

                    href = card.locator("a").first.get_attribute("href")
                    if not href:
                        continue
                    product_url = f"https://flipkart.com{href.split('?')[0]}"

                    price_container = card.locator("div.QiMO5r").first
                    selling_element = price_container.locator("div.hZ3P6w").first
                    if not selling_element.count():
                        raise ValueError("Flipkart selling-price element was not found.")
                    selling_price = parse_price(selling_element.inner_text())

                    mrp_element = price_container.locator("div.kRYCnD").first
                    mrp = (
                        parse_price(mrp_element.inner_text())
                        if mrp_element.count()
                        else selling_price
                    )

                    if selling_price is None or mrp is None:
                        continue

                    full_text_lower = " ".join(text_lines).lower()
                    variant_availability = (
                        "No"
                        if ("out of stock" in full_text_lower or "sold out" in full_text_lower)
                        else "Yes"
                    )
                    discount_element = price_container.locator("div.HQe8jr").first
                    discount = (
                        parse_flipkart_discount([discount_element.inner_text()])
                        if discount_element.count()
                        else None
                    )

                    # Extract Product Title
                    title_candidates = [
                        line
                        for line in text_lines
                        if not line.startswith("₹")
                        and "% off" not in line.lower()
                        and "assured" not in line.lower()
                        and "bank offer" not in line.lower()
                        and len(line) > 10
                    ]
                    title = title_candidates[0] if title_candidates else "Unknown Product"

                    products.append(
                        {
                            "Product ID": str(product_id),
                            "Product Name": title,
                            "Category": SEARCH_QUERY,
                            "Selling Price (INR)": selling_price,
                            "MRP (INR)": mrp,
                            "Discount (%)": discount,
                            "Variant Availability": variant_availability,
                            "Product URL": product_url,
                        }
                    )
                except (PlaywrightError, KeyError, TypeError, ValueError) as exc:
                    print(f"Skipping unreadable product card on page {page_num}: {exc}")
                    continue

        browser.close()

    if not products:
        raise RuntimeError("No Flipkart products were extracted. Check if Flipkart showed a CAPTCHA.")
    return products


def make_product_report(products: list[dict[str, Any]]) -> pd.DataFrame:
    scraped_date = datetime.now().astimezone().strftime("%Y-%m-%d")
    df = pd.DataFrame(products).drop_duplicates(subset=["Product ID"])
    df.insert(df.columns.get_loc("Selling Price (INR)") + 1, "Price Change (INR)", None)
    df["Scraped Date"] = scraped_date
    return df


def add_daily_price_change(
    current: pd.DataFrame, previous: pd.DataFrame | None
) -> pd.DataFrame:
    current = current.copy()
    if previous is None:
        return current

    previous_prices = previous.set_index("Product ID")["Selling Price (INR)"].to_dict()
    current["Price Change (INR)"] = [
        round(float(row["Selling Price (INR)"]) - float(previous_prices[row["Product ID"]]), 2)
        if row["Product ID"] in previous_prices
        else None
        for row in current.to_dict(orient="records")
    ]
    return current


def load_previous_report() -> pd.DataFrame | None:
    if not HISTORY_PATH.exists():
        return None

    previous = pd.read_csv(HISTORY_PATH, dtype={"Product ID": str})
    required_columns = {
        "Product ID",
        "Product Name",
        "Category",
        "Selling Price (INR)",
        "MRP (INR)",
        "Product URL",
    }
    missing = required_columns.difference(previous.columns)
    if missing:
        raise RuntimeError(
            f"Price history is missing required columns: {', '.join(sorted(missing))}"
        )
    return previous


def find_price_changes(
    current: pd.DataFrame, previous: pd.DataFrame | None
) -> pd.DataFrame:
    if previous is None:
        return pd.DataFrame(columns=PRICE_CHANGE_COLUMNS)

    previous_by_id = previous.set_index("Product ID").to_dict(orient="index")
    changes = []

    for product in current.to_dict(orient="records"):
        old = previous_by_id.get(product["Product ID"])
        if old is None:
            continue

        old_price = float(old["Selling Price (INR)"])
        old_mrp = float(old["MRP (INR)"])
        new_price = float(product["Selling Price (INR)"])
        new_mrp = float(product["MRP (INR)"])
        price_changed = old_price != new_price
        mrp_changed = old_mrp != new_mrp
        if not price_changed and not mrp_changed:
            continue

        changed_fields = []
        if price_changed:
            changed_fields.append("Selling price")
        if mrp_changed:
            changed_fields.append("MRP")
        changes.append(
            {
                "Product ID": product["Product ID"],
                "Product Name": product["Product Name"],
                "Category": product["Category"],
                "Discount (%)": product["Discount (%)"],
                "Variant Availability": product["Variant Availability"],
                "Price Change (INR)": round(new_price - old_price, 2),
                "Change": " and ".join(changed_fields) + " changed",
                "Old Selling Price (INR)": old_price,
                "New Selling Price (INR)": new_price,
                "Old MRP (INR)": old_mrp,
                "New MRP (INR)": new_mrp,
                "Product URL": product["Product URL"],
            }
        )

    return pd.DataFrame(changes, columns=PRICE_CHANGE_COLUMNS)


def write_report(current: pd.DataFrame, changes: pd.DataFrame) -> Path:
    temporary_path = REPORT_PATH.with_name(
        f".{REPORT_PATH.stem}.{os.getpid()}.tmp.xlsx"
    )
    try:
        with pd.ExcelWriter(temporary_path, engine="openpyxl") as writer:
            current.to_excel(writer, sheet_name="Current Products", index=False)
            changes.to_excel(writer, sheet_name="Price Changes", index=False)
            format_report_sheet(
                writer.sheets["Current Products"],
                ("Selling Price (INR)", "Price Change (INR)", "MRP (INR)"),
                ("Discount (%)",),
            )
            format_report_sheet(
                writer.sheets["Price Changes"],
                (
                    "Price Change (INR)",
                    "Old Selling Price (INR)",
                    "New Selling Price (INR)",
                    "Old MRP (INR)",
                    "New MRP (INR)",
                ),
                ("Discount (%)",),
            )

        try:
            os.replace(temporary_path, REPORT_PATH)
            return REPORT_PATH
        except PermissionError:
            timestamp = datetime.now().astimezone().strftime("%Y%m%d_%H%M%S_%f")
            alternate_path = REPORT_PATH.with_name(
                f"{REPORT_PATH.stem}_{timestamp}{REPORT_PATH.suffix}"
            )
            os.replace(temporary_path, alternate_path)
            print(f"Report file is locked; saved a separate copy to {alternate_path}")
            return alternate_path
    finally:
        if temporary_path.exists():
            temporary_path.unlink()


def format_report_sheet(
    worksheet: Any,
    currency_columns: tuple[str, ...],
    percentage_columns: tuple[str, ...] = (),
) -> None:
    headers = {cell.value: cell.column for cell in worksheet[1]}
    widths = {
        "Product ID": 18,
        "Product Name": 38,
        "Category": 22,
        "Selling Price (INR)": 20,
        "Price Change (INR)": 22,
        "MRP (INR)": 20,
        "Discount (%)": 14,
        "Variant Availability": 22,
        "Product URL": 45,
        "Scraped Date": 14,
    }

    for column_name, width in widths.items():
        column_number = headers.get(column_name)
        if column_number is not None:
            column_letter = worksheet.cell(row=1, column=column_number).column_letter
            worksheet.column_dimensions[column_letter].width = width

    for column_name in currency_columns:
        column_number = headers.get(column_name)
        if column_number is None:
            continue
        number_format = (
            '"+₹"#,##0.00;"-₹"#,##0.00;"₹"0.00'
            if column_name == "Price Change (INR)"
            else '"₹"#,##0.00'
        )
        for row_number in range(2, worksheet.max_row + 1):
            worksheet.cell(row=row_number, column=column_number).number_format = (
                number_format
            )

    for column_name in percentage_columns:
        column_number = headers.get(column_name)
        if column_number is None:
            continue
        for row_number in range(2, worksheet.max_row + 1):
            worksheet.cell(row=row_number, column=column_number).number_format = (
                '0.0"%"'
            )


def send_report_email(
    current: pd.DataFrame,
    changes: pd.DataFrame,
    first_run: bool,
    sender: str,
    app_password: str,
    recipient: str,
    report_path: Path,
) -> None:
    today = datetime.now().astimezone().strftime("%Y-%m-%d")
    message = EmailMessage()
    message["From"] = sender
    message["To"] = recipient
    message["Subject"] = (
        f"Flipkart daily price report ({SEARCH_QUERY}) - {today} ({len(changes)} price changes)"
    )

    if first_run:
        summary = (
            "This is the first run, so there is no previous snapshot to compare. "
            "The current Flipkart prices have been saved as the baseline."
        )
    elif changes.empty:
        summary = "No selling price or MRP changes were found since the last successful run."
    else:
        summary_lines = [
            f"{row['Product Name']}: "
            f"selling price {row['Old Selling Price (INR)']} -> "
            f"{row['New Selling Price (INR)']} INR; "
            f"MRP {row['Old MRP (INR)']} -> {row['New MRP (INR)']} INR"
            for row in changes.to_dict(orient="records")[:20]
        ]
        summary = (
            f"Found {len(changes)} product(s) with price changes.\n\n"
            + "\n".join(summary_lines)
        )
        if len(changes) > 20:
            summary += f"\n...and {len(changes) - 20} more; see the attached report."

    message.set_content(
        f"Hello,\n\n"
        f"This is the daily Flipkart price report for '{SEARCH_QUERY}' products.\n\n"
        f"Products checked: {len(current)}\n"
        f"Products with price changes: {len(changes)}\n\n"
        f"{summary}\n\n"
        "The attached Excel workbook contains the current products and price changes.\n\n"
        f"Regards,\n"
        f"Flipkart Price Tracker Bot"
    )

    with report_path.open("rb") as report_file:
        message.add_attachment(
            report_file.read(),
            maintype="application",
            subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=report_path.name,
        )

    context = ssl.create_default_context()
    with smtplib.SMTP_SSL("smtp.gmail.com", 465, context=context) as server:
        server.login(sender, app_password)
        server.send_message(message)


def main() -> None:
    sender, app_password, recipient = get_email_settings()
    products = fetch_flipkart_products()
    current = make_product_report(products)
    previous = load_previous_report()
    current = add_daily_price_change(current, previous)
    changes = find_price_changes(current, previous)

    report_path = write_report(current, changes)
    send_report_email(
        current,
        changes,
        previous is None,
        sender,
        app_password,
        recipient,
        report_path,
    )

    current.to_csv(HISTORY_PATH, index=False)
    print(f"Sent report to {recipient}")
    print(f"Products checked: {len(current)}; price changes: {len(changes)}")
    print(f"Excel report: {report_path}")
    print(f"Price history: {HISTORY_PATH}")


if __name__ == "__main__":
    main()