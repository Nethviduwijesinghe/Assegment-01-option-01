from playwright.sync_api import sync_playwright
import openpyxl
from pathlib import Path
import re
import time
import argparse

ROOT_DIR = Path(__file__).resolve().parent
DEFAULT_INPUT_FILE = ROOT_DIR / "IT23733008_formatted (1).xlsx"
DEFAULT_URL = "https://www.pixelssuite.com/chat-translator"

# Exact column positions for IT23733008_formatted file
COL_TC_ID    = 1  # A - TC ID
COL_INPUT    = 3  # C - Input (Singlish)
COL_EXPECTED = 4  # D - Expected Output
COL_ACTUAL   = 5  # E - Actual Output
COL_STATUS   = 6  # F - Status
HEADER_ROW   = 3  # Headers at row 3
DATA_START   = 4  # Data from row 4


def get_output(page):
    try:
        boxes = page.locator("textarea")
        if boxes.count() >= 2:
            val = boxes.nth(1).input_value().strip()
            if val and "Disclaimer" not in val and len(val) > 1:
                return val
    except:
        pass
    try:
        for selector in ["[class*='output']", "[class*='result']", "[class*='translation']"]:
            els = page.locator(selector)
            if els.count() > 0:
                val = els.first.inner_text().strip()
                if val and "Disclaimer" not in val and len(val) > 1:
                    return val
    except:
        pass
    return ""


def normalize_sinhala(text):
    if not text:
        return ""
    return re.sub(r"\s+", " ", str(text).strip())


def is_pass(expected, actual):
    return normalize_sinhala(expected) == normalize_sinhala(actual)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--excel", default=str(DEFAULT_INPUT_FILE))
    parser.add_argument("--url", default=DEFAULT_URL)
    parser.add_argument("--wait-ms", type=int, default=5000)
    parser.add_argument("--type-delay-ms", type=int, default=80)
    parser.add_argument("--slow-mo-ms", type=int, default=200)
    parser.add_argument("--save-every", type=int, default=1)
    parser.add_argument("--keep-open", action="store_true")
    parser.add_argument("--max-rows", type=int, default=100)
    parser.add_argument("--headless", action="store_true")
    args = parser.parse_args()

    input_file = Path(args.excel)
    print(f" Excel file : {input_file}")
    print(f" URL        : {args.url}")
    print(f" Wait ms    : {args.wait_ms}")
    print(f" Type delay : {args.type_delay_ms}ms")
    print(f" Slow-mo    : {args.slow_mo_ms}ms")
    print()

    wb = openpyxl.load_workbook(input_file)
    ws = wb.active

    # Verify
    print(f" Headers at row {HEADER_ROW}:")
    print(f"   Col {COL_INPUT}='{ws.cell(HEADER_ROW, COL_INPUT).value}' | Col {COL_EXPECTED}='{ws.cell(HEADER_ROW, COL_EXPECTED).value}' | Col {COL_ACTUAL}='{ws.cell(HEADER_ROW, COL_ACTUAL).value}' | Col {COL_STATUS}='{ws.cell(HEADER_ROW, COL_STATUS).value}'")
    print(f" Data rows  : {DATA_START} to {ws.max_row} ({ws.max_row - HEADER_ROW} rows)")
    print()

    max_row = min(ws.max_row, DATA_START + args.max_rows - 1)

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=args.headless, slow_mo=args.slow_mo_ms)
        page = browser.new_page()
        page.goto(args.url)
        page.wait_for_load_state("networkidle")
        page.wait_for_timeout(3000)

        input_box = page.locator("textarea").first
        pass_count = 0
        fail_count = 0
        error_count = 0

        for row in range(DATA_START, max_row + 1):
            text     = ws.cell(row, COL_INPUT).value
            expected = ws.cell(row, COL_EXPECTED).value

            if not text:
                continue

            tc_id = ws.cell(row, COL_TC_ID).value or f"Row {row}"
            print(f"=> [{tc_id}] Row {row} | Input: {str(text)[:60]}")

            try:
                # Reload every 10 rows to avoid stale state
                if (row - DATA_START) > 0 and (row - DATA_START) % 10 == 0:
                    page.goto(args.url)
                    page.wait_for_load_state("networkidle")
                    page.wait_for_timeout(2000)
                    input_box = page.locator("textarea").first

                # Clear and type
                input_box.click()
                input_box.press("Control+a")
                input_box.press("Delete")
                time.sleep(0.2)
                input_box.fill("")
                time.sleep(0.2)
                input_box.type(str(text), delay=args.type_delay_ms)
                page.keyboard.press("Enter")

                # Wait for output
                actual = ""
                checks = args.wait_ms // 300
                for _ in range(checks):
                    actual = get_output(page)
                    if actual:
                        break
                    time.sleep(0.3)

                if not actual:
                    actual = "NO OUTPUT"

                ws.cell(row, COL_ACTUAL).value = actual

                if actual == "NO OUTPUT":
                    status = "FAIL"
                    fail_count += 1
                elif is_pass(expected, actual):
                    status = "PASS"
                    pass_count += 1
                else:
                    status = "FAIL"
                    fail_count += 1

                ws.cell(row, COL_STATUS).value = status
                icon = "✅" if status == "PASS" else "❌"
                print(f"   {icon} {status} | Actual: {actual[:80]}")

            except Exception as e:
                ws.cell(row, COL_ACTUAL).value = "ERROR"
                ws.cell(row, COL_STATUS).value = "FAIL"
                fail_count += 1
                error_count += 1
                print(f"   ERROR: {e}")

            if (row - DATA_START) % args.save_every == 0:
                wb.save(input_file)

        wb.save(input_file)

        print()
        print("=" * 60)
        print(f"✅ PASS   : {pass_count}")
        print(f"❌ FAIL   : {fail_count}")
        print(f"⚠  ERRORS : {error_count}")
        print(f"📊 TOTAL  : {pass_count + fail_count}")
        print("=" * 60)
        print(f"Results saved to: {input_file}")

        if args.keep_open:
            print("Browser kept open. Close it manually when done.")
            input("Press Enter to close browser and exit...")

        browser.close()

    print("DONE")


if __name__ == "__main__":
    main()