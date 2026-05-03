"""
Transliteration Accuracy Testing - Singlish to Sinhala
University Assignment - Automated Testing Script
"""

import sys
import time
import argparse
import openpyxl
from playwright.sync_api import sync_playwright, TimeoutError

# Default configurations
DEFAULT_EXCEL_FILE = "IT23179158_Assignment 1 - Test cases.xlsx"
DEFAULT_URL = "https://www.pixelssuite.com/chat-translator"

def get_column_index(sheet, header_row, column_name):
    """
    Finds the column index (1-based) for a given column name.
    Returns None if not found.
    """
    for col_idx in range(1, sheet.max_column + 1):
        cell_value = sheet.cell(row=header_row, column=col_idx).value
        if cell_value and str(cell_value).strip().lower() == column_name.lower():
            return col_idx
    return None

def run_tests(excel_file=DEFAULT_EXCEL_FILE, url=DEFAULT_URL):
    # 1. Load the Excel File
    try:
        print(f"Loading Excel file: {excel_file}")
        workbook = openpyxl.load_workbook(excel_file)
        sheet = workbook.active
    except FileNotFoundError:
        print(f"Error: The file '{excel_file}' was not found.")
        sys.exit(1)
    except Exception as e:
        print(f"Error opening Excel file: {e}")
        sys.exit(1)

    header_row = 1 # Assuming row 1 is the header row
    
    # Identify necessary columns
    col_input = get_column_index(sheet, header_row, "Input")
    col_expected = get_column_index(sheet, header_row, "Expected output")
    
    if not col_input or not col_expected:
        print("Error: Required columns ('Input' or 'Expected output') missing from Excel.")
        sys.exit(1)

    # 2. Automatically create 'Actual output' and 'Status' columns if missing
    col_actual = get_column_index(sheet, header_row, "Actual output")
    if not col_actual:
        col_actual = sheet.max_column + 1
        sheet.cell(row=header_row, column=col_actual, value="Actual output")
        print("Created column: 'Actual output'")

    col_status = get_column_index(sheet, header_row, "Status")
    if not col_status:
        col_status = sheet.max_column + 1
        sheet.cell(row=header_row, column=col_status, value="Status")
        print("Created column: 'Status'")

    # Save to ensure columns are registered
    try:
        workbook.save(excel_file)
    except PermissionError:
        print(f"Error: Ensure '{excel_file}' is closed before running the script.")
        sys.exit(1)

    # 3. Setup Playwright and open the browser
    print("Starting Playwright automation...")
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False) # Headless=False so you can see the test running
        page = browser.new_page()

        try:
            print(f"Navigating to {url}")
            page.goto(url)
            page.wait_for_load_state('networkidle')
            print("Page loaded successfully.\n")
        except Exception as e:
            print(f"Failed to load the website: {e}")
            browser.close()
            sys.exit(1)

        # Iterate over test cases, starting from row 2
        prev_output = ""
        for row in range(header_row + 1, sheet.max_row + 1):
            input_text = sheet.cell(row=row, column=col_input).value
            expected_output = sheet.cell(row=row, column=col_expected).value

            # Handle empty rows safely
            if not input_text:
                continue

            expected_output_str = str(expected_output).strip() if expected_output else ""
            input_str = str(input_text).strip()

            print(f"Testing row {row}: '{input_str}'")

            try:
                # Basic error handling: ensure elements are ready
                input_area = page.locator('textarea[placeholder*="English"]').first
                output_area = page.locator('textarea[placeholder*="Sinhala"]').first
                transliterate_button = page.get_by_role('button', name='Transliterate').first

                # Wait for input area to be visible
                input_area.wait_for(state='visible', timeout=5000)

                # Clear previous input and type new text with realistic typing delay
                input_area.fill("")
                input_area.type(input_str, delay=80) 

                # Click Transliterate
                transliterate_button.click()

                # Wait 8 seconds to guarantee the site has time to translate
                page.wait_for_timeout(8000)
                
                actual_output_str = str(output_area.input_value()).strip()
                prev_output = actual_output_str

                # Write to Actual output column
                sheet.cell(row=row, column=col_actual, value=actual_output_str)

                # Compare and write Status
                if actual_output_str == expected_output_str:
                    status = "PASS"
                else:
                    status = "FAIL"

                sheet.cell(row=row, column=col_status, value=status)
                print(f"   -> {status} (Expected: '{expected_output_str}', Actual: '{actual_output_str}')")

            except TimeoutError:
                print(f"   -> ERROR: UI element timeout on row {row}")
                sheet.cell(row=row, column=col_status, value="ERROR")
            except Exception as e:
                print(f"   -> ERROR on row {row}: {e}")
                sheet.cell(row=row, column=col_status, value="ERROR")

            # Save Excel file after each test case to prevent data loss
            try:
                workbook.save(excel_file)
            except Exception as e:
                print(f"   -> Warning: Failed to save Excel. Is it open? {e}")

        # Close browser when done
        print("\nAll tests finished. Closing browser.")
        browser.close()

if __name__ == "__main__":
    parser = argparse.ArgumentParser(description="Singlish to Sinhala Translator Automation")
    parser.add_argument("--excel", default=DEFAULT_EXCEL_FILE, help="Path to the test cases Excel file")
    parser.add_argument("--url", default=DEFAULT_URL, help="URL of the web application")
    args = parser.parse_args()

    run_tests(excel_file=args.excel, url=args.url)
