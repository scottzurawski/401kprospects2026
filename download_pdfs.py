import os
import re
import requests
import time
from openpyxl import load_workbook

# Configuration
EXCEL_FILE = "Efast and company links AWS.xlsx"
# The user specified C:\Form5500_PDFs\, but for a portable script,
# a relative path or an easily configurable one is preferred.
OUTPUT_DIR = "Form5500_PDFs"
TIMEOUT = 30  # seconds
RETRIES = 3
PROGRESS_INTERVAL = 10

def sanitize_filename(name):
    """
    Remove invalid characters from a filename: / : * ? " < > |
    """
    if not name:
        return "Unknown_Company"
    # Remove characters that are illegal in Windows/Unix filenames
    sanitized = re.sub(r'[\\/:\*\?"<>|]', '_', name)
    return sanitized.strip()

def download_file(url, final_filepath):
    """
    Download a file from a URL to a temporary local path with retries.
    Renames to final_filepath only if the download is successful.
    """
    temp_filepath = final_filepath + ".tmp"

    for attempt in range(RETRIES):
        try:
            # Clear any existing temp file from a previous failed attempt
            if os.path.exists(temp_filepath):
                os.remove(temp_filepath)

            response = requests.get(url, timeout=TIMEOUT, stream=True)
            response.raise_for_status()

            with open(temp_filepath, 'wb') as f:
                for chunk in response.iter_content(chunk_size=8192):
                    if chunk:
                        f.write(chunk)

            # Successfully downloaded, rename to final path
            os.rename(temp_filepath, final_filepath)
            return True

        except Exception as e:
            print(f"  Attempt {attempt + 1} failed for {url}: {e}")
            if os.path.exists(temp_filepath):
                try:
                    os.remove(temp_filepath)
                except:
                    pass
            if attempt < RETRIES - 1:
                time.sleep(2)  # Wait before retrying
    return False

def main():
    if not os.path.exists(OUTPUT_DIR):
        os.makedirs(OUTPUT_DIR)

    print(f"Opening Excel file: {EXCEL_FILE}")
    try:
        # data_only=True ensures we get values, not formulas
        wb = load_workbook(EXCEL_FILE, data_only=True)
        sheet = wb.active
    except Exception as e:
        print(f"Error opening Excel file: {e}")
        return

    # Skip header row (min_row=2)
    rows = list(sheet.iter_rows(min_row=2))
    total_rows = len(rows)
    print(f"Found {total_rows} rows to process.")

    success_count = 0
    fail_count = 0
    skip_count = 0

    for index, row in enumerate(rows, start=1):
        # Column A: Company / Sponsor Name
        # Column B: Hyperlink to PDF
        company_cell = row[0]
        link_cell = row[1]

        company_name = str(company_cell.value).strip() if company_cell.value else ""

        # Extract URL: prefer cell.hyperlink.target, fallback to cell.value
        url = ""
        if link_cell.hyperlink:
            url = link_cell.hyperlink.target
        elif link_cell.value:
            url = str(link_cell.value).strip()

        url = url.strip()

        # Validation: Only process rows where URL starts with https://
        if not url.startswith("https://"):
            # Optional: log skipping for debugging
            # print(f"Row {index+1}: Skipping invalid/missing URL for '{company_name}'")
            skip_count += 1
            continue

        if not company_name:
            company_name = f"Unknown_Company_{index}"

        safe_name = sanitize_filename(company_name)
        filename = f"5500_{safe_name}.pdf"
        filepath = os.path.join(OUTPUT_DIR, filename)

        # Handle existing files (skip to avoid re-downloading)
        if os.path.exists(filepath):
            skip_count += 1
            continue

        # Download with atomic rename
        if download_file(url, filepath):
            success_count += 1
        else:
            print(f"Row {index+1}: Failed to download {url}")
            fail_count += 1

        # Periodic progress updates
        if index % PROGRESS_INTERVAL == 0 or index == total_rows:
            print(f"Progress: {index}/{total_rows} processed. (Success: {success_count}, Failed: {fail_count}, Skipped: {skip_count})")

    print("\nProcessing Complete.")
    print(f"Total Rows: {total_rows}")
    print(f"Successfully Downloaded: {success_count}")
    print(f"Failed Downloads: {fail_count}")
    print(f"Skipped (Invalid/Missing URL or Already Exists): {skip_count}")

if __name__ == "__main__":
    main()
