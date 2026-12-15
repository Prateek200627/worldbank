
import os
import sys
import time
import shutil
import datetime
import re
import pandas as pd
import openpyxl
import unicodedata
import logging

from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.options import Options


class WBAutomationFramework:

    def __init__(self, site_name, site_url):

        self.site_name = site_name
        self.site_url = site_url
        self.short_prefix = str(self.site_name)[:8].upper().strip()

        # ==========================================
        # 1. LOCATION ANCHOR
        # ==========================================

        if getattr(sys, 'frozen', False):
            self.base_dir = os.path.dirname(sys.executable)
            exe_name = os.path.basename(sys.executable).lower()
        else:
            self.base_dir = os.path.dirname(os.path.abspath(__file__))
            exe_name = "app.py"

        # Enable logs for Python and conditional EXE
        self.generate_logs = (
            not getattr(sys, 'frozen', False)
            or "_withlogs" in exe_name
        )

        # ==========================================
        # 2. DIRECTORY MAPPING
        # ==========================================

        self.output_dir = self.base_dir
        self.log_dir = os.path.join(self.base_dir, "Logs")
        self.quarantine_dir = os.path.join(
            self.base_dir, "_chrome_temp_dl"
        )

        # ==========================================
        # 3. LOGGING CONFIGURATION
        # ==========================================

        self.logger = logging.getLogger(f"WB_Automation_{id(self)}")
        self.logger.setLevel(logging.INFO)
        self.logger.propagate = False

        if self.generate_logs:

            os.makedirs(self.log_dir, exist_ok=True)

            log_timestamp = datetime.datetime.now().strftime(
                "%Y-%m-%d_%H-%M-%S"
            )

            log_path = os.path.join(
                self.log_dir,
                f"Execution_{self.short_prefix}_{log_timestamp}.log"
            )

            file_handler = logging.FileHandler(
                log_path,
                encoding="utf-8"
            )

            file_handler.setLevel(logging.INFO)

            formatter = logging.Formatter(
                "%(asctime)s | %(levelname)s | %(message)s"
            )

            file_handler.setFormatter(formatter)
            self.logger.addHandler(file_handler)

            self.logger.info("=" * 60)
            self.logger.info("World Bank automation started")
            self.logger.info("Website: %s", self.site_url)
            self.logger.info("Output directory: %s", self.output_dir)
            self.logger.info("=" * 60)

    # ==========================================
    # CHROME DRIVER
    # ==========================================

    def init_driver(self):

        print("Booting Browser...")
        self.logger.info("Starting Chrome WebDriver")

        chrome_options = Options()

        # Uncomment for headless execution
        # chrome_options.add_argument("--headless")

        os.makedirs(self.quarantine_dir, exist_ok=True)

        prefs = {
            "download.default_directory": self.quarantine_dir,
            "download.prompt_for_download": False,
            "download.directory_upgrade": True,
            "safebrowsing.enabled": True
        }

        chrome_options.add_experimental_option("prefs", prefs)

        driver = webdriver.Chrome(options=chrome_options)

        self.logger.info("Chrome WebDriver started successfully")

        return driver

    # ==========================================
    # WAIT FOR DOWNLOAD
    # ==========================================

    def wait_for_download(self):

        print("Waiting for download...")
        self.logger.info("Waiting for downloaded file")

        timeout = 60
        elapsed = 0

        while elapsed < timeout:

            if os.path.exists(self.quarantine_dir):

                files = os.listdir(self.quarantine_dir)

                crdownloads = [
                    f for f in files if f.endswith(".crdownload")
                ]

                new_files = [
                    f for f in files
                    if f.endswith((".xlsx", ".xls", ".csv"))
                ]

                if not crdownloads and new_files:

                    new_files_paths = [
                        os.path.join(self.quarantine_dir, f)
                        for f in new_files
                    ]

                    latest_file = max(
                        new_files_paths,
                        key=os.path.getctime
                    )

                    self.logger.info(
                        "Download completed: %s",
                        latest_file
                    )

                    return latest_file

            time.sleep(1)
            elapsed += 1

        self.logger.error("Download timed out")

        raise TimeoutError(
            "Download timed out after 60 seconds."
        )

    # ==========================================
    # PHASE 1 - DOWNLOAD
    # ==========================================

    def phase_1_download(self, btn_xpath):

        print(f"\n[Phase 1] Navigating to: {self.site_url}")

        self.logger.info(
            "Phase 1 started: opening website %s",
            self.site_url
        )

        driver = self.init_driver()

        try:

            driver.get(self.site_url)

            self.logger.info("Website opened successfully")

            print("Searching for download button...")

            download_btn = WebDriverWait(driver, 20).until(
                EC.element_to_be_clickable(
                    (By.XPATH, btn_xpath)
                )
            )

            print("Waiting for data grid...")

            time.sleep(5)

            driver.execute_script(
                "arguments[0].click();",
                download_btn
            )

            self.logger.info(
                "Download button clicked using XPath: %s",
                btn_xpath
            )

            temp_file_path = self.wait_for_download()

            if temp_file_path:

                timestamp = datetime.datetime.now().strftime(
                    "%Y-%m-%d %H-%M-%S"
                )

                extension = os.path.splitext(temp_file_path)[1]

                raw_filename = (
                    f"{self.site_name} [{timestamp}]{extension}"
                )

                final_raw_path = os.path.join(
                    self.base_dir,
                    raw_filename
                )

                shutil.move(
                    temp_file_path,
                    final_raw_path
                )

                print(
                    f"Raw file secured at: {final_raw_path}"
                )

                self.logger.info(
                    "Raw download moved to: %s",
                    final_raw_path
                )

                return final_raw_path

        except Exception:

            print("Browser or download error")

            self.logger.exception(
                "Phase 1 browser/download failure"
            )

            raise

        finally:

            driver.quit()

            try:

                if os.path.exists(self.quarantine_dir):
                    shutil.rmtree(self.quarantine_dir)

            except Exception:

                self.logger.exception(
                    "Could not clean temporary download folder"
                )

    # ==========================================
    # PHASE 2 - EXCEL MAPPING
    # ==========================================

    def phase_2_map_template(self, raw_file_path):

        print("\n[Phase 2] Validation and Mapping Engine")

        self.logger.info(
            "Phase 2 started: validating and mapping data"
        )

        new_entries_log = []
        error_log = []

        skipped_count = 0
        total_scanned = 0

        try:

            final_filename = (
                f"{self.short_prefix}_Master_Report.xlsx"
            )

            final_path = os.path.join(
                self.output_dir,
                final_filename
            )

            existing_firms = set()

            # ==========================================
            # EXISTING MASTER FILE
            # ==========================================

            if os.path.exists(final_path):

                memory_df = pd.read_excel(
                    final_path,
                    header=None,
                    skiprows=1
                )

                if not memory_df.empty:

                    existing_firms = set(
                        memory_df[0]
                        .dropna()
                        .astype(str)
                        .str.strip()
                    )

                self.logger.info(
                    "Existing firms loaded: %s",
                    len(existing_firms)
                )

                wb = openpyxl.load_workbook(final_path)

                ws = wb.active

                current_row = ws.max_row + 1

            else:

                print("Creating new master workbook...")

                self.logger.info(
                    "Creating new master workbook"
                )

                wb = openpyxl.Workbook()

                ws = wb.active

                ws.title = "Wb_Sanctions"

                headers = [
                    "FULL_NAME", "CATEGORY", "F_NAME",
                    "M_NAME", "L_NAME", "GENDER", "DOB",
                    "ADD_CITY", "ADD_COUNTRY", "State",
                    "Nationalities", "ADDRESS",
                    "Identity Number", "Identity Type",
                    "REF_DATE", "DETAILS", "WEB_LINK",
                    "VIOLATION_ID", "SOURCE", "Alias",
                    "Associates", "MainActivity",
                    "Citizenship information", "STATUS",
                    "Rem1", "Rem2", "Rem3", "Remarks"
                ]

                for col_num, header_name in enumerate(
                    headers, 1
                ):

                    ws.cell(
                        row=1,
                        column=col_num,
                        value=header_name
                    )

                current_row = 2

            # ==========================================
            # READ RAW EXCEL
            # ==========================================

            raw_df = pd.read_excel(
                raw_file_path,
                header=None,
                skiprows=3
            )

            total_scanned = len(raw_df)

            self.logger.info(
                "Raw file loaded: %s rows",
                total_scanned
            )

            entity_keywords = [
                'LIMITED', 'PRIVATE', 'COMPANY',
                'TECHNOLOGY', 'SYSTEMS', 'SOFTWARE',
                'SOFTWARES', 'TECHNOLOGIES', 'TRADING',
                'ENGINEERING', 'CONSTRUCTION', 'LLC',
                'CORPORATION',
                'LIMITED LIABILITY COMPANY',
                'CONSULTING', 'GROUP',
                'INTERNATIONAL', 'INCORPORATED'
            ]

            # ==========================================
            # DATE FORMATTER
            # ==========================================

            def format_clean_date(date_val):

                d_str = str(date_val).strip()

                if d_str.lower() in [
                    'nan', 'nat', 'none', ''
                ]:

                    return "N/A"

                try:

                    return pd.to_datetime(
                        d_str
                    ).strftime("%d/%m/%Y")

                except Exception:

                    return d_str.split(" ")[0]

            # ==========================================
            # TEXT SANITIZER
            # ==========================================

            def clean_text(text_val):

                t_str = str(text_val).strip()

                if t_str.lower() in [
                    'nan', 'none', ''
                ]:

                    return "N/A"

                return unicodedata.normalize(
                    'NFKD',
                    t_str
                ).encode(
                    'ascii',
                    'ignore'
                ).decode('utf-8')

            # ==========================================
            # PROCESS ROWS
            # ==========================================

            print(
                f"Scanning {total_scanned} rows..."
            )

            for index, row in raw_df.iterrows():

                try:

                    row_data = list(row) + ["N/A"] * 10

                    raw_firm_name = str(row_data[0])

                    firm_name = clean_text(
                        raw_firm_name
                    )

                    if firm_name == 'N/A' or not firm_name:

                        print(
                            f"Row {index+4}: Blank name skipped"
                        )

                        self.logger.warning(
                            "Row %s skipped: blank firm name",
                            index + 4
                        )

                        continue

                    # Duplicate checking
                    if firm_name in existing_firms:

                        print(
                            f"Row {index+4}: Duplicate skipped"
                        )

                        skipped_count += 1

                        self.logger.info(
                            "Duplicate skipped: %s",
                            firm_name
                        )

                        continue

                    print(
                        f"Processing: {firm_name[:30]}"
                    )

                    self.logger.info(
                        "Processing row %s: %s",
                        index + 4,
                        firm_name
                    )

                    gender = "N/A"

                    category = "P"

                    name_lower = firm_name.lower()

                    if "m/s" in name_lower:

                        category = "E"

                    elif "mrs." in name_lower:

                        gender = "Female"

                    elif "mr." in name_lower:

                        gender = "Male"

                    # ==========================================
                    # ABBREVIATION EXPANSION
                    # ==========================================

                    firm_name = re.sub(
                        r'\bltd\.?\b',
                        'LIMITED',
                        firm_name,
                        flags=re.IGNORECASE
                    )

                    firm_name = re.sub(
                        r'\bpvt\.?\b',
                        'PRIVATE',
                        firm_name,
                        flags=re.IGNORECASE
                    )

                    firm_name = re.sub(
                        r'\bco\.?\b',
                        'COMPANY',
                        firm_name,
                        flags=re.IGNORECASE
                    )

                    firm_name = re.sub(
                        r'\bllc\.?\b',
                        'LIMITED LIABILITY COMPANY',
                        firm_name,
                        flags=re.IGNORECASE
                    )

                    firm_name = re.sub(
                        r'\binc\.?\b',
                        'INCORPORATED',
                        firm_name,
                        flags=re.IGNORECASE
                    )

                    # ==========================================
                    # CATEGORY SORTER
                    # ==========================================

                    name_check = firm_name.upper()

                    for kw in entity_keywords:

                        if kw in name_check:

                            category = "E"

                            break

                    # ==========================================
                    # CLEAN DATA
                    # ==========================================

                    address = clean_text(row_data[2])

                    country = clean_text(row_data[3])

                    grounds = clean_text(row_data[6])

                    from_date = format_clean_date(
                        row_data[4]
                    )

                    to_date = format_clean_date(
                        row_data[5]
                    )

                    details_combined = (
                        f"Ineligibility Period "
                        f"{from_date}-{to_date} ; "
                        f"Grounds - {grounds}"
                    )

                    # ==========================================
                    # EXCEL MAPPING
                    # ==========================================

                    ws.cell(
                        row=current_row,
                        column=1,
                        value=firm_name
                    )

                    ws.cell(
                        row=current_row,
                        column=2,
                        value=category
                    )

                    ws.cell(
                        row=current_row,
                        column=6,
                        value=gender
                    )

                    ws.cell(
                        row=current_row,
                        column=9,
                        value=country
                    )

                    ws.cell(
                        row=current_row,
                        column=12,
                        value=address
                    )

                    ws.cell(
                        row=current_row,
                        column=16,
                        value=details_combined
                    )

                    ws.cell(
                        row=current_row,
                        column=17,
                        value=self.site_url
                    )

                    ws.cell(
                        row=current_row,
                        column=19,
                        value="World Bank Sanction"
                    )

                    new_entries_log.append(firm_name)

                    existing_firms.add(
                        clean_text(raw_firm_name)
                    )

                    self.logger.info(
                        "Added firm: %s",
                        firm_name
                    )

                    current_row += 1

                except Exception as row_error:

                    print(
                        f"Error on row {index+4}: {row_error}"
                    )

                    error_msg = (
                        f"Row {index+4}: {str(row_error)}"
                    )

                    error_log.append(error_msg)

                    self.logger.exception(
                        "Error processing row %s",
                        index + 4
                    )

                    continue

            # ==========================================
            # SAVE MASTER EXCEL
            # ==========================================

            wb.save(final_path)

            print(
                f"Master Excel saved: {final_path}"
            )

            self.logger.info(
                "Master workbook saved: %s",
                final_path
            )

        except Exception as e:

            error_log.append(
                f"CRITICAL PIPELINE ERROR: {str(e)}"
            )

            print(
                f"CRASH DETECTED: {str(e)}"
            )

            self.logger.exception(
                "Critical Phase 2 pipeline failure"
            )

        finally:

            # ==========================================
            # DELETE RAW FILE
            # ==========================================

            try:

                if os.path.exists(raw_file_path):

                    os.remove(raw_file_path)

                    print(
                        "Temporary raw file deleted"
                    )

                    self.logger.info(
                        "Temporary raw file deleted: %s",
                        raw_file_path
                    )

            except Exception:

                self.logger.exception(
                    "Could not delete temporary raw file"
                )

            # ==========================================
            # GENERATE AUDIT LOG
            # ==========================================

            if self.generate_logs:

                os.makedirs(
                    self.log_dir,
                    exist_ok=True
                )

                timestamp = datetime.datetime.now().strftime(
                    "%Y-%m-%d_%H-%M-%S"
                )

                log_filename = (
                    f"RunLog_{self.short_prefix}_{timestamp}.txt"
                )

                log_filepath = os.path.join(
                    self.log_dir,
                    log_filename
                )

                source_filename = os.path.basename(
                    raw_file_path
                )

                with open(
                    log_filepath,
                    "w",
                    encoding="utf-8"
                ) as f:

                    f.write("=" * 50 + "\n")

                    f.write(
                        f"AUTOMATION RUN LOG - {self.short_prefix}\n"
                    )

                    f.write(
                        f"Date/Time: "
                        f"{datetime.datetime.now()}\n"
                    )

                    f.write("=" * 50 + "\n\n")

                    f.write(
                        f"SOURCE FILE: {source_filename}\n"
                    )

                    f.write(
                        f"TOTAL ROWS SCANNED: {total_scanned}\n"
                    )

                    f.write(
                        f"TOTAL DUPLICATES SKIPPED: {skipped_count}\n"
                    )

                    f.write(
                        f"TOTAL NEW ENTRIES: {len(new_entries_log)}\n"
                    )

                    f.write(
                        f"TOTAL ERRORS: {len(error_log)}\n\n"
                    )

                    f.write(
                        "--- NEW ENTRIES ADDED ---\n"
                    )

                    if new_entries_log:

                        for i, name in enumerate(
                            new_entries_log, 1
                        ):

                            f.write(
                                f"{i}. {name}\n"
                            )

                    else:

                        f.write(
                            "No new entries found today.\n"
                        )

                    f.write(
                        "\n--- ERRORS ENCOUNTERED ---\n"
                    )

                    if error_log:

                        for err in error_log:

                            f.write(
                                f"- {err}\n"
                            )

                    else:

                        f.write(
                            "None. Clean run.\n"
                        )

                    f.write(
                        "\n" + "=" * 50
                    )

                print(
                    f"Audit log generated: {log_filename}"
                )

                self.logger.info(
                    "Audit summary generated: %s",
                    log_filepath
                )

                self.logger.info(
                    "Run summary: scanned=%s, duplicates=%s, "
                    "added=%s, errors=%s",
                    total_scanned,
                    skipped_count,
                    len(new_entries_log),
                    len(error_log)
                )

            else:

                print(
                    "Logging disabled"
                )

    # ==========================================
    # MAIN RUN FUNCTION
    # ==========================================

    def run(self, btn_xpath):

        print("-" * 50)

        print(
            f"Starting Automation: {self.site_name}"
        )

        print("-" * 50)

        self.logger.info(
            "Automation run invoked: %s",
            self.site_name
        )

        try:

            raw_file = self.phase_1_download(
                btn_xpath
            )

            if raw_file:

                self.phase_2_map_template(
                    raw_file
                )

                print(
                    "\nAutomation completed."
                )

                self.logger.info(
                    "Automation completed"
                )

        except Exception as e:

            print(
                f"Automation failed: {e}"
            )

            self.logger.exception(
                "Automation run failed"
            )


# ==========================================
# ENTRY POINT
# ==========================================

if __name__ == "__main__":

    TARGET_SITE = "Sanctioned Firms WB"

    TARGET_URL = (
        "https://www.worldbank.org/en/projects-operations/"
        "procurement/debarred-firms"
    )

    DOWNLOAD_BUTTON_XPATH = "//a[@role='button']"

    bot = WBAutomationFramework(
        site_name=TARGET_SITE,
        site_url=TARGET_URL
    )

    bot.run(
        btn_xpath=DOWNLOAD_BUTTON_XPATH
    )
