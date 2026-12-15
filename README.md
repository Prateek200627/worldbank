# World Bank Sanctioned Firms Automation

## 1. Project Overview

World Bank Sanctioned Firms Automation is a Python-based web automation project that extracts sanctioned firm information from the official World Bank website.

The automation uses Selenium WebDriver to navigate the website and download the available Excel file. It then processes the downloaded data using Pandas and OpenPyXL and maps the extracted information into a predefined Master Excel Report.

The project also supports incremental data processing, duplicate checking, text cleaning, and automatic log generation.

## 2. Features

- Automatically opens the World Bank website using Selenium.
- Identifies and clicks the Excel download button.
- Downloads the sanctioned firms data.
- Processes downloaded Excel data using Pandas.
- Maps records into a predefined Master Excel template.
- Checks existing records to avoid duplicate firm names.
- Adds only new records to the existing Master Excel file.
- Expands abbreviations such as LTD, PVT, CO, LLC and INC.
- Automatically categorizes individuals and entities.
- Cleans special characters and accents from text.
- Formats dates into DD/MM/YYYY.
- Generates execution logs and audit reports.
- Automatically deletes temporary downloaded files after processing.

## 3. Technologies Used

- Python 3
- Selenium
- Pandas
- OpenPyXL
- PyInstaller

## 4. Project Structure

```text
World_Bank_Automation/
│
├── world_bank.py
├── requirements.txt
├── README.md
└── .gitignore
```

## 5. Virtual Environment Setup

A virtual environment is used to manage project dependencies separately.

### Step 1: Open the project directory

```cmd
cd "path\to\World_Bank_Automation"
```

### Step 2: Create virtual environment

```cmd
python -m venv venv
```

### Step 3: Activate virtual environment

For Windows CMD:

```cmd
venv\Scripts\activate
```

For PowerShell:

```powershell
.\venv\Scripts\Activate.ps1
```

### Step 4: Upgrade pip

```cmd
python -m pip install --upgrade pip
```

## 6. Install Requirements

Install all the required Python packages using:

```cmd
pip install -r requirements.txt
```

### Required Libraries

| Library | Purpose |
|---|---|
| Selenium | Browser automation |
| Pandas | Excel data processing |
| OpenPyXL | Excel workbook creation and editing |

To generate the requirements file:

```cmd
pip freeze > requirements.txt
```

## 7. Run the Python Script

After installing the dependencies, execute:

```cmd
python world_bank.py
```

The automation will:

1. Open the World Bank website.
2. Locate the download button.
3. Download the sanctioned firms Excel file.
4. Read and process the downloaded records.
5. Check for existing firm names.
6. Add new records to the Master Excel Report.
7. Generate logs.
8. Delete the temporary downloaded file.

## 8. Logging System

The project maintains two types of logs.

### Execution Log

The execution log records:

- Browser initialization.
- Website navigation.
- Download operations.
- Excel processing.
- Duplicate detection.
- New record insertion.
- Errors and exceptions.
- Final execution status.

### Audit Log

The audit log contains:

- Total records scanned.
- Total duplicate records skipped.
- Total new entries added.
- Total errors encountered.
- List of newly added firms.
- Error descriptions.

The `Logs` folder is automatically created when logging is enabled.

## 9. Generate EXE File

PyInstaller is used to convert the Python script into a standalone Windows executable.

### Step 1: Install PyInstaller

```cmd
pip install pyinstaller
```

### Step 2: Generate EXE

```cmd
pyinstaller --onefile --console --name WorldBank_withlogs world_bank.py
```

### Step 3: Locate the EXE

After successful compilation, the executable will be available inside:

```text
dist/WorldBank_withlogs.exe
```

### Step 4: Run the EXE

Double-click the executable to start the automation.

The executable does not require Python or a virtual environment on the target computer.

**Requirements on the target computer:**
- Windows operating system.
- Google Chrome installed.
- Active internet connection.
- Internet access for Selenium Manager to obtain ChromeDriver if needed.

## 10. Output Files

The automation generates the following output:

```text
World_Bank_Automation/
│
├── SANCTION_Master_Report.xlsx
│
└── Logs/
    │
    ├── Execution_SANCTION_<timestamp>.log
    └── RunLog_SANCTION_<timestamp>.txt
```

### Master Excel Report

Contains the processed and mapped sanctioned firm records.

### Logs Folder

Contains execution details and audit summaries.

## 11. Incremental Scraping

The automation checks the existing Master Excel Report before inserting new records.

If a firm name already exists, the record is skipped.

If a new firm is found, it is added to the existing Master Excel Report.

This prevents previously processed firm names from being added again.

**Note:** Duplicate checking is based on firm names.

## 12. Important Notes

- Keep the Master Excel file in the same directory as the executable.
- Do not manually modify the Master Excel column structure.
- Keep an internet connection during execution.
- The temporary downloaded Excel file is automatically deleted after processing.
- Rename the executable to include `_withlogs` to enable logging in the EXE version.

## 13. Author

Developed using Python, Selenium, Pandas and OpenPyXL.