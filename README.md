# 🚀 Alliance Leads OCR Extractor

[![Python Version](https://img.shields.io/badge/python-3.8%2B-blue.svg)](https://www.python.org)
[![EasyOCR](https://img.shields.io/badge/OCR-EasyOCR-orange.svg)](https://github.com/JaidedAI/EasyOCR)
[![Pandas](https://img.shields.io/badge/Data-Pandas-darkblue.svg)](https://pandas.pydata.org)
[![OpenPyXL](https://img.shields.io/badge/Excel-OpenPyXL-green.svg)](https://openpyxl.readthedocs.io)

An automated Python tool designed to parse, extract, and consolidate lead information from 53+ uniform "Lead details" layout screenshots into a single, beautifully formatted Excel spreadsheet.

---

## 📋 Table of Contents
- [✨ Key Features](#-key-features)
- [📁 Folder Structure](#-folder-structure)
- [⚙️ How It Works](#%EF%B8%8F-how-it-works)
- [🛠️ Setup & Installation](#%EF%B8%8F-setup--installation)
- [🚀 Usage](#-usage)
- [📊 Output Schema](#-output-schema)
- [🛡️ Gitignore Details](#%EF%B8%8F-gitignore-details)

---

## ✨ Key Features

- **🔍 Smart OCR Recognition:** Utilizes EasyOCR for high-accuracy text extraction from dark-themed screenshots.
- **⚓ Multi-Anchor Parsing:** Implements a layout-aware line parser using label matching and regex-based fallback logic (e.g. locating lead name and date relative to standard date patterns).
- **🧹 Data Normalization:** Cleans up extracted telephone numbers (removing OCR noise) and normalizes common email domain errors (e.g., correcting `gmail:com` or `gmail;com` to `gmail.com`).
- **🛡️ Robust Error Handling:** Validates images using Pillow to detect and skip corrupted/unreadable screenshots, ensuring execution doesn't halt.
- **📈 Real-time Terminal Feedback:** Displays a live progress meter detailing success and failure metrics for each file.
- **🎨 Beautiful Excel Output:** Formats column widths dynamically in `all_leads.xlsx` using OpenPyXL so you don't have to resize them manually.

---

## 📁 Folder Structure

```text
Alliance_Leads/
│
├── screenshots/          # Input folder containing WAXXXX.jpg screenshots
│   ├── IMG-20260616-WA0066.jpg
│   ├── IMG-20260616-WA0067.jpg
│   └── ...
│
├── .gitignore            # Git exclusion rules
├── README.md             # Documentation (this file)
└── extract_leads.py      # Main automation execution script
```

---

## ⚙️ How It Works

1. **Verify Files:** Scans the `screenshots/` directory for `.png`, `.jpg`, and `.jpeg` images.
2. **Corrupted-Image Filter:** Tries to verify each image signature. Any broken images are logged and skipped safely.
3. **Model Loading:** Bootstraps the EasyOCR English model in memory once.
4. **Anchor Matching:**
   * **Name & Date Time:** Uses a date/time regex search (`MM/DD/YY HH:MM AM/PM`) and extracts the preceding line for the name. Falls back to finding the `"Lead details"` header.
   * **Other Fields:** Finds labels (`Phone number`, `Email address`, `Which course are you interested in?`, `What is your current qualification?`, `Street address`) and retrieves the next line.
5. **Data Cleanup:** Standardizes phone formats and restores broken email domains.
6. **Excel Rendering:** Aggregates all results, builds a Pandas DataFrame, outputs to Excel, and runs OpenPyXL to auto-fit the columns.

---

## 🛠️ Setup & Installation

### Prerequisites
Make sure you have Python (version 3.8 or above) installed on your system.

### Install Dependencies
Install the required packages using `pip`:
```bash
pip install easyocr pandas openpyxl pillow
```
> **Note:** EasyOCR uses PyTorch behind the scenes. If you want to use GPU acceleration, make sure to install the appropriate PyTorch version with CUDA support. If not, it will run on CPU by default.

---

## 🚀 Usage

Place your lead detail screenshots inside the `screenshots/` folder and execute the extraction script:

```bash
python extract_leads.py
```

### Console Progress Preview:
```text
Found 53 screenshots to process.
Initializing EasyOCR (English)...

Starting lead extraction extraction pipeline...

[1/53] Processing 'IMG-20260616-WA0066.jpg'...
  [SUCCESS] Extracted: Ajit Manohar | Phone: +919849412614
[2/53] Processing 'IMG-20260616-WA0067.jpg'...
  [SUCCESS] Extracted: Galavelli Sai | Phone: +917995703472
...
Saving 53 lead records to 'all_leads.xlsx'...
Successfully saved and formatted Excel sheet.

========================================
EXTRACTION SUMMARY
========================================
Total files found:      53
Total leads extracted:  53
Total failed images:    0
========================================
```

---

## 📊 Output Schema

The output spreadsheet `all_leads.xlsx` is structured as follows:

| Column Header | Data Type | Description |
| :--- | :--- | :--- |
| **Name** | String | Name of the lead |
| **Date_Time** | String | Lead entry timestamp (e.g. `06/11/26 12:18 PM`) |
| **Phone** | String | Sanitized phone number (digits and `+` symbols only) |
| **Email** | String | Standardized email address |
| **Course** | String | Course of interest selected by the user |
| **Qualification** | String | Current education level |
| **Address** | String | Street address provided |

---

## 🛡️ Gitignore Details

The [.gitignore](file:///f:/Projects/Alliance_Leads/.gitignore) ignores large media directories and generated artifacts to keep your repository lightweight:
* `screenshots/` - Ignores raw screenshot files.
* `__pycache__/` - Ignores compiled python bytecodes.
* `all_leads.xlsx` - Ignores final output Excel spreadsheet.
