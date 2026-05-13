# Vendor Volume Automation Report

Automated Python reporting workflow that pulls vendor transaction data from SQL Server, detects missing reporting dates, updates Excel reporting sheets, calculates month-to-date summaries, and applies automated formatting.

---

# Features

- Automated SQL querying
- Missing-date detection
- Excel report generation
- Month-to-date summaries
- Vendor percentage calculations
- Automated workbook formatting
- Logging and error handling

---

# Tech Stack

- Python
- pandas
- SQLAlchemy
- pyodbc
- openpyxl
- SQL Server

---

# Project Structure

```text
vendor-volume-report/
│
├── vendor_volume.py
├── requirements.txt
├── README.md
├── .gitignore
├── .env.example
│
├── screenshots/
│   ├── daily_sheet.png
│   └── mtd_sheet.png
│
└── sample_output/
    └── sample_vendor_volume.xlsx
```

---

# Setup

Clone the repository:

```bash
git clone https://github.com/yourusername/vendor-volume-report.git
```

Install dependencies:

```bash
pip install -r requirements.txt
```

---

# Environment Variables

Create a `.env` file using the `.env.example` template.

Example:

```env
SQL_SERVER=YOUR_SERVER
SQL_DATABASE=YOUR_DATABASE
MASTER_FILE=DailyVendorVolume.xlsx
```

---

# Run

```bash
python vendor_volume.py
```

---

# Example Workflow

1. Connects to SQL Server
2. Detects missing reporting dates
3. Pulls vendor transaction data
4. Rebuilds MTD summary sheet
5. Writes updated Excel workbook
6. Applies formatting automatically


---

# Notes

All vendor names, server names, database names, and transaction identifiers in this repository have been sanitized for public portfolio use.