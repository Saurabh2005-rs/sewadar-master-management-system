# Sewadar Master Data Management System

A Python Flask and SQLite administrative application for managing Sewadar master records, working departments, areas, role holders, printing, Excel import/export and saved print snapshots.

## Project Overview

The application stores master records in SQLite and provides an authenticated administration interface for searching, filtering, editing, exporting and printing data.

## Key Features

- Dashboard statistics and charts
- Master Sewadar directory with pagination and filtering
- Department, sub-department, area and gender filtering
- Group Leader, Incharge, HOD and Not Assigned directories
- Administrator-only CRUD operations
- Masked mobile numbers for non-administrator users
- A4 portrait and landscape print previews
- Formatted Excel exports with print setup
- Import, export and saved-print history
- Exact saved record snapshots for future reprints
- SQLite database backup and restore

## Technology Stack

- Python 3
- Flask
- Flask-SQLAlchemy
- SQLAlchemy
- SQLite
- Pandas
- OpenPyXL
- Jinja2
- Bootstrap 5
- JavaScript

## Project Structure

```text
sewadar-master-management-system/
├── app.py
├── config.py
├── models.py
├── database.py
├── import_data.py
├── requirements.txt
├── .gitignore
├── .env.example
├── README.md
├── LICENSE
├── templates/
├── static/
├── exports/
├── uploads/
├── docs/
└── tests/
```

## Installation Requirements

- Windows 10 or 11
- Python 3.10 or newer
- Microsoft Excel or another XLSX viewer
- A modern browser

## Windows Installation

```powershell
cd C:\path\to\sewadar-master-management-system

py -m venv .venv
.\.venv\Scripts\Activate.ps1

python -m pip install --upgrade pip
python -m pip install -r requirements.txt

Copy-Item .env.example .env
```

Edit `.env` and set a strong `SECRET_KEY`, `ADMIN_PASSWORD`, and the local absolute `SEWADAR_EXCEL` path.

Do not commit `.env`, SQLite databases, source Excel files, exports or uploads.

## Database Initialization

The application creates `sewadar_master.db` and all required tables on startup.

When no administrator exists, set `ADMIN_PASSWORD` before the first startup. If `ADMIN_PASSWORD` is absent, the application generates a temporary password and prints it in the terminal.

## Excel Master Data Import

Place the master workbook at the path configured by `SEWADAR_EXCEL`, or upload it through **Database Management**.

The import reads the worksheet named `Master Data`, validates required columns, imports unique GR numbers and preserves existing database edits unless an administrator runs an explicit update import.

## Run the Application

```powershell
.\.venv\Scripts\Activate.ps1
python app.py
```

Open:

<http://127.0.0.1:5000>

## Database Backup and Restore

Administrators can download a database backup from **Database Management**.

To restore, upload a SQLite `.db` backup through the restore control and restart the application. Saved list records and exported files are stored separately and are not deleted by a normal database restore.

## Excel Import and Export

Use **Database Management** for Excel imports and verification.

Use the directory, department, area or role pages to export filtered data. Exported workbooks include:

- A4 print setup
- 80% scaling
- A4 landscape or portrait where applicable
- Configured margins
- Repeating header rows
- Print area
- Filters and formatted borders

## A4 Portrait and Landscape Printing

Open **Print Management** or the print action on a list page. Select Portrait or Landscape before printing.

In the browser print dialog:

1. Choose the A4 paper size.
2. Choose the matching orientation.
3. Disable browser headers and footers.
4. Use **Save as PDF** to export a PDF.

## Saved Print History

Administrators can save department, area, role or filtered lists. A saved list stores exact snapshot records in SQLite, so later master-data updates do not change it.

Use **Database Management → Saved Excel & Print History** to view, download, reprint or delete snapshots.

## Troubleshooting

### Flask cannot find the Excel file

Set `SEWADAR_EXCEL` to the complete absolute workbook path.

### The database is missing

Run `python app.py`; Flask-SQLAlchemy creates SQLite tables on startup.

### Administrator login fails

Set `ADMIN_PASSWORD` before creating the initial administrator account, or use the existing password in a local database that has already been initialized.

### Port 5000 is unavailable

Set `FLASK_PORT=5001` in `.env`.

## Security and Privacy

- Never commit `.env`, `.db`, `.xlsx`, exported PDFs or uploaded personal records.
- Use HTTPS and strong credentials for any network deployment.
- Keep personal master data private.
- Mobile numbers are masked outside administrator sessions.
- This repository is intended to remain private if it contains a deployed or private operational configuration.
