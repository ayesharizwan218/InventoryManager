# Business Record Manager (Desktop Edition)

A complete, ready-to-run Windows desktop application built with Python, Tkinter, and SQLite for managing business inventory, financial valuations, role-based access control, backups, and exports.

## Default Demo Accounts
- **Admin:** `admin` / `admin123` (Full CRUD + User Management + Exports + Backups)
- **Editor:** `editor` / `editor123` (Full Inventory CRUD: Add, View, Update, Delete + Exports + Backups)
- **Viewer:** `viewer` / `viewer123` (Read-Only Inventory Access + Search + Exports)

## How to Run on Windows
1. Extract the ZIP folder to any location on your PC.
2. Double-click `install_dependencies.bat` (optional, enables `.xlsx` Excel export).
3. Double-click `run_app.bat` to launch the application.

## Permanent Data Storage
Your database is stored safely outside the application folder at:
`%LOCALAPPDATA%\BusinessRecordManagerData\business_records.db`
Re-extracting or moving the application folder will **never** overwrite your records or user accounts.
