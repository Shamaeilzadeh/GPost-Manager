# Siavash

Siavash is a Windows desktop app for managing link-building partnerships, contacts, pricing, site metrics, and published links. It can import CSV and XLSX files and stores records locally in SQLite.

## Run from source

Use Python 3 with Tkinter. Run these commands from the repository root:

```powershell
python -m pip install -r requirements.txt
python app.py
```

## Build the Windows executable

```powershell
python -m pip install pyinstaller
python -m PyInstaller --clean Siavash.spec
```

Run `dist/Siavash/Siavash.exe`. Keep the whole `dist/Siavash` folder together when moving the portable app. The database is stored in `data/partnerships.sqlite3` next to the executable.

## Development

Start from the latest `main` for each change. Commit to a feature branch, verify the change, then merge through a GitHub pull request.
