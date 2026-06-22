# WH Productivity Dashboard — Setup & Run

## Prerequisites
- Python 3.9+
- Network drive `\\10.0.0.25` must be accessible from the machine running this app
- Run on a Windows machine that has drive access (or map the UNC path)

## Install
```
pip install -r requirements.txt
```

## Run
```
streamlit run app.py
```
Opens at: http://localhost:8501

## Features
- **13 sheet tabs** — one per productivity report
- **Global Sidebar Filters**: Month, TL Name, Date Range
- **KPI Strip** per tab: Records, Unique TLs, Date Range, Months
- **Column Visibility** toggle (expandable)
- **Download CSV** per tab (filtered data)
- **Auto-refresh** cache every 5 minutes

## Column Name Normalization
The loader auto-detects common variants:
| Target     | Detected if column contains |
|------------|-----------------------------|
| DATE       | "DATE"                      |
| MONTH      | "MONTH"                     |
| TL NAME    | "TL", "TEAM", "LEADER"      |

## Notes
- If a file is unreachable, the tab shows the path for verification
- Multi-sheet Excel files: all internal sheets are combined automatically
- Cached per file — restart app to force full reload
