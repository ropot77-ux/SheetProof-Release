# SheetProof

SheetProof inspects Excel `.xlsx` and CSV files for missing values, duplicate rows, duplicate or invalid email addresses, duplicate or missing headers, and unexpected columns. It creates a separate Excel report and never edits the selected source file.

## Windows installation and launch

1. Install Python 3.10 or newer from [python.org](https://www.python.org/downloads/windows/) and enable the Python launcher (`py`).
2. Double-click `setup.bat` in the project folder. It creates `.venv` and installs the pinned dependency in `requirements.txt`.
3. Double-click `run.bat`. SheetProof opens its graphical interface in the default browser.
4. Choose or drop a CSV/XLSX file, select the sheets to inspect, then click **Start inspection**.

Use the theme button in the top bar to switch between the green light and dark themes. The choice is saved in the local browser profile.

The interface is a local web application served by Python's standard library and displayed in Edge or the default browser. It adds no GUI framework or binary package and works with the project's Python 3.15 environment. The server listens on `127.0.0.1` only. Source files are copied to an app-owned temporary folder during inspection; GUI reports are saved in `%LOCALAPPDATA%\SheetProof\reports`. Use **Open in Excel** or **Download report** to access them. **Quit** stops the local server. Closing the browser window asks before closing SheetProof; the server confirms the shutdown request before stopping and waits for active inspections to finish.

Inspection runs on a background worker so the interface remains responsive. CSV and Excel rows are read incrementally, and the report is written in streaming mode. The upload limit is 200 MB; processing memory still depends on file contents because duplicate tracking and the full findings list are retained during a scan. The results table displays up to 5,000 findings to keep the browser responsive; the Excel report contains the full findings list.

Internet access is needed during setup to download `openpyxl`. After setup, inspection runs locally. CSV support includes UTF-8, UTF-16, Windows Arabic (CP1256), Windows Western (CP1252), and common comma, semicolon, tab, or pipe delimiters.

## Reports and workbooks

The Python API writes reports beside the input file. The graphical app writes them to the app's reports folder. Existing reports are not overwritten; a numeric suffix is added when a name is already in use. The report contains a summary and a filterable issue list with sheet, row, column, value, and description.

All workbook sheets start selected in the graphical app; select or clear individual sheets before inspection. The Python API checks every worksheet by default. Formula cells use the last values saved in Excel, so recalculate and save first if those values may be outdated.

## Run tests

In PowerShell from the project folder:

```powershell
.\.venv\Scripts\python.exe -m unittest discover -s tests -v
```

Tests use temporary files except for a read-only check of `samples/customers.xlsx`. When Edge is installed, a headless browser test also exercises language switching, drag-and-drop upload, inspection, and result rendering; it is skipped when Edge is unavailable. Tests do not run `create_sample.py` or modify sample files or reports.

## Direct command-line check

To run the checker without the graphical interface:

```powershell
python main.py --file "C:\Data\customers.xlsx"
```

For local UI diagnostics without opening a browser automatically:

```powershell
python main.py --no-browser --port 8765
```

Open the loopback URL printed in the terminal.

## Python API

```python
from checker import inspect_file

result = inspect_file(r"C:\Data\customers.xlsx", sheet_names=["Customers"])
print(result["report"], result["total_issues"])
```

Pass `sheet_names=None` (the default) to inspect all worksheets, or a list of exact worksheet names to inspect selected sheets. CSV files do not have worksheets.
