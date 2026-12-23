# ✈️ RFI-Flight ASCII Processor

RFI-Flight ASCII Processor is a professional desktop application for transforming raw ASCII flight logs into structured RFI Excel reports using Airtrack reference data.

The application provides a modern GUI, fast backend processing, and supports both macOS and Windows executable deployment.

---

# 🚀 Features

* 📂 Airtrack (RFI) workbook in, one analyst-ready Excel report out
* 🛰 One or more ASCII files (Excel or CSV, every sheet) merged automatically, duplicates removed
* 📋 **Summary** sheet: one row per RFI row with status (Found / Margin only / Not found / Skipped), ping count, first/last seen, coverage, altitude and speed ranges, and a link to the flight sheet
* 📍 **Position check**: each ping's distance from the RFI's reported coordinates, flagged when the track deviates
* 🧹 Clean data: noise markers (`----`, `====`, `####`) blanked and flagged, numbers stored as numbers, positions also in decimal degrees
* 🕒 Full date-times in CST and IST, including windows that cross midnight
* 🧾 **Data Quality** sheet: what was read, merged, de-duplicated and discarded
* 🖥 Desktop GUI with an in-app results view (status counts, filterable per-RFI table), packaged as .exe / .app with PyInstaller
* 🔒 Input files are only read, never modified

---

# 📁 Project Structure

```
├── app.py                          GUI entry point (customtkinter)
├── rfi_processor/
│   ├── processor.py                matching + report engine
│   └── readers.py                  Excel / CSV / text input readers
├── scripts/data_generation.py      synthetic sample generator
├── data/
│   ├── samples/
│   │   ├── airtrack_data.xlsx      sample Airtrack (RFI) input
│   │   ├── merged_ascii_data.xlsx  sample ASCII input
│   │   └── final_ASCII.xlsx        sample report produced from the two above
│   └── test/                       test inputs with known answers + checker
├── docs/flow.txt                   processing flow
└── requirements.txt
```

---

# ⚙️ Installation (Development Mode)

**Requirements:** Python 3 (tested with Python 3.15). On Windows the Tkinter component must be
installed with Python (it is included by default with the python.org installer).

All commands are run from the project root folder.

## Step 1: Create virtual environment

The environment is called `play`. It is already listed in `.gitignore`.

Windows (PowerShell):

```powershell
py -m venv play
```

macOS / Linux:

```bash
python3 -m venv play
```

> On Windows, use `py` rather than `python`: if Python was not added to PATH, `python` opens the
> Microsoft Store instead.

## Step 2: Activate it

Windows (PowerShell):

```powershell
.\play\Scripts\Activate.ps1
```

If PowerShell says running scripts is disabled, allow scripts for your user once, then activate again:

```powershell
Set-ExecutionPolicy -Scope CurrentUser RemoteSigned
```

Windows (Command Prompt):

```bat
play\Scripts\activate.bat
```

macOS / Linux:

```bash
source play/bin/activate
```

Your prompt now starts with `(play)`. Run `deactivate` to leave the environment.

## Step 3: Install dependencies

```bash
python -m pip install --upgrade pip
pip install -r requirements.txt
```

---

# ▶️ Running from Source

With the environment activated:

```bash
python app.py
```

The GUI window opens. To try it, use the sample files in `data/samples/`: select
`airtrack_data.xlsx` as the Airtrack (RFI) file and `merged_ascii_data.xlsx` as the ASCII file.

Without activating the environment, call its Python directly:

```powershell
.\play\Scripts\python.exe app.py      # Windows
```

```bash
play/bin/python app.py                # macOS / Linux
```

---

# 🏗 Build Executable

With the environment activated, run:

Windows (PowerShell):

```powershell
python -m PyInstaller app.py --noconsole --name "RFI-Flight ASCII Processor" --clean --collect-all customtkinter -y
```

macOS / Linux:

```bash
python -m PyInstaller app.py \
--windowed \
--name "RFI-Flight ASCII Processor" \
--clean \
--collect-all customtkinter \
-y
```

Executable will be generated in:

```
dist/
```

macOS:

```
dist/RFI-Flight ASCII Processor.app
```

Windows:

```
dist/RFI-Flight ASCII Processor.exe
```

---

# ▶️ Running the Executable

Open the executable from:

```
dist/
```

Double-click to launch.

---

# 🧭 How to Use

The window has an **Inputs** panel on the left and a **Results** panel on the right.

1. **Airtrack (RFI) file → Choose file...** — Excel with `Date`, `Appeared at the time in IST`,
   `Disappeared at the time in IST`, `ICAO`, `TAN` (and optionally `Area`, `Type of Aircraft`,
   `Coordinates`, `Exact Area`, `File number`). Several ICAO/TAN codes may share a cell (`5596, 8233`).
   Times may be `1659`, `448`, `approx 1215 hrs` or `1250/1310` (the last number is the end time).
2. **ASCII file(s) → Choose files...** — one or more Excel/CSV files with `TIME (CST)`, `TAN`, `ICAO`
   (and optionally `SOURCE`, `LATITUDE`, `LONGITUDE`, `HDG`, `SPED`, `ALT`). All files and sheets are merged.
3. **Report location → Save as...** (optional) — default `RFI_report.xlsx` next to the Airtrack file.
4. **Process data** — the progress bar follows the work row by row. Each step shows a green tick once set.

When processing finishes, the **Results** panel shows:

* **Status tiles** — counts of Found, Margin only, Not found and Skipped rows, in the same colours as
  the Excel report. Click a tile to show only those rows; click it again to show all.
* **Results table** — one row per RFI row: ICAO, TAN, IST window, pings, coverage, position check
  and the note explaining the status. Double-click a row to open the report.
* **Open report / Open folder** — open the Excel report (start with its **Summary** sheet) or the
  folder it was saved in.

## Matching rules

* CST = IST + 2h30m. A window ending after midnight continues on the next day.
* A ping matches when its TAN is in the RFI's TAN list **or** its ICAO is in the RFI's ICAO list.
* Pings between Appeared and Disappeared time are reported (**Found**). If there are none, pings
  within ±1 hour are reported and the row is marked **Margin only**.
* **Position check** is *Consistent* when the median distance to the reported coordinates is
  ≤ 150 km (`POSITION_TOLERANCE_KM` in `rfi_processor/processor.py`), otherwise *Deviates*.

---

# 📤 Output Format

| Sheet | Contents |
|---|---|
| `Summary` | One row per RFI row: status and note, RFI details, IST/CST window, pings, first/last seen (IST), coverage %, largest gap, altitude/speed ranges, median/max distance to the reported track, position check, ID conflicts, incomplete pings. The sheet name links to the flight sheet. |
| `01 TAN 5533`, … | One per matched RFI row, numbered by RFI row. The RFI context sits at the top, then the pings sorted by time: CST and IST date-time, gap since the previous ping, window, matched on, TAN, ICAO, position (DMS and decimal), HDG, SPED, ALT, distance to the reported track, source, ASCII file, flags. |
| `Data Quality` | Input files and row counts, duplicates removed, unreadable times, noise counts per column, the rules used. |

## Testing

With the environment activated, from the project root:

```bash
python data/test/run_test.py               # runs the processor and checks the report
```

Every line should print `[PASS]`, ending with `All checks passed`. The report is written to
`data/test/output/processed_test.xlsx`, which git ignores.

The test inputs in `data/test/inputs/` are already committed. To regenerate them:

```bash
python data/test/generate_test_inputs.py   # inputs with known answers
```

---

# 📦 requirements.txt

Dependencies used:

```
pandas
openpyxl
customtkinter
pyinstaller
numpy
python-dateutil
pytz
et-xmlfile
packaging
```

Install using:

```bash
pip install -r requirements.txt
```

---

# 🔄 Reset Function

Click **Reset** to:

* Clear the selected files and the save location
* Clear the results panel and the progress bar
* Allow fresh processing

The report already written to disk is kept.

---

# 🔒 Data Safety

The application:

* Does NOT modify input files
* Only reads input Excel files
* Writes output only to user-selected location

---

# 👨‍💻 Developer Notes

GUI:

```
app.py
```

Backend processing:

```
rfi_processor/processor.py
rfi_processor/readers.py
```

Executable packaging:

```
pyinstaller
```

---

# 📜 License

Internal / Proprietary Tool
Authorized use only.
