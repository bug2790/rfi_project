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
* 🖥 Desktop GUI, packaged as .exe / .app with PyInstaller
* 🔒 Input files are only read, never modified

---

# 📁 Project Structure

```
├── app.py                  GUI (customtkinter)
├── processor.py            matching + report engine
├── data_generation.py      synthetic sample generator
├── airtrack_data.xlsx      sample Airtrack (RFI) input
├── merged_ascii_data.xlsx  sample ASCII input
├── final_ASCII.xlsx        sample report produced from the two above
├── data/test/              test inputs with known answers + checker
└── requirements.txt
```

---

# ⚙️ Installation (Development Mode)

## Step 1: Create virtual environment

```bash
python -m venv play
```

Activate:

macOS / Linux:

```bash
source play/bin/activate
```

Windows:

```bash
play\Scripts\activate
```

---

## Step 2: Install dependencies

```bash
pip install -r requirements.txt
```

---

# 🏗 Build Executable

Run the following command:

```bash
pyinstaller app.py \
--windowed \
--name "RFI-Flight ASCII Processor" \
--clean \
--collect-all customtkinter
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

# ▶️ Running the Application

Open the executable from:

```
dist/
```

Double-click to launch.

---

# 🧭 How to Use

1. **📂 Select Airtrack (RFI) File** — Excel with `Date`, `Appeared at the time in IST`,
   `Disappeared at the time in IST`, `ICAO`, `TAN` (and optionally `Area`, `Type of Aircraft`,
   `Coordinates`, `Exact Area`, `File number`). Several ICAO/TAN codes may share a cell (`5596, 8233`).
   Times may be `1659`, `448`, `approx 1215 hrs` or `1250/1310` (the last number is the end time).
2. **🛰 Select ASCII File(s)** — one or more Excel/CSV files with `TIME (CST)`, `TAN`, `ICAO`
   (and optionally `SOURCE`, `LATITUDE`, `LONGITUDE`, `HDG`, `SPED`, `ALT`). All files and sheets are merged.
3. **💾 Select Output Location** — default `RFI_report.xlsx` next to the Airtrack file.
4. **🚀 Process Data** — then open the **Summary** sheet first.

## Matching rules

* CST = IST + 2h30m. A window ending after midnight continues on the next day.
* A ping matches when its TAN is in the RFI's TAN list **or** its ICAO is in the RFI's ICAO list.
* Pings between Appeared and Disappeared time are reported (**Found**). If there are none, pings
  within ±1 hour are reported and the row is marked **Margin only**.
* **Position check** is *Consistent* when the median distance to the reported coordinates is
  ≤ 150 km (`POSITION_TOLERANCE_KM` in `processor.py`), otherwise *Deviates*.

---

# 📤 Output Format

| Sheet | Contents |
|---|---|
| `Summary` | One row per RFI row: status and note, RFI details, IST/CST window, pings, first/last seen (IST), coverage %, largest gap, altitude/speed ranges, median/max distance to the reported track, position check, ID conflicts, incomplete pings. The sheet name links to the flight sheet. |
| `01 TAN 5533`, … | One per matched RFI row, numbered by RFI row. The RFI context sits at the top, then the pings sorted by time: CST and IST date-time, gap since the previous ping, window, matched on, TAN, ICAO, position (DMS and decimal), HDG, SPED, ALT, distance to the reported track, source, ASCII file, flags. |
| `Data Quality` | Input files and row counts, duplicates removed, unreadable times, noise counts per column, the rules used. |

## Testing

```bash
python data/test/generate_test_inputs.py   # inputs with known answers
python data/test/run_test.py               # runs the processor and checks the report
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

Click:

```
🔄 Reset
```

This will:

* Clear selected files
* Reset save location
* Reset progress bar
* Allow fresh processing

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
processor.py
```

Executable packaging:

```
pyinstaller
```

---

# 📜 License

Internal / Proprietary Tool
Authorized use only.


.\play-win\Scripts\python.exe -m PyInstaller app.py --noconsole --name "RFI-Flight ASCII Processor" --clean --collect-all customtkinter -y
