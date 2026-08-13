# Popdata Unicon Mahalla (Mahalla.ijro.uz Auto-Assistant) ⚙️🤖

🚀 **Popdata Unicon Mahalla** is an automation desktop utility designed for social workers in neighborhood citizen assemblies (MFY) in Uzbekistan. It automates searching, verifying, and preparing enrollment forms for citizens on the national portal **[mahalla.ijro.uz](https://mahalla.ijro.uz)**.

Using a combination of **Python, Selenium WebDriver, and Tkinter GUI**, this program parses user lists from Excel spreadsheets, automates browser actions, and generates detailed status reports, saving hours of manual data entry.

---

## 🇺🇿 Foydalanish Bo'yicha Qisqa Qo'llanma (Uzbek)

Batafsil ma'lumot va tushunish oson bo'lgan qo'llanma uchun ushbu hujjatni o'qing:  
➡️ **[FOYDALANISH_QOLLANMASI.md](FOYDALANISH_QOLLANMASI.md)**

---

## Key Features 🌟

- **Excel Sheet Parsing**: Parses citizen lists from any `.xlsx`/`.csv` files mapping their JSHSHIR (PINFL) and names.
- **Auto-Fill & Clean**: Dynamically extracts phone numbers from the Excel list (matching columns like `TEL`, `TELEFON`, `PHONE`, etc.), cleans formatting, and pre-fills it inside the citizen profile form.
- **Auto-Save & Delays**: Configures a slider (0.5 to 5.0 seconds) to set a custom wait delay, after which the utility automatically clicks the "Saqlash" (Save) button to commit citizen registry profiles without manual intervention. Toggleable via checkboxes directly on the interface.
- **Auto-validation**: Identifies formatting errors, duplicates, and checks citizen age/birthdate based on JSHSHIR algorithm.
- **Workflow Automation**:
  - Automatically launches Google Chrome & navigates to the portal.
  - Searches JSHSHIR and determines citizen registration status.
  - Automatically handles *Already Registered* or *Not in this region* cases.
  - Opens, pre-fills, and automatically saves citizen profiles when unregistered (if Auto-Save is checked).
- **Detailed Reporting**: Generates both `.xlsx` and `.csv` reports containing execution logs, timestamps, and classifications.
- **Data Privacy**: Operations are done fully locally on your device; no citizen records are exported to third-party servers.

---

## Tech Stack 🛠️

- **Core**: Python 3.9+
- **Automation**: Selenium Webdriver
- **Interface**: Tkinter (Standard GUI Library)
- **Data Wrangling**: Pandas, Openpyxl
- **System input**: Pynput (for background global hotkeys)

---

## Project Structure 📂

```
📁 Mahalla_Unicon/
│
├── .gitignore                   # Keeps repository clean of build output and personal data
├── PopUnicon_yordamchi.py       # Main Application Source Code
├── aholi-worker.user.js         # Complementary Tampermonkey userscript
├── FOYDALANISH_QOLLANMASI.md    # Detailed guide for end-users (Uzbek)
├── INSTRUKSIYA.txt              # Setup cheat sheet
├── build.bat                    # Script to build executable release via PyInstaller
├── PopUnicon.spec               # PyInstaller build specs
└── requirements.txt             # Python dependencies
```

---

## Developers & Installers Guide 💻

### 1. Requirements

Ensure you have the following installed on your machine:
- **Python 3.9+** (Must be added to system `PATH` during installation).
- **Google Chrome** (Updated to the latest version).
- **ChromeDriver** matching your Chrome version (stored in the same directory as the script).

### 2. Dependency Installation

Open terminal/cmd in the project root directory and run:

```bash
pip install -r requirements.txt
```

*Requirements content:* `pandas`, `selenium`, `pynput`, `colorama`, `openpyxl`.

### 3. Usage

Run the master script directly:

```bash
python PopUnicon_yordamchi.py
```

---

## Operational Manual & Keyboard Controls ⌨️

### Input Format
The program reads **`ro'yhat.xlsx`** (or any chosen spreadsheet) placed in the same folder.
- Column structure must contain:
  - **JSHSHIR** (or PINFL): 14 digits index.
  - **F.I.O** (or FIO / ФИО): Full name of the citizen.

### Hotkeys and Controls
During automation, the following global hotkeys can be pressed in the background:
- **`F8`**: Pause / Resume the automation engine.
- **`Ctrl + 1`**: Decrease speed (useful for slower internet connections).
- **`Ctrl + 2`**: Increase speed.
- **Mute Sound**: Can be enabled directly through the desktop user interface.

---

## Security & Data Integrity 🛡️

This software is designed under local-execution principles. **No citizen information (names, JSHSHIR, addresses) is sent, stored, or leaked to third-party endpoints.** Everything runs locally through a secure, automated layout of your browser.

---

## Troubleshooting 🔍

1. **`chromedriver` mismatch error**: Make sure your Chrome version matches the ChromeDriver executable. You can configure automatic driver updates or manually replace `chromedriver.exe` in the root folder.
2. **`ModuleNotFoundError`**: Run `pip install -r requirements.txt` again to ensure all modules are loaded.
3. **`ro'yhat.xlsx` not found**: Ensure you placed your Excel sheet in the root directory and named it correctly, or browse and select the file using the GUI's "Tanlash" button.

---

## Authors & Contacts 📞

- **Author**: Valijon Ergashev
- **Support & Customizations**: +998 77 342 33 21
- **Copyright**: 2026 Popdata Avtokiritish Tizimi

Licensed under MIT License. Check the codebase for contribution guidelines.
