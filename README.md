# iLab Automation Suite

Automates common tasks in the iLab portal such as Services, Resources, Service Projects, and Time Entry, through a unified GUI built with Tkinter and Selenium.

---

## Features

- **Service Automation**: Submit, update, and manage service requests.
- **Resource Automation**: Handle resource allocation submissions from Excel.
- **Service Project Automation**: Create and update service project entries.
- **Time Entry Automation**: Log user time entries in bulk from spreadsheets.
- **Unified GUI**: Launch any of the four automations from a single interface.
- **Logging**: Detailed logs written to `logs/` for audit and troubleshooting.
- **Documentation**: Step-by-step PDF guides in `documentations/`.

---

## Prerequisites

- **Python** ≥ 3.8
- **Google Chrome** browser
- **ChromeDriver** executable in your `PATH` (version matching your Chrome)
- **pip** for Python package installation

---

## Installation

```bash
git clone <repository-url>
cd iLab_automation
pip install -r requirements.txt
```

---

## Configuration

1. **Excel Templates**  
   - Follow the PDF guides in `documentations/` to prepare your `.xlsx` files.

2. **Logging**  
   - Ensure the `logs/` directory is writable by your user.

---

## Usage

```bash
python automation_ui.py
```

1. Launch the GUI.  
2. Click **Browse** to select the script or input file.  
3. Choose one of:
   - `service_automation.py`
   - `resource_automation.py`
   - `service_project_automation.py`
   - `time_entry.py`  
4. Click **Run** and monitor the status dialog.

---

## Project Structure

```
iLab_automation/
├─ automation_ui.py
├─ service_automation.py
├─ resource_automation.py
├─ service_project_automation.py
├─ time_entry.py
├─ ilab_utils.py
├─ documentations/
│  ├─ Instructions for Service Spreadsheet.pdf
│  ├─ Instructions for Resource Spreadsheet.pdf
│  └─ Time Entry Automation Instructions.pdf
├─ logs/
├─ icons/
└─ venv/
```

---

## Contributing

1. Fork the repository.  
2. Create a feature branch:
   ```bash
   git checkout -b feature-name
   ```
3. Commit your changes:
   ```bash
   git commit -m "Add feature"
   ```
4. Push to your branch:
   ```bash
   git push origin feature-name
   ```
5. Open a Pull Request for review.