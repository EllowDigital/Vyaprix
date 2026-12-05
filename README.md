<div align="center">

<img src="assets/app_logo.png" alt="Vyaprix logo" width="96">

# Vyaprix

**Simplify business. Streamline invoicing.**

A desktop invoicing and business record-keeping application by EllowLabs.

![Python](https://img.shields.io/badge/Python-Desktop-3776AB?style=flat-square)
![GUI](https://img.shields.io/badge/GUI-PySide6-41CD52?style=flat-square)
![Storage](https://img.shields.io/badge/Storage-SQLite-003B57?style=flat-square)
![Status](https://img.shields.io/badge/Status-Preview-D97706?style=flat-square)

</div>

---

## Overview

| Feature | What it does |
| :--- | :--- |
| Invoicing | Create invoices, manage GST breakdowns, print and generate PDFs |
| Business records | Manage customer profiles, product and service catalogs, payments and balances |
| Customization | Configure business details, branding and logos |
| Data and tools | SQLite storage, backups, restoration, barcode generation and PDF utilities |

**Preview build:** the application has migrated from Tkinter to PySide6. Final cleanup and verification are in progress; individual workflows and platform compatibility may vary.

## Quick start

```powershell
git clone https://github.com/EllowDigital/Vyaprix.git
cd Vyaprix
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe Vyaprix.py
```

Use a Python version compatible with [requirements.txt](requirements.txt). The commands above target Windows; Linux/macOS compatibility is not established.

## Developer reference

| Path | Responsibility |
| :--- | :--- |
| `Vyaprix.py` | Application entry point, GUI and business logic |
| `assets/`, `fonts/` | Branding and typography |
| `requirements.txt` | Runtime dependencies |
| `Vyaprix_Changelog.txt` | Change history |

Built with Python, PySide6, SQLite, ReportLab, pypdf, python-barcode and Pillow. Open contributions against `dev`; see [Contributing](CONTRIBUTING.md) and [Security](SECURITY.md).

## Data and responsible use

Protect customer information and backups. Validate invoice details, GST calculations and tax compliance before issuing documents. Vyaprix is a record-keeping utility, not professional accounting, tax or legal advice.

## License

See [LICENSE](LICENSE) for applicable terms. Third-party packages and assets retain their respective licenses.

---

<div align="center">
<sub>Developed by <a href="https://github.com/EllowDigital">EllowDigital</a></sub>
</div>
