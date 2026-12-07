# Validación Factura Global

**Global Invoice Validation: an SAP-to-Excel reconciliation engine.** One click turns 11 SAP extracts into an audit-ready workbook that compares the General Ledger against the electronic invoices registered with Mexico's tax authority (SAT).

![Python](https://img.shields.io/badge/Python-3-3776AB?logo=python&logoColor=white)
![Windows](https://img.shields.io/badge/Windows-desktop-0078D6?logo=windows&logoColor=white)
![SAP GUI Scripting](https://img.shields.io/badge/SAP%20GUI-Scripting-0FAAFF?logo=sap&logoColor=white)
![pandas](https://img.shields.io/badge/pandas-150458?logo=pandas&logoColor=white)
![PyInstaller](https://img.shields.io/badge/packaged%20with-PyInstaller-informational)

<!-- Optional: add a screenshot of the GUI here, e.g. ![GUI](docs/gui.png) -->

## Why it exists

Every day, accountants have to confirm that the sales booked in the ledger match the invoices stamped with the tax authority. Doing it by hand means running several SAP transactions, copying document lists from one report into the next, and building lookup tables in Excel before the real analysis can even start. This tool automates the whole chain, so the team spends its time on the differences instead of on gathering the data.

## At a glance

| | |
|---|---|
| **Input** | 11 SAP extracts: G/L line items, e-invoice monitor, billing documents, customer master, accounting headers |
| **Output** | One Excel workbook (up to 18 tabs) with live formulas and a rule-based *Differences* report |
| **Speed** | Dependency-aware parallel passes: with 3 SAP sessions open, 11 sequential steps run as 5 passes |
| **Runs as** | Desktop GUI (one click) or a headless CLI, ready for Windows Task Scheduler |
| **Codebase** | ~11k lines of Python in 8 modules, Model-View-Controller |
| **Delivery** | Stand-alone Windows executable, no Python install needed |
| **Timeline** | June to December 2026 |

<!-- Add measured impact here, e.g. "Manual process: X h/day → automated: Y min" -->

## Highlights

- ⚡ **Parallel SAP extraction.** A scheduler sorts the 11 extracts by dependency and runs each pass across separate SAP GUI sessions, with one thread and one COM apartment per window. An extract that needs another one's output waits for it, a pre-flight check refuses to run two extracts that would write the same file at once, and everything else runs side by side.
- 🔗 **Chained extractions, zero copy-paste.** Document lists for later extracts are computed in memory from earlier ones and pasted into SAP's multiple selection through a lock-protected clipboard that is read back before every paste.
- 🖱️ **One click, or none.** *Full run* downloads and consolidates in one go. The same engine runs headless from the command line with exit codes, timestamped logs, and a single-run mutex.
- 📊 **Audit-ready workbook.** Raw extracts, summary tables, live `XLOOKUP` cross-references, and a *Differences* sheet where a fixed rule catalog assigns status, error, and next action to each document with traffic-light colors. Control checks at the top of the summary must read zero, and formula columns carry cell notes that explain their filters and logic.
- 🛡️ **Fails loudly, never silently.** Guards stop a run instead of exporting wrong data: Excel row-limit truncation, "no data" screens, files still being written, clipboard mismatches. The rule engine uses three-valued logic, so a missing value can never trigger the wrong rule.
- 🧩 **Built for a locked-down corporate PC.** Standard library first (for example, the Windows Restart Manager through `ctypes` to free locked files), heavy modules excluded from the build, and an antivirus-friendly `--onedir` executable.

## How it works

```mermaid
flowchart LR
    subgraph R1["1st run · 4 extracts"]
        direction TB
        P1["Pass 1<br/>G/L items ‖ e-invoice monitor"] --> P2["Pass 2<br/>Invoice list ‖ Accounting docs"]
    end
    subgraph R2["2nd run · 7 extracts"]
        direction TB
        P3["Pass 3<br/>VBRK ‖ VBRP ‖ VBRL"] --> P4["Pass 4<br/>KNA1 ‖ KNVP ‖ BKPF"] --> P5["Pass 5<br/>e-invoice monitor ±1 day"]
    end
    R1 --> L["Lists for the 2nd run<br/>(computed in memory)"] --> R2 --> X["📊 Consolidated<br/>Excel workbook"]
```

| Pass | Extract | SAP source | What it adds |
|:---:|---|---|---|
| 1 | G/L line items *(nicknamed **Gallo**, "rooster": squint at FAGLL03)* | `FAGLL03` | Ledger side of the reconciliation |
| 1 | E-invoice monitor *(**Monivoi**)* | Custom Z-report | Tax-authority side: stamped invoices and UUIDs |
| 2 | Invoice list | `VBRL` table | Invoice amounts for the documents in the monitor |
| 2 | Accounting documents | `FB03` | Reference keys for credit notes and vouchers |
| 3 | Billing header | `VBRK` table | Sold-to customer per invoice |
| 3 | Billing items | `VBRP` table | Order reason and item category |
| 3 | Invoice list (2nd) | `VBRL` table | Invoice lists for still-unmatched documents |
| 4 | Customer master | `KNA1` table | Customer name and tax ID |
| 4 | Customer partners | `KNVP` table | Bill-to partner |
| 4 | Accounting header | `BKPF` table | Reversed-document flag |
| 5 | E-invoice monitor (2nd) | Custom Z-report | UUIDs stamped a day early or late |

Parallel mode is optional. Sequential mode runs the same 11 steps one after another on a single SAP session.

## Architecture

```mermaid
flowchart TB
    M["main.py<br/>entry point"] -->|no arguments| V["View<br/>GUI_frontend.py"]
    M -->|arguments| CLI["Headless runner<br/>cli_runner.py"]
    V <--> C["Controller<br/>controller.py"]
    CLI --> C
    C --> S["Model: extraction<br/>sap_downloads.py"]
    C --> T["Model: transformation<br/>consolidation.py"]
```

```text
src/
├── main.py            # Entry point: no arguments → GUI, any argument → CLI
├── GUI_frontend.py    # View: tkinter only; SAP and pandas imports are forbidden here
├── controller.py      # Controller: wires the GUI, runs sequential or parallel passes
├── sap_downloads.py   # SAP GUI scripting: one class per extract, shared download engine
├── consolidation.py   # CSV → Excel: one stage class per tab, no SAP, no tkinter
├── cli_runner.py      # Headless full run: exit codes, logs, single-run mutex
├── utils.py           # Date offsets, account lists, file names, config helpers
├── build_exe.py       # PyInstaller build script
└── assets/            # App icon and logo
```

Design rules that kept months of iteration maintainable:

- **One source of truth.** Date offsets, G/L accounts, and the list of extracts live only in `utils.py`. The SAP queries, the Excel tabs, and the GUI's file preview all read from it.
- **An import wall.** The GUI opens and is testable without SAP, and the CLI never loads tkinter, so the scheduled run starts fast.
- **Shared engines.** The GUI button and the CLI call the same dialog-free functions; only the wrappers differ.
- **Robust to SAP layouts.** Column headers are matched after normalization (accents, case, punctuation), never by raw string.
- **Sized for real volumes.** Ledger extracts can exceed a million rows, so intermediate files are UTF-8 CSV.

## Getting started

**Requirements:** Windows, SAP GUI with scripting enabled and an active session, Microsoft Excel, Python 3 with `pandas`, `openpyxl`, and `pywin32`.

```bash
python main.py                      # Desktop GUI
python GUI_frontend.py              # GUI preview, no SAP needed
python utils.py                     # Smoke test of the file-name helpers

# Headless full run (download + consolidation)
python main.py --corrida-completa --fecha 03.11.2026
python main.py --corrida-completa --desde 01.11.2026 --hasta 03.11.2026 --paralelo --sociedad XX01
```

For parallel mode, open two extra SAP GUI sessions first (three in total). The tool never opens a session by itself: with fewer sessions it splits the passes, and with only one it falls back to sequential mode.

**Exit codes** (for schedulers): `0` success · `1` workbook created with warnings · `2` invalid arguments · `3` another run in progress · `4` failed, no workbook · `130` interrupted.

**Build the executable:**

```bash
.venv\Scripts\activate
python build_exe.py                 # → dist\ValidacionFacturaGlobal\ValidacionFacturaGlobal.exe
```

## Roadmap

- Unattended Monday-to-Friday runs through Windows Task Scheduler (the CLI, exit codes, and logs are already in place).
- A formal automated test suite.

## Notes

- **Anonymization.** Company codes, G/L account numbers, and SAP layout-variant names shown here are illustrative placeholders. Some in-code identifiers, sheet names, and status messages remain in Spanish, reflecting the tool's original operating environment.
- **Scope.** This is an internal finance-automation tool published as a portfolio piece to demonstrate SAP automation, data engineering, and audit-oriented design. It is not a general-purpose product.

## Author

**Jesús ("Chucho")**, automating repetitive finance work so teams can focus on analysis.

Requirements, stakeholder testing, and delivery by the author.
