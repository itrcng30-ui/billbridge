# BillBridge Community

**Privacy-screened development snapshot based on BillBridge 0.11.133.**

BillBridge is a local desktop utility for reviewing accounting imports, reconciling billing records, and preparing accounting entries for explicit review in Tally. It includes PDF text and optional Windows OCR, spreadsheets and XML import, ledger/customer matching, sales and purchase reconciliation, inventory and consumption workflow, and reporting.

## Important

This community edition is an experimental source distribution, not a certified accounting system or a production-ready binary. Review every proposed transaction, check the underlying bill, and validate on a test company before using it with any real accounts. Nothing in the test suite requires access to a hotel or accounting server.

Company data, customer details, identities, private mappings, business reports, original diagnostic fixtures, and original regression fixtures are intentionally not included. Built-in real-world OTA payer ID mappings and company labels have been cleared; the associated automatic buyer correction functionality is consequently unavailable with the default community settings. Do not restore private mapping data to source control. Ordinary channel labels can be configured locally using the application's settings.

## Getting started (Windows)

1. Install Python 3.10 or later with Tcl/Tk.
2. In an extracted source directory, create a virtual environment if desired.
3. Install the source dependencies with `python -m pip install -r requirements.txt`.
4. Run `python app.py` or double-click Start.bat.

The program uses an explicitly selected local Tally company over the loopback interface. Never expose the Tally service to untrusted networks. Opening this community snapshot is not authorization to post live accounting entries.

## Offline verification

```
python -m unittest -v test_public_smoke
python app.py --self-check-output offline-check.json
```

The community diagnostic runs synthetic smoke tests only. It does not call a Tally instance, read private invoices, or start a desktop GUI.

## Build

For Windows packaging, install the build requirements and run `python build_windows.py` on Windows. No executable is shipped with this snapshot. Third-party notices and licenses are retained.

## Privacy and contributions

Use synthetic examples when reporting issues. Never upload your local user_data directory, profiles, bills, guest records, real account identifiers, passwords, internal host names, reports, or production spreadsheets. Logs and export files can still be sensitive. Gitignore rules reduce common accidental commits; always inspect staged files before sharing. The original local project should not be overwritten with this community edition.

The application source is MIT-licensed; see LICENSE and THIRD_PARTY_NOTICES.md. This repository is an early community source release and does not establish actual adoption or production validation.
