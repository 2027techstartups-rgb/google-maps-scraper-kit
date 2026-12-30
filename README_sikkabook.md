# Sikkabook Wrapper Guide

This guide explains the Sikkabook setup on top of `google-maps-scraper-kit`.
Do not edit the core repo files (`engine/`, `scripts/`, `SKILL.md`, `README.md`, `CLAUDE.md`, `AGENTS.md`).

## Files We Added
- `sikkabook_wrapper.py`: main CLI and runner
- `sikkabook_countries.py`: country presets and phone number formatting
- `sikkabook_xlsx.py`: Excel saving, deduplication, and merging
- `sikkabook_test.py`: offline tests
- `sikkabook_skill.md`: instructions for the leads agent
- `input/input_ghana.txt`: Ghana preset
- `input/input_global.txt`: Global / multi-country preset

## Input Files
- `input/input_ghana.txt`: Ghana cities, shop categories, `Max_Results: 40`, `Project_Name: sikkabook_ghana`
- `input/input_global.txt`: global/country template with runtime overrides, `Max_Results: 40`, `Project_Name: sikkabook_global`

## Output File
- Saved at `output/{Project_Name}_leads.xlsx`
- Columns: `Country`, `City`, `Category`, `Business_Name`, `Phone_WhatsApp`, `Email`, `Website`, `Social_Link`, `Source`, `Lead_Key`

## Helpful Commands
- Offline tests: `py sikkabook_test.py`
- Dry run (check before scraping): use `--dry-run` with your wrapper command
- Stop the scraper engine when done: `py scripts/engine.py stop`

## Good to Know
- Cursor cannot preview `.xlsx` files inside the editor. Open them in Excel or Google Sheets.
- If the file is already open in Excel during a run, extra results may go to an `_unsaved_` file.
- Double-check the exact Ghana city count in `input/input_ghana.txt` before finalizing docs.
