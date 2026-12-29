# Sikkabook Wrapper Guide

This guide documents the isolated Sikkabook layer on top of `google-maps-scraper-kit`.
Upstream base files (`engine/`, `scripts/`, `SKILL.md`, `README.md`, `CLAUDE.md`, `AGENTS.md`) remain untouched.

## Input Files
- `input/input_ghana.txt`: 10 Ghana cities, Sikkabook shop categories, `Max_Results: 40`, `Project_Name: sikkabook_ghana`.
- `input/input_global.txt`: Global/country-level template with runtime category override, `Max_Results: 40`, `Project_Name: sikkabook_global`.

## Dynamic Output Naming
- `output/{Project_Name}_leads.xlsx`
- Columns: `Country`, `City`, `Category`, `Business_Name`, `Phone_WhatsApp`, `Email`, `Website`, `Social_Link`, `Source`, `Lead_Key`

## Pipeline Summary
Follow `sikkabook_skill.md` for the 6-step workflow:
1. Read input + apply runtime overrides
2. Build queries
3. Extract public listings
4. Normalize phones/socials + generate 3-tier `Lead_Key` (keep blanks until dedup)
5. Append to existing workbook, deduplicate, and combine `Source`
6. Fill remaining blanks with `N/A` and save `.xlsx`
