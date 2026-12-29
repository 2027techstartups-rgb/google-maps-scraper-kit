# Sikkabook Leads Scraper Skill

## Scope & Guardrails
- Keep upstream files (`engine/`, `scripts/`, `SKILL.md`, `README.md`, `CLAUDE.md`, `AGENTS.md`) untouched.
- Use isolated Sikkabook inputs and outputs:
  - Ghana: `input/input_ghana.txt` -> `output/sikkabook_ghana_leads.xlsx`
  - Global: `input/input_global.txt` -> `output/sikkabook_global_leads.xlsx`

## Output Schema
`Country`, `City`, `Category`, `Business_Name`, `Phone_WhatsApp`, `Email`, `Website`, `Social_Link`, `Source`, `Lead_Key`

## 6-Step Pipeline
1. **Select & Read Input:** Load the target input file; allow CLI/prompt overrides for `Category`, `Country`, `City`, `Max_Results`, and `Project_Name`.
2. **Build Search Queries:** Generate `<Category> in <City> <Country>` queries (or expand `ALL`/`GLOBAL` using country/city presets).
3. **Scrape / Extract:** Pull public listings up to `Max_Results` per query and map fields without filling `N/A` yet.
4. **Normalize & Key:** Keep blanks as null/empty; normalize phones with country code (e.g., Ghana `233` canonicalization so `024...` and `+233...` match); merge socials into `Social_Link`; generate `Lead_Key`:
   - Priority 1: Normalized `Phone_WhatsApp`
   - Priority 2: `lowercase(Business_Name)|lowercase(City)`
   - Priority 3: `lowercase(Website)` or `lowercase(Social_Link)`
5. **Load, Append & Deduplicate:** Load existing `output/{Project_Name}_leads.xlsx` if present, merge rows (never overwrite), deduplicate on `Lead_Key` (plus `Business_Name + City` cross-check for phone-missing vs phone-present rows), and combine `Source` values on duplicates.
6. **Finalize & Save:** Fill remaining blank fields with `N/A` after deduplication and save to `output/{Project_Name}_leads.xlsx`.
