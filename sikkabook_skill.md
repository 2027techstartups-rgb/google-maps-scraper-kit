# Sikkabook Leads Agent Skill

## Rules
- Keep core files (`engine/`, `scripts/`, `SKILL.md`, `README.md`, `CLAUDE.md`, `AGENTS.md`) untouched.
- Use `sikkabook_wrapper.py`, `sikkabook_countries.py`, and `sikkabook_xlsx.py` for Sikkabook runs.
- Default outputs:
  - Ghana: `input/input_ghana.txt` -> `output/sikkabook_ghana_leads.xlsx`
  - Global: `input/input_global.txt` -> `output/sikkabook_global_leads.xlsx`

## Columns
`Country`, `City`, `Category`, `Business_Name`, `Phone_WhatsApp`, `Email`, `Website`, `Social_Link`, `Source`, `Lead_Key`

## How to Run (6 Steps)
1. **Pick input and overrides:** Read the input file and apply any overrides (`Category`, `Country`, `City`, `Max_Results`, `Project_Name`). Start with a dry run or small test before big scrapes.
2. **Make search queries:** Build `<Category> in <City> <Country>` queries (or expand `ALL` / `GLOBAL` using `sikkabook_countries.py`).
3. **Scrape listings:** Pull public Google Maps results up to `Max_Results` per query. Leave missing fields blank for now.
4. **Clean phone and key:** Normalize phone numbers using the country code (for example, `233` for Ghana, `254` for Kenya). Put social links in `Social_Link`. Create `Lead_Key` in this order:
   - Normalized `Phone_WhatsApp`
   - `Business_Name` + `City` (lowercase)
   - `Website` or `Social_Link` (lowercase)
5. **Save and merge:** Load `output/{Project_Name}_leads.xlsx` if it exists, add new rows without wiping old ones, remove duplicates, and combine `Source` values.
6. **Fill blanks last:** Fill empty cells with `N/A` only after deduplication and merging are done.

## Cleanup
- Always run `py scripts/engine.py stop` after finishing.
