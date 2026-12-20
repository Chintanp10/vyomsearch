# Company Finder (Config-Driven & GitHub Actions Ready)

This tool automatically finds the following information for every company in an Excel or CSV file:

1. **Official Website**
2. **Company LinkedIn Page** (Green cell = found on website, Yellow cell = found via search)
3. **Directors / Founders & their LinkedIn Profiles** (via CIN & public records)

It never opens `linkedin.com` directly and never logs into any account.

---

## Project Files

| File | Purpose |
| :--- | :--- |
| `company_finder.py` | Main Python script. Reads all settings strictly from `config.json`, processes only the next batch of rows, and saves progress. |
| `config.json` | Single control panel for input/output filenames, batch size per run, delays, search provider, and output column visibility (`true`/`false`). |
| `requirements.txt` | Required Python packages. |
| `run_state.json` | Auto-created file that tracks `next_index` so the next hourly run resumes right where the previous run stopped. |
| `companies_with_website.xlsx` | Input Excel/CSV file containing company rows (`CIN`, `CompanyName`, etc.). |
| `companies_final.xlsx` | Output Excel file generated and updated after every batch. |

---

## How Batching & Resume Works

* Suppose your input file has **100 rows** and `batch_size_per_run` in `config.json` is `6`.
* **Run 1 (Hour 1):** Processes rows **1 to 6**. Even if 3 are found and 3 are not found, `run_state.json` saves `next_index: 6`.
* **Run 2 (Hour 2):** Starts directly from **row 7 to 12**.
* Already-processed rows are **never repeated**, and the final remaining rows are processed automatically until all 100 rows are complete.

---

## Configuration (`config.json`)

All settings live in `config.json` (there is no duplicate `DEFAULT_CONFIG` inside `company_finder.py`):

* **`files`**: Set `input_file`, `output_file`, and `state_file`.
* **`columns`**: Map your input Excel/CSV column names (`cin`, `company_name`, `address`, `state`).
* **`execution`**:
  * `batch_size_per_run`: Number of companies to process per run (default `6`).
  * `append_mode`: When `true`, merges existing rows from `output_file` so manual edits are preserved.
  * `skip_already_searched`: When `true`, skips rows that have already been searched.
  * `retry_not_found`: Set to `true` if you want to retry rows where no LinkedIn URL was found.
  * `reset_when_all_done`: When `false`, stops once all rows are completed.
* **`search`**: Control `provider` (`"auto"`, `"ddg"`, or `"serper"`), query pauses, delays between companies, and domain guessing.
* **`cleanup`**: Automatically removes shared directory domains that appear on too many companies.
* **`output_columns`**: Toggle any column `true` or `false` to show or hide it in `companies_final.xlsx`.
  * Set `"keep_input_columns": false` if you only want the `CIN` column plus the enabled generated columns in the output file.
  * Even if you hide `Website Searched`, `LinkedIn Searched`, or `Person Searched` by setting them to `false`, `run_state.json` still prevents any row from repeating.

---

## Running Locally

```bash
pip install -r requirements.txt
python company_finder.py
```

You can also override config values from the command line:

```bash
python company_finder.py --config config.json --limit 5
```

### Optional: Serper API (Google Search)

DuckDuckGo is free but rate-limits if you send too many queries quickly. For faster, block-free Google results:

* **Windows CMD:** `set SERPER_API_KEY=your_api_key_here`
* **Windows PowerShell:** `$env:SERPER_API_KEY="your_api_key_here"`
* **GitHub Actions:** Add `SERPER_API_KEY` under **Settings → Secrets and variables → Actions → New repository secret**.

---

## GitHub Actions Timer

The hourly schedule is configured inside your GitHub Actions workflow file (`.github/workflows/auto_run.yml`), not inside `config.json`:

```yaml
on:
  schedule:
    - cron: "0 * * * *"
```