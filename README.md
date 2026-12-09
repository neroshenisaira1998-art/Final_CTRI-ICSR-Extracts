# CTRI registry analysis: automatic extraction (2021-2025)

Collects a random sample of CTRI records registered 1 Jan 2021 - 31 Dec 2025 (India site, interventional or
observational) and fills the Excel template: 100+ columns on `Extraction` plus `Contacts`, `Sites`, `Ethics`,
`Interventions` and `Outcomes` sheets. Data come only from public CTRI pages.

## Files
- `ctri_scraper.py` the script
- `CTRI_Data_Extraction_Template_v2.xlsx` blank extended template (the script also upgrades the old 61-column one)
- `requirements.txt` libraries

## Run (Command Prompt, inside the project folder)
1. Offline test on a saved page (no internet needed):
   `python ctri_scraper.py parse CTRI_sample.html --out test_output.xlsx`
2. **Pilot, one command** (finds the 2021-2025 ID range, draws 20 random records, fetches, filters, writes Excel):
   `python ctri_scraper.py --contact you@example.com --template CTRI_Data_Extraction_Template_v2.xlsx auto --n 20 --out pilot.xlsx`
3. Check the 20 rows against the live pages, then run the real sample (same seed => same sample):
   `python ctri_scraper.py --contact you@example.com --template CTRI_Data_Extraction_Template_v2.xlsx auto --n 400 --out ctri_400.xlsx`

Output also includes `sampling_log.csv` (every ID tried and why rejected; cite in Methods), `sampled_ids.txt`,
`id_range.txt` and the `raw_html` folder (cached copies of every page, so re-runs do not re-download).

## If something goes wrong
- Certificate warning on a company network: add `--insecure` before `auto`.
- "CTRI is not reachable": firewall/proxy. Try another network, or ask IT to allow ctri.nic.in.
- Stopped halfway or Ctrl+C: partial results are saved; re-run the same command and cached pages are reused.
- Fewer records than requested: re-run, or raise `--max-attempts`.

## Methods notes
- Internal record ID range is found by binary search on registration dates, padded 5% each side. IDs are only roughly
  chronological, so the exact Registered On date of every fetched record is checked against the window.
- Random draw: IDs shuffled with `--seed` (default 2026) and taken in order until n eligible records are kept.
- The scraper proposes values. Therapeutic area, borderline sponsor/outcome codes and PubMed searches for completed
  trials stay for a human (see Ambiguity Flag and Coder Notes).
- Pause of about 2-3 seconds between page requests. Please keep it. Check CTRI's terms of use.
- PI names and emails are public on CTRI. Keep them out of anything you publish unless needed.
