# Trackr

A Python CLI tool that fetches LinkedIn tech job listings and exports deduplicated results to Excel (`trackr_jobs.xlsx`).

## Project Structure

```text
Trackr/
├── __pycache__/      # Python bytecode cache (gitignored)
├── .env              # Local configuration (gitignored)
├── .env.example      # Configuration template
├── .gitignore        # Excludes venv/, .env, *.xlsx, __pycache__/
├── README.md
├── requirements.txt  # Python dependencies
├── trackr.py         # Main CLI script
└── venv/             # Virtual environment (gitignored)
```

## Setup

1. Create a virtual environment and install dependencies:

   ```bash
   python3 -m venv venv
   source venv/bin/activate
   pip install -r requirements.txt
   ```

   _(On Windows PowerShell: `venv\Scripts\Activate.ps1`)_

2. Create `.env` from `.env.example`:
   ```bash
   cp .env.example .env
   ```
   Update `.env` as needed. `LINKEDIN_LI_AT` is optional.

## Usage

```bash
python3 trackr.py
```

## Output (`trackr_jobs.xlsx`)

Appends deduplicated listings to the **`Jobs`** sheet with columns:

`Role Query` | `Title` | `Company` | `Location` | `User Experience Input` | `Applicants` | `Status` | `URL` | `Posted (Hours Ago)` | `Scraped At (UTC)`

Possible `Status` values:

- `OK`
- `High Applicants (>=N)`
- `Age <X>h`
- `Possible Scam`
- `Detail Rate-Limited` / `Detail HTTP <code>`

## Notes

- Uses LinkedIn's public `/jobs-guest/` endpoints; results are keyword- and location-based rather than tied to a logged-in profile feed.
- Rate limits (`429`) trigger silent retries, User-Agent rotation, and incremental batch saves.
- `.env` and `*.xlsx` are gitignored—do not commit them.
