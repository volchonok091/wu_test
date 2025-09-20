# ParaBank Automation Task

Python/Selenium implementation that satisfies the ParaBank practical automation assignment:

- Registers every customer defined in `ParaBank users.csv` (skips invalid profiles with detailed notes).
- Creates a new account for each valid user, requests a 10?000 USD loan with a 20?% down payment based on the configured initial deposit, and captures the outcomes.
- Collects the latest account balances, converts the relevant amounts to EUR, and exports an Excel report with all actions and sensitive customer data (DOB, debit card, CVV) for the operator.
- Logs out and closes the browser cleanly after each profile.

## Prerequisites

- Python 3.10+ and pip.
- Google Chrome (Selenium Manager will download the matching chromedriver automatically).
- Internet access to https://parabank.parasoft.com/.

Install dependencies:

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

If you prefer not to use a virtual environment, run the `pip install` command directly instead.

## Usage

```powershell
python parabank_automation.py --csv "ParaBank users.csv" --report "parabank_report.xlsx" --headless
```

Key options:

- `--csv` – path to the CSV file with customer profiles. Defaults to the provided file.
- `--report` – location for the resulting Excel report.
- `--headless` – run Chrome without opening a visible window (omit to watch the flow).
- `--verbose` – add detailed log output for debugging.

## Output

- `parabank_report.xlsx`
  - **Summary** sheet lists every profile, high-level status, error notes (for invalid/skipped users), and sensitive attributes requested in the task.
  - **Operations EUR** sheet enumerates each financial operation together with USD and EUR amounts.

Logs are written to stdout. Use them to verify individual steps (registration, loan approval, etc.).

## Data validation

The script runs basic hygiene checks (missing fields, non-numeric ZIP/phone, invalid deposits, unsupported account type). Profiles that fail validation are reported in the Summary sheet with status `INVALID_INPUT`, and the automation skips browser execution for them.

Adjust `USD_TO_EUR_RATE` in `parabank_automation.py` if you need a different conversion factor.
