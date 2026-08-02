# TravelTech Flight Booking Confirmation RPA

Week 4 troubleshooting and debugging project for TravelTech Solutions. The supplied Excel-and-email pseudocode was redesigned around the required flight booking confirmation scenario, corrected, optimized, and implemented as a runnable Python reference solution.

## Submission artifacts

- `flight_confirmation_rpa.py` — corrected and optimized runnable implementation
- `corrected_optimized_rpa_pseudocode.txt` — platform-neutral RPA workflow
- `TravelTech_RPA_Troubleshooting_Report.docx` — full analysis, error inventory, resolutions, optimization, reflection, and APA references
- `TravelTech_RPA_Debugging_Presentation.pptx` — seven-slide presentation with speaker notes
- `VIDEO_RECORDING_GUIDE.md` — 5–7 minute recording outline
- `data/sample_flight_bookings.xlsx` — twelve-row test workbook containing valid and intentional invalid cases
- `sample_processed_output.xlsx` — dry-run evidence with processed, exception, and summary sheets
- `tests/test_flight_confirmation_rpa.py` — focused automated tests

## What was corrected

The review identified 22 defects across configuration, data handling, calculation/output, email/security, and recovery/logging. Key fixes include configuration-driven paths, workbook/schema validation, header-based field access, row-level email and amount checks, `Decimal` arithmetic, duplicate detection, timestamped output, environment-provided credentials, TLS, SMTP timeout/retry, dry-run mode, structured logs, and explicit exception handling.

## Run locally

Python 3.11 or newer is recommended.

```bash
python -m venv .venv
```

Activate the environment, then install and run:

```bash
pip install -r requirements.txt
python flight_confirmation_rpa.py --config traveltech_rpa_config.json
```

The supplied configuration has `dry_run` set to `true`, so the program prepares confirmation messages without contacting passengers or requiring SMTP credentials.

Run the tests with:

```bash
python -m unittest discover -s tests -v
```

## Authorized SMTP test

Use only a sandbox mailbox and non-customer addresses. Set `dry_run` to `false` and provide these variables through the execution environment or an approved secret manager:

- `TRAVELTECH_SMTP_HOST`
- `TRAVELTECH_SMTP_USER`
- `TRAVELTECH_SMTP_PASSWORD`
- `TRAVELTECH_FROM_EMAIL`

Do not commit real credentials. The SMTP port, TLS/SSL selection, timeout, and retry count are controlled in `traveltech_rpa_config.json`.

## Verification evidence

- 5 of 5 unit tests passed
- 12 input rows processed
- 7 valid rows and 5 isolated exceptions
- 1 duplicate reference detected
- 5 eligible confirmation messages prepared in dry-run mode
- 0 send failures
- confirmed-booking total: **$3,135.50**
- observed local dry-run time: **0.167 seconds** (not a production benchmark)

## Proposed repository URL

The presentation and report use this repository path:

<https://github.com/RiccardoD25/traveltech-flight-confirmation-rpa>

Create the repository with that exact name before submitting so the embedded script and report links resolve correctly.

