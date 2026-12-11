# Peer benchmarking dashboard (prototype)

A prototype for benchmarking 12 IT services companies (3 tiers) on 25 metrics, built from a supplied sample sheet.
It shows how missing values, wrong values and new quarters are handled, and what the real version would add.

## What it does
- Peer benchmark table with tier averages that ignore blanks
- Tier comparison, quarterly trends, data quality checks and a glossary of short forms
- Upload a quarter file (one row per company) and every view updates; flagged values are left out until reviewed
- Revenue is shown in INR crore; "Revenue in Bn" is assumed to be US$ (to confirm)

## Folders
- 03_Output: peer_dashboard.html, the dashboard (open it in a browser; internet is needed for Excel upload)
- 04_Backend: scripts that clean the data, build the dashboard and test the upload checks (see the README inside)
- 05_Demo_Test_Files: test files for trying the upload (made-up numbers, not real results)
- Not stored here: the original sample sheet and the real Sep'26 file, because they are company data

## How to try it
1. Download 03_Output/peer_dashboard.html and open it in a browser.
2. Click Upload quarter files and choose a file from 05_Demo_Test_Files. The clean file adds Dec'26. The FAULTY file shows the checks on the Data quality tab.

## Limits
- Prototype on sample data: only Sep'26 is real, and the Dec'26 files are test data.
- Uploaded data stays in the browser tab and is not saved.
- The production version would add a database, scheduled intake (filings, SAP read-only), document extraction, an approval step and scheduled refresh.
- Parts of the code were written with AI assistance.
