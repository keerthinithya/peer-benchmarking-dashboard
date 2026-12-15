# Backend files: peer benchmarking demo

## Folder layout (create these under Desktop\Peer_Dashboard)
```
Peer_Dashboard\
  01_Raw\                 their sheet: "Sample File - Peer Data Reference.xlsx"  (never edited)
  02_Incoming_Quarters\   quarter files in the upload layout (made by step 2, later by the pipeline)
  03_Output\              Peer_Data_Package.xlsx, peer_dashboard.html, Quarter_File_Template.xlsx
  04_Backend\             the files in this folder (scripts + dashboard_template.html)
```
Save every file from this folder into 04_Backend. The scripts find the other folders relative to themselves.

## Run order (Python 3 with openpyxl; Node.js only for step 4)
1. `python step1_clean_and_build_package.py`   cleans their sheet, writes Peer_Data_Package.xlsx
2. `python step2_make_quarter_files.py`        writes the Sep'26 file, the two TEST files and the template
3. `python step3_build_dashboard.py`           embeds the clean data into the template, writes peer_dashboard.html
4. `python step4_test_upload_checks.py`        runs the upload checks against the clean and faulty files
5. `python step5_generate_report.py`           writes a separate PDF report (KPI cards, charts, tables) from the files in 02_Incoming_Quarters
   (needs: python -m pip install matplotlib reportlab; optional quarter: python step5_generate_report.py "Sep'26")

## What each file is
| File | Role | One-line explanation |
|---|---|---|
| step1_clean_and_build_package.py | Cleaning and proof | Reads their sheet, turns NA and error cells into blanks, builds the 300-row table, and compares every cell back to their sheet |
| step2_make_quarter_files.py | Test data and layout | Writes one-row-per-company files, which are the contract for every future quarter |
| dashboard_template.html | The dashboard | HTML, CSS and JavaScript. Holds the upload parser, the checks, the averages and the views |
| step3_build_dashboard.py | Assembly | Puts the clean values into the template and writes the final single HTML file |
| masters.json | Reference | Company tiers and metric details with no values; lets step 5 run on GitHub without the raw sheet |
| report_api.py | Optional backend | A Flask route that builds the PDF when asked and returns it as a download (no stored PDF) |
| step5_generate_report.py | Report | Reads the same quarter files, applies the same checks and writes a separate PDF report with KPI cards, charts, tables and rule-based observations |
| step4_test_upload_checks.py and test_upload_checks.js | Testing | Run the dashboard's own JavaScript in Node and confirm the checks flag what they should |
| _work\ (created automatically) | Scratch | clean.json (clean values) and test inputs. Safe to delete |

## Where the logic lives
- Missing values: step 1 (blank stays blank) and dashboard_template.html, function avg() (averages skip blanks).
- Upload checks: dashboard_template.html, function ingest().
- Number formats (₹ crore, US$ bn, %): dashboard_template.html, function fmt().
- Glossary text: dashboard_template.html, array GL.

## What this is not
It is a prototype of the rules. In production the same rules move into a database and scheduled pipeline.
Parts of this code were written with AI assistance; read each file and be ready to explain it in your own words.
