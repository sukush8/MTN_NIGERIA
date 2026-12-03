# MTN Nigeria – Automation Dashboards

Builds the MTN Nigeria CRBT + Lyrics + Callerfeel dashboards from CSV exports into a single,
fully offline HTML file (charts, tables, filters and Excel / PPT download built in).

## What is in this repository

| File | Purpose |
|---|---|
| `engine.py` | Reads the CSV exports, computes every dashboard and writes `dashboard_data.json`, `MTN_NG_Dashboard.html` and the client edition |
| `dashboard_template.html` | The dashboard's visual shell (HTML / CSS / JS); the engine injects the data into it |
| `chart.umd.min.js`, `xlsx.full.min.js`, `pptxgen.bundle.js` | Third-party libraries (Chart.js, SheetJS, PptxGenJS) inlined into the output so it works offline |
| `Run_Dashboards.bat` | Windows one-click refresh: runs the engine and opens the dashboard |
| `Send_Dashboard_Mail.bat` / `.ps1` | E-mails the client edition through Outlook (recipients come from `Mail_Recipients.txt`) |
| `Operation.csv`, `Service_ID_Mapping.csv`, `IN_Error_Mapping.csv`, `IVR_Lang_Profile_Report_Cat_Map.csv` | Small lookup tables the engine needs |

**No business data is stored here.** Source CSV/Excel exports (`Hist_Data_MTN_NG.csv`, `RBT_Base.csv`,
`Budget.csv`, …), the generated dashboards and the e-mail recipient list are excluded by `.gitignore`
(an allow-list) and must be placed next to the scripts on your own machine.

## Requirements

* Python 3.10+ with `pandas`, `numpy`, `openpyxl` (`pip install pandas numpy openpyxl`)
* Windows + Outlook desktop only for `Send_Dashboard_Mail`

## Run

1. Put the source CSV/Excel exports in this folder (file names as the engine expects them).
2. Double-click `Run_Dashboards.bat`, or run `python engine.py . <output-folder>`.
3. Open the generated `MTN_NG_Dashboard.html`.

To send the client edition by mail: copy `Mail_Recipients.example.txt` to `Mail_Recipients.txt`,
list the addresses, then run `Send_Dashboard_Mail.bat` (add `preview` to review in Outlook first).
