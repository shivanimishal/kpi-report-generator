# KPI Report Generator
 
## Business Problem
Weekly KPI summary reports for finance operations were compiled manually —
copy-pasting values from dashboards, applying RAG colours by hand, and
formatting the output before distribution. This script automates the
entire process: input a structured CSV, receive a publish-ready Excel report.
 
## Business Skills Demonstrated
- **Last-mile BI thinking:** Understanding that delivery format matters —
  a well-formatted, colour-coded Excel is often more actionable for
  senior stakeholders than a live dashboard
- **Process automation:** Replaces a 2-hour manual weekly process
  with a script that runs in under 5 seconds
- **Configurable governance:** RAG thresholds and direction logic are
  parameterised — the same script handles both 'higher is better'
  and 'lower is better' metrics without modification
 
## Technical Skills Demonstrated
- Python: pandas, openpyxl, argparse
- Excel automation: conditional formatting, cell merging, multi-sheet workbooks
- Modular design: RAG logic separated into reusable function
 
## How to Run
```
pip install pandas openpyxl
python kpi_generator.py --input kpi_data.csv --output KPI_Report.xlsx
```
 
## RAG Thresholds
| Colour | Higher is Better | Lower is Better |
|--------|-----------------|-----------------|
| Green | >= 95% of target | <= 105% of target |
| Amber | 85–94% of target | 106–115% of target |
| Red | < 85% of target | > 115% of target |
 
## Tools: Python · pandas · openpyxl
Author: Shivani Mishal
