# Week 1 - Data Entry Analysis (Excel / Google Sheets)

**Deliverable:** 
`Week1_Data_Entry_Analysis.xlsx` 
(3 sheets: Summary with KPIs/charts, Clean_Data with formula columns, Cleaning_Log).
Data cleaning steps: duplicate removal (30),
trim + proper-case text, unified date formats,
outlier flagging (records>1000, hours>12), 
median imputation by department, placeholders for missing city/phone.

Excel features used: SUM, COUNTIF(S), SUMIF, AVERAGEIF, MEDIAN, STDEV, MIN/MAX, IFERROR, number/date formats, filters, freeze panes, bar charts.
- `raw_data_entry.csv` (messy input, 530 rows) -> `clean_data_entry.csv` (500 rows)
- Google Sheets: File -> Import -> upload the .xlsx (formulas and charts carry over).
- Rebuild: `python generate_raw_data.py && python clean_and_analyze.py`
