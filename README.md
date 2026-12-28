# 📋 Data Entry Analysis

> **Week 1** · Data Analytics Internship · Next Gen Software Hub Pvt. Ltd.

Cleaning messy data entry records with Python and summarising them in an Excel workbook.

## 🎯 Objective
Turn inconsistent entry records into clean data and measure output and accuracy by department and city.

## 🛠️ Tools
Python (pandas, NumPy, openpyxl), Excel

## 🗂️ Dataset
- **Source:** synthetic sample data (`src/generate_raw_data.py`)
- **Size:** 530 raw rows, 500 clean rows, 9 columns
- **Key columns:** Employee_Name, Department, City, Entry_Date, Records_Entered, Errors_Found, Hours_Worked

## ⚙️ Approach
1. Removed 30 exact duplicates
2. Trimmed spaces and standardised letter case
3. Unified two date formats
4. Treated impossible values (Records > 1000, Hours > 12) as missing
5. Filled numeric gaps with department medians
6. Built a workbook with KPI formulas, summaries, charts and a cleaning log

## 📸 Screenshots
<img width="1636" height="880" alt="Screenshot 2026-12-13 164917" src="https://github.com/user-attachments/assets/9213e242-2997-4f2a-ad2a-4f1deb6326ac" />
<img width="1637" height="878" alt="Screenshot 2026-12-13 164938" src="https://github.com/user-attachments/assets/cce594d6-7918-4677-b070-1ba5b16b79a5" />
<img width="1856" height="646" alt="Screenshot 2026-12-13 164625" src="https://github.com/user-attachments/assets/0ade1e37-88d0-4776-b8e7-33a8e170733b" />
<img width="1327" height="616" alt="Screenshot 2026-12-13 164547" src="https://github.com/user-attachments/assets/65c768b4-0ea9-4331-85df-2420cd7b647f" />


## 💡 Key Insights
- 119,260 records entered with 6,239 errors: **94.8% accuracy**
- Marketing entered the most records (23,489) and Sales the fewest (17,203)
- Operations had the highest accuracy (95.3%)
- Roorkee had the lowest city accuracy (93.8%), a good place to start quality checks

## ▶️ How to Run
Run all commands from the repository root.

```bash
pip install -r requirements.txt
python src/clean_and_analyze.py   # rebuilds clean data and workbook
# Or just open output/Week1_Data_Entry_Analysis.xlsx
```

## 📁 Project Structure
```text
Introduction-to-Data-Analytics/
├── data/          raw and cleaned CSVs
├── src/           generator and cleaning scripts
├── output/        Excel workbook
├── screenshots/
├── requirements.txt
└── README.md
```

## 👤 Author
**Vansh Bansal**, B.Tech CSE, Haridwar University
