import pandas as pd, numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter

raw = pd.read_csv("raw_data_entry.csv")
log = []
log.append(("Raw rows", len(raw)))
df = raw.copy()

d = df.duplicated().sum(); df = df.drop_duplicates(); log.append(("Exact duplicate rows removed", int(d)))

for c in ["Employee_Name","Department","City"]:
    df[c] = df[c].str.strip()
df["Employee_Name"] = df["Employee_Name"].str.title()
df["Department"] = df["Department"].str.title().replace({"Hr":"HR"})
log.append(("Text standardised (trim + proper case)", "Employee_Name, Department, City"))

df["Entry_Date"] = pd.to_datetime(df["Entry_Date"], format="mixed", dayfirst=False, errors="coerce")
fix = pd.to_datetime(raw.drop_duplicates()["Entry_Date"].str.match(r"^\d{2}-\d{2}-\d{4}$").map({True:1,False:0}))
df["Entry_Date"] = pd.to_datetime(raw.drop_duplicates().assign(_d=lambda x: pd.to_datetime(x["Entry_Date"], format="%d-%m-%Y", errors="coerce").fillna(pd.to_datetime(x["Entry_Date"], format="%Y/%m/%d", errors="coerce")))["_d"])
log.append(("Dates unified to one format", "DD-MM-YYYY and YYYY/MM/DD -> date"))

out_r = (df["Records_Entered"]>1000).sum(); out_h = (df["Hours_Worked"]>12).sum()
df.loc[df["Records_Entered"]>1000,"Records_Entered"] = np.nan
df.loc[df["Hours_Worked"]>12,"Hours_Worked"] = np.nan
log.append(("Outliers flagged (Records>1000)", int(out_r))); log.append(("Outliers flagged (Hours>12)", int(out_h)))

m = df.isna().sum()
df["Records_Entered"] = df["Records_Entered"].fillna(df.groupby("Department")["Records_Entered"].transform("median")).round().astype(int)
df["Hours_Worked"] = df["Hours_Worked"].fillna(df.groupby("Department")["Hours_Worked"].transform("median")).round(1)
df["City"] = df["City"].fillna("Unknown")
df["Phone"] = df["Phone"].fillna("Not Provided")
log.append(("Missing values filled", f"Records {int(m['Records_Entered'])}, Hours {int(m['Hours_Worked'])}, City {int(m['City'])}, Phone {int(m['Phone'])}"))
df = df.sort_values("Entry_ID").reset_index(drop=True)
df.to_csv("clean_data_entry.csv", index=False)
log.append(("Clean rows", len(df)))

F = "Arial"
hdr_fill = PatternFill("solid", fgColor="1F3A93"); hdr_font = Font(name=F,bold=True,color="FFFFFF")
thin = Side(style="thin", color="BBBBBB"); box = Border(left=thin,right=thin,top=thin,bottom=thin)
wb = Workbook()


ws = wb.active; ws.title = "Clean_Data"
cols = list(df.columns) + ["Accuracy_%","Records_per_Hour"]
ws.append(cols)
for r in df.itertuples(index=False): ws.append(list(r))
n = len(df)+1
for i in range(2,n+1):
    ws.cell(i,5).number_format = "dd-mmm-yyyy"
    ws.cell(i,10).value = f"=IFERROR((F{i}-G{i})/F{i},0)"; ws.cell(i,10).number_format="0.0%"
    ws.cell(i,11).value = f"=IFERROR(F{i}/H{i},0)"; ws.cell(i,11).number_format="0.0"
for c in range(1,12):
    h = ws.cell(1,c); h.fill=hdr_fill; h.font=hdr_font; h.alignment=Alignment(horizontal="center")
    ws.column_dimensions[get_column_letter(c)].width = 18
for row in ws.iter_rows(min_row=2,max_row=n):
    for c in row: c.font = Font(name=F,size=10)
ws.freeze_panes="A2"; ws.auto_filter.ref=f"A1:K{n}"
rng = lambda col: f"Clean_Data!${col}$2:${col}${n}"


s = wb.create_sheet("Summary")
s["A1"]="Data Entry Analysis - KPI Summary"; s["A1"].font=Font(name=F,bold=True,size=14,color="1F3A93")
kp = [("Total entries (rows)",f"=COUNTA({rng('A')})","#,##0"),
      ("Total records entered",f"=SUM({rng('F')})","#,##0"),
      ("Total errors found",f"=SUM({rng('G')})","#,##0"),
      ("Overall accuracy",f"=(B5-B6)/B5","0.0%"),
      ("Average records per entry",f"=AVERAGE({rng('F')})","0.0"),
      ("Median records per entry",f"=MEDIAN({rng('F')})","0.0"),
      ("Std deviation of records",f"=STDEV({rng('F')})","0.0"),
      ("Average hours worked",f"=AVERAGE({rng('H')})","0.00"),
      ("Min entry date",f"=MIN({rng('E')})","dd-mmm-yyyy"),
      ("Max entry date",f"=MAX({rng('E')})","dd-mmm-yyyy")]
s["A3"]="KPI"; s["B3"]="Value"
for i,(k,f,nf) in enumerate(kp, start=4):
    s.cell(i,1,k); s.cell(i,2,f).number_format=nf

s["A16"]="Department"; s["B16"]="Entries"; s["C16"]="Records"; s["D16"]="Errors"; s["E16"]="Accuracy %"; s["F16"]="Avg Hours"
depts = sorted(df["Department"].unique())
for i,d_ in enumerate(depts, start=17):
    s.cell(i,1,d_)
    s.cell(i,2,f"=COUNTIF({rng('C')},A{i})")
    s.cell(i,3,f"=SUMIF({rng('C')},A{i},{rng('F')})").number_format="#,##0"
    s.cell(i,4,f"=SUMIF({rng('C')},A{i},{rng('G')})").number_format="#,##0"
    s.cell(i,5,f"=IFERROR((C{i}-D{i})/C{i},0)").number_format="0.0%"
    s.cell(i,6,f"=AVERAGEIF({rng('C')},A{i},{rng('H')})").number_format="0.00"
last_d = 16+len(depts)

s["H16"]="City"; s["I16"]="Entries"; s["J16"]="Records"
cities = sorted(df["City"].unique())
for i,c_ in enumerate(cities, start=17):
    s.cell(i,8,c_); s.cell(i,9,f"=COUNTIF({rng('D')},H{i})"); s.cell(i,10,f"=SUMIF({rng('D')},H{i},{rng('F')})").number_format="#,##0"
last_c = 16+len(cities)
for cell in ["A3","B3","A16","B16","C16","D16","E16","F16","H16","I16","J16"]:
    s[cell].fill=hdr_fill; s[cell].font=hdr_font; s[cell].alignment=Alignment(horizontal="center")
for row in s.iter_rows(min_row=4,max_row=max(last_d,last_c)):
    for c in row:
        if c.font.color is None or c.font.color.rgb not in ("FFFFFFFF",): c.font=Font(name=F,size=10)
for col,w in zip("ABCDEFGHIJ",[32,16,14,12,14,12,4,16,12,14]): s.column_dimensions[col].width=w
ch = BarChart(); ch.type="col"; ch.title="Records Entered by Department"; ch.y_axis.title="Records"; ch.x_axis.title="Department"
ch.add_data(Reference(s,min_col=3,min_row=16,max_row=last_d),titles_from_data=True)
ch.set_categories(Reference(s,min_col=1,min_row=17,max_row=last_d))
ch.roundedCorners=False; ch.legend=None; ch.x_axis.delete=False; ch.y_axis.delete=False; ch.height=8; ch.width=15
s.add_chart(ch,"A26")
ch2 = BarChart(); ch2.type="bar"; ch2.title="Records Entered by City"; ch2.x_axis.title="City"; ch2.y_axis.title="Records"
ch2.add_data(Reference(s,min_col=10,min_row=16,max_row=last_c),titles_from_data=True)
ch2.set_categories(Reference(s,min_col=8,min_row=17,max_row=last_c))
ch2.roundedCorners=False; ch2.legend=None; ch2.x_axis.delete=False; ch2.y_axis.delete=False; ch2.height=8; ch2.width=15
s.add_chart(ch2,"H26")

l = wb.create_sheet("Cleaning_Log"); l.append(["Step / Issue","Result"])
for k,v in log: l.append([k,str(v)])
for c in (l["A1"],l["B1"]): c.fill=hdr_fill; c.font=hdr_font
l.column_dimensions["A"].width=45; l.column_dimensions["B"].width=60
for row in l.iter_rows(min_row=2):
    for c in row: c.font=Font(name=F,size=10)
wb.move_sheet("Summary", offset=-1)
wb.save("Week1_Data_Entry_Analysis.xlsx")
print(*log, sep="\n")
