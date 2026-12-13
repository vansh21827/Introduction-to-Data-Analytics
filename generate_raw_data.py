import numpy as np, pandas as pd
rng = np.random.default_rng(42)
n = 500
first = ["Aarav","Vansh","Aditya","Ananya","Diya","Piyush","Kavya","Rohan","Priya","Sneha","Arjun","Neha","Rahul","Pooja","Karan","Meera","Siddharth","Tanvi","Vikram","Riya"]
last = ["Sharma","Verma","Singh","Gupta","Kumar","Patel","Yadav","Mishra","Jha","Das"]
cities = ["Haridwar","Muzaffarpur","Delhi","Lucknow","Roorkee","Dehradun","Kolkata","Mumbai"]
depts = ["Sales","Marketing","Finance","HR","Operations","Support"]
rows=[]
for i in range(n):
    name = f"{rng.choice(first)} {rng.choice(last)}"
    rows.append({
     "Entry_ID": 1000+i,
     "Employee_Name": name,
     "Department": rng.choice(depts),
     "City": rng.choice(cities),
     "Entry_Date": (pd.Timestamp("2026-01-01")+pd.Timedelta(days=int(rng.integers(0,180)))).strftime("%d-%m-%Y"),
     "Records_Entered": int(rng.integers(80,400)),
     "Errors_Found": int(rng.integers(0,25)),
     "Hours_Worked": round(float(rng.uniform(4,9)),1),
     "Phone": "9" + "".join(map(str, rng.integers(0,10,9))),
    })
df = pd.DataFrame(rows)

idx = lambda k: rng.choice(df.index, k, replace=False)
ix=idx(25); df.loc[ix,"Employee_Name"] = df.loc[ix,"Employee_Name"].str.upper()
for i in idx(30): df.loc[i,"Employee_Name"] = "  "+df.loc[i,"Employee_Name"].lower()+" "
for i in idx(20): df.loc[i,"Department"] = df.loc[i,"Department"].lower()
for i in idx(15): df.loc[i,"City"] = df.loc[i,"City"]+" "
df.loc[idx(22),"Records_Entered"] = np.nan
df.loc[idx(18),"Hours_Worked"] = np.nan
df.loc[idx(12),"City"] = np.nan
df.loc[idx(10),"Phone"] = np.nan
df.loc[idx(6),"Records_Entered"] = 9999        
df.loc[idx(5),"Hours_Worked"] = 24.0           
for i in idx(15): df.loc[i,"Entry_Date"] = pd.to_datetime(df.loc[i,"Entry_Date"],dayfirst=True).strftime("%Y/%m/%d")
dups = df.sample(30, random_state=1); df = pd.concat([df,dups],ignore_index=True).sample(frac=1,random_state=3).reset_index(drop=True)
df.to_csv("raw_data_entry.csv", index=False)
print(df.shape)
