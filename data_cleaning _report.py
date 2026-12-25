# Workora Data Analytics – Task 1
## Data Cleaning & Structural Validation
import os, re, json, math, textwrap
import pandas as pd, numpy as np
from datetime import datetime
from docx import Document
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4, landscape
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm

BASE=os.path.dirname(os.path.abspath(__file__))
RAW=os.path.join(BASE,'zephyrlink_customers_raw.csv')
OUT=BASE
os.makedirs(OUT,exist_ok=True)
raw=pd.read_csv(RAW,dtype=str,keep_default_na=False)
df=raw.copy()
original_rows=len(df)
# Rename columns exactly as the data dictionary specifies.
new_names={'Customer ID':'CustomerID','signup_date':'SignupDate','City ':'City','STATE':'State','gender':'Gender','Age Band':'AgeBand','plan':'Plan','Contract Type':'ContractType','payment_method':'PaymentMethod','Paperless Billing':'PaperlessBilling','Monthly Charges':'MonthlyChargeINR','TotalCharges':'TotalChargesINR','tenure (months)':'TenureMonths','Support Tickets (90d)':'SupportTickets90d','Avg Monthly Data GB':'AvgMonthlyDataGB','Streaming Add-on':'StreamingAddOn','Churn':'Churned','Churn Date':'ChurnDate'}
df=df.rename(columns=new_names)
for c in df.columns: df[c]=df[c].astype(str).str.strip().replace({'NA':''})
# Counts/audit
problems=[]
def add(problem, cols, method, reason, count):
    if count:
        problems.append({'Problem':problem,'Column(s)':cols,'Rows affected':int(count),'Action taken':method,'Reason':reason})
# Remove exact duplicates first.
exact_dups=int(df.duplicated().sum())
df=df.drop_duplicates(keep='first').copy()
add('Exact duplicate rows','All columns','Removed the extra copy; retained first occurrence','An identical row would count the same account twice.',exact_dups)
# Parse dates in known day-first formats.
formats=['%Y-%m-%d','%d/%m/%Y','%b %d, %Y','%d-%m-%Y']
def parse_date(v):
    s=str(v).strip()
    if not s: return pd.NaT
    for fmt in formats:
        try: return pd.Timestamp(datetime.strptime(s,fmt))
        except ValueError: pass
    return pd.NaT
for c in ['SignupDate','ChurnDate']:
    df[c+'_raw']=df[c]
    df[c]=df[c].apply(parse_date)
# Standardize categorical fields.
def norm(s): return str(s).strip().lower()
contract_map={'month-to-month':'Month-to-month','month to month':'Month-to-month','monthly':'Month-to-month','one year':'One year','1 year':'One year','two year':'Two year','2 yr':'Two year'}
df['ContractType']=df['ContractType'].map(lambda x:contract_map.get(norm(x),x))
city_map={'bangalore':'Bengaluru','calcutta':'Kolkata','gurgaon':'Gurugram'}
df['City']=df['City'].map(lambda x:city_map.get(norm(x),str(x).strip().title()))
# Preserve official capitalization for compound names via title; city exceptions above.
state_map={'MH':'Maharashtra','KA':'Karnataka','GJ':'Gujarat','UP':'Uttar Pradesh','TN':'Tamil Nadu','DL':'Delhi','WB':'West Bengal','TS':'Telangana','KL':'Kerala','HR':'Haryana','RJ':'Rajasthan','MP':'Madhya Pradesh','AP':'Andhra Pradesh','PB':'Punjab','BR':'Bihar','OR':'Odisha','CG':'Chhattisgarh','JH':'Jharkhand','UK':'Uttarakhand','AS':'Assam','GA':'Goa'}
df['State']=df['State'].map(lambda x:state_map.get(str(x).upper(),str(x).strip().title()))
pay_map={'upi autopay':'UPI AutoPay','credit card':'Credit card','net banking':'Net banking','netbanking':'Net banking','cash':'Cash at store','cash at store':'Cash at store'}
df['PaymentMethod']=df['PaymentMethod'].map(lambda x:pay_map.get(norm(x),x))
df['Gender']=df['Gender'].map(lambda x:{'f':'Female','m':'Male'}.get(norm(x), {'female':'Female','male':'Male'}.get(norm(x),'')))
yn={'yes':'Yes','y':'Yes','1':'Yes','no':'No','n':'No','0':'No'}
for c in ['PaperlessBilling','StreamingAddOn','Churned']:
    df[c]=df[c].map(lambda x:yn.get(norm(x),''))
# Numeric conversion.
def rupees(s):
    x=s.astype(str).str.replace('Rs.','',regex=False).str.replace('INR','',regex=False).str.replace(',','',regex=False).str.strip()
    return pd.to_numeric(x.replace({'':'','NA':''}),errors='coerce')
for c in ['MonthlyChargeINR','TotalChargesINR','TenureMonths','SupportTickets90d','AvgMonthlyDataGB']:
    df[c+'_raw']=df[c]
df['MonthlyChargeINR']=rupees(df['MonthlyChargeINR'])
df['TotalChargesINR']=rupees(df['TotalChargesINR'])
for c in ['TenureMonths','SupportTickets90d','AvgMonthlyDataGB']:
    df[c]=pd.to_numeric(df[c].replace({'':''}),errors='coerce')
# Resolve repeated CustomerIDs using date-derived tenure as strongest evidence.
END=pd.Timestamp('2026-11-30')
start=df['SignupDate']; last=df['ChurnDate'].fillna(END)
months=((last.dt.year-start.dt.year)*12+(last.dt.month-start.dt.month)-(last.dt.day<start.dt.day).astype('Int64'))
# nullable Int64 may have NA; float conversion
months=pd.to_numeric(months,errors='coerce')
df['_date_tenure']=months
repeat_extra=0; repeated_ids=0; repeated_decisions=[]
keep_indices=[]
for cid,g in df.groupby('CustomerID',sort=False):
    if len(g)>1:
        repeated_ids+=1
        # prioritize date-tenure match, then known/valid charge, then original order.
        scores=[]
        for ix,r in g.iterrows():
            t=r['TenureMonths']; calc=r['_date_tenure']
            tenure_match=bool(pd.notna(t) and pd.notna(calc) and int(t)==int(calc))
            plan_price={'Basic 40':499,'Standard 100':699,'Standard 150 + OTT':899,'Premium 300':1099,'Premium 500 + OTT':1399,'Ultra 1 Gbps':1999}.get(r['Plan'])
            charge=r['MonthlyChargeINR']
            # A charge fitting the plan's price/discount/add-on rules is supporting evidence.
            add_on=149 if r['StreamingAddOn']=='Yes' and 'OTT' not in r['Plan'] else 0
            allowed=[]
            if plan_price:
                allowed=[plan_price+add_on]
                if r['ContractType'] in ['One year','Two year']: allowed += [plan_price-50+add_on,plan_price-100+add_on]
            charge_match=bool(pd.notna(charge) and any(abs(charge-v)<0.01 for v in allowed))
            scores.append((int(tenure_match),int(charge_match),-list(g.index).index(ix),ix,tenure_match,charge_match))
        chosen=max(scores)[3]
        details='; '.join([f"row {ix}: tenure_matches_dates={tm}, charge_matches_plan={cm}" for _,_,_,ix,tm,cm in scores])
        repeated_decisions.append((cid,chosen,details))
        keep_indices.append(chosen)
    else: keep_indices.append(g.index[0])
# Keep one row per ID; when evidence tied, earliest row retained.
pre_unique=len(df)
df=df.loc[keep_indices].sort_index().copy()
repeat_extra=pre_unique-len(df)
add('Repeated CustomerID with conflicting values','CustomerID and differing fields','Kept the record best supported by date-derived tenure; then plan-price consistency; ties kept first row','One row per account; date arithmetic and plan price provide evidence.',repeat_extra)
# Correct tenure from dates only when outside allowed range or placeholder/impossible.
start=df['SignupDate']; last=df['ChurnDate'].fillna(END)
calc=((last.dt.year-start.dt.year)*12+(last.dt.month-start.dt.month)-(last.dt.day<start.dt.day).astype('Int64'))
calc=pd.to_numeric(calc,errors='coerce')
old_tenure=df['TenureMonths'].copy()
bad_tenure=~df['TenureMonths'].between(0,47)
fix_tenure=bad_tenure & calc.notna() & calc.between(0,47)
df.loc[fix_tenure,'TenureMonths']=calc[fix_tenure]
df['TenureMonths']=df['TenureMonths'].round().astype('Int64')
df['TenureFilled']=np.where(fix_tenure,'Yes','No')
add('Impossible tenure (outside 0–47 or placeholder)','TenureMonths','Recomputed whole months from SignupDate to ChurnDate, or 2026-11-30 for current customers; flagged','The date rule defines tenure in the data dictionary.',int(fix_tenure.sum()))
# Impossible date order: flag and blank churn date; avoid silently retaining bad date.
bad_order=df['ChurnDate'].notna() & df['SignupDate'].notna() & (df['ChurnDate']<df['SignupDate'])
df['ChurnDateInvalid']=np.where(bad_order,'Yes','No')
df.loc[bad_order,'ChurnDate']=pd.NaT
add('Churn date before signup date','ChurnDate','Set invalid date to blank and flagged','A customer cannot leave before signing up.',int(bad_order.sum()))
# Reconcile monthly charge: exactly 100x values corrected, others kept/flagged.
PRICE={'Basic 40':499,'Standard 100':699,'Standard 150 + OTT':899,'Premium 300':1099,'Premium 500 + OTT':1399,'Ultra 1 Gbps':1999}
possible_100=[]
for i,r in df.iterrows():
    base=PRICE.get(r['Plan'])
    if pd.notna(r['MonthlyChargeINR']) and base:
        extra=149 if r['StreamingAddOn']=='Yes' and 'OTT' not in r['Plan'] else 0
        vals={base+extra}
        if r['ContractType'] in ['One year','Two year']: vals|={base-50+extra,base-100+extra}
        if any(abs(r['MonthlyChargeINR']/100-v)<0.01 for v in vals): possible_100.append(i)
df.loc[possible_100,'MonthlyChargeINR']=df.loc[possible_100,'MonthlyChargeINR']/100
add('Monthly charge recorded 100 times too high','MonthlyChargeINR','Divided exact 100× values by 100','Corrected amount matches a valid price/discount/add-on combination.',len(possible_100))
# Missing total charges for new customers -> 0; keep other missing totals blank.
total_new=df['TenureMonths'].eq(0) & df['TotalChargesINR'].isna()
df.loc[total_new,'TotalChargesINR']=0
# Monthly missing fill based on total / tenure and price table, lowest allowable charge >= estimated average.
def charge_from_total(r):
    base=PRICE.get(r['Plan'])
    if base is None or pd.isna(r['TotalChargesINR']) or pd.isna(r['TenureMonths']) or r['TenureMonths']<=0: return np.nan
    extra=149 if r['StreamingAddOn']=='Yes' and 'OTT' not in r['Plan'] else 0
    offs=[0] if r['ContractType']=='Month-to-month' else [0,50,100]
    options=sorted(base-off+extra for off in offs)
    estimate=r['TotalChargesINR']/r['TenureMonths']
    return next((p for p in options if p>=estimate-0.5),options[-1])
monthly_missing=df['MonthlyChargeINR'].isna()
# Test the reconstruction on records with known charges, report accuracy as a QA measure.
known=df['MonthlyChargeINR'].notna() & df['TotalChargesINR'].notna() & df['TenureMonths'].gt(0)
reconstructed=df.loc[known].apply(charge_from_total,axis=1)
charge_test_accuracy=float((reconstructed.round(2)==df.loc[known,'MonthlyChargeINR'].round(2)).mean()) if known.any() else float('nan')
fill_monthly=monthly_missing & df['TotalChargesINR'].notna() & df['TenureMonths'].gt(0)
df.loc[fill_monthly,'MonthlyChargeINR']=df.loc[fill_monthly].apply(charge_from_total,axis=1)
# If tenure zero, no total to infer from: only fill month-to-month if price is certain; otherwise blank.
zero_tenure_missing=monthly_missing & df['TenureMonths'].eq(0)
for i in df.index[zero_tenure_missing]:
    r=df.loc[i]; base=PRICE.get(r['Plan'])
    if base and r['ContractType']=='Month-to-month':
        extra=149 if r['StreamingAddOn']=='Yes' and 'OTT' not in r['Plan'] else 0
        df.at[i,'MonthlyChargeINR']=base+extra
fill_monthly_count=int(df.loc[fill_monthly,'MonthlyChargeINR'].notna().sum()+sum(pd.notna(df.at[i,'MonthlyChargeINR']) for i in df.index[zero_tenure_missing]))
df['MonthlyChargeFilled']=np.where(monthly_missing & df['MonthlyChargeINR'].notna(),'Yes','No')
df['TotalChargesZeroTenure']=np.where(total_new,'Yes','No')
add('Missing MonthlyChargeINR','MonthlyChargeINR','Imputed from TotalChargesINR / TenureMonths using the plan price, contract discount and add-on rules; zero-tenure month-to-month cases filled from price list; flagged','The data dictionary defines the available price combinations. Remaining uncertain cases stay blank.',fill_monthly_count)
add('Missing TotalChargesINR','TotalChargesINR','Set to 0 for tenure 0; retained blanks for other cases','New customers have not yet been billed; no defensible total estimate is required for other missing totals.',int(total_new.sum()))
# Avg data above max impossible -> blank + flag.
bad_data=df['AvgMonthlyDataGB'].gt(1400)
df['AvgMonthlyDataGBInvalid']=np.where(bad_data,'Yes','No')
df.loc[bad_data,'AvgMonthlyDataGB']=np.nan
add('AvgMonthlyDataGB above 1,400','AvgMonthlyDataGB','Set impossible values to blank and flagged','The data dictionary sets the believable upper bound at 1,400 GB.',int(bad_data.sum()))
# Range flags for other numeric fields, do not fabricate missing facts.
for c,lo,hi in [('SupportTickets90d',0,10),('MonthlyChargeINR',399,2148),('TenureMonths',0,47)]:
    invalid=df[c].notna() & ~df[c].between(lo,hi)
    flag=c+'Invalid'; df[flag]=np.where(invalid,'Yes','No')
    if invalid.any():
        df.loc[invalid,c]=np.nan
        add(f'{c} outside {lo}–{hi}',c,'Set out-of-range values to blank and flagged','Value falls outside the data dictionary range.',int(invalid.sum()))
# Churn-date / churn mismatch: preserve the two explicitly documented uncertain Yes-without-date records and flag.
churn_mismatch=(df['Churned'].eq('Yes') & df['ChurnDate'].isna()) | (df['Churned'].eq('No') & df['ChurnDate'].notna())
df['ChurnStatusException']=np.where(churn_mismatch,'Yes','No')
# Guide specifically permits the two Yes/no-date cases either way; retain source status, flag and document.
add('Churn status/date mismatch','Churned, ChurnDate','Retained source Churned value and flagged the mismatch for review','The guide identifies two Yes/no-date records and explicitly permits retaining either status if flagged.',int(churn_mismatch.sum()))
# Make sure dates serialized ISO; preserve blank dates.
for c in ['SignupDate','ChurnDate']:
    df[c]=df[c].dt.strftime('%Y-%m-%d').fillna('')
# numeric columns normalized, integer fields clean whole numbers.
for c in ['MonthlyChargeINR','TotalChargesINR','AvgMonthlyDataGB']:
    df[c]=df[c].round(2)
for c in ['TenureMonths','SupportTickets90d']:
    df[c]=df[c].apply(lambda x:'' if pd.isna(x) else str(int(x)))
for c in ['MonthlyChargeINR','TotalChargesINR','AvgMonthlyDataGB']:
    df[c]=df[c].apply(lambda x:'' if pd.isna(x) else (str(int(x)) if float(x).is_integer() else f'{float(x):.2f}'))
# Keep data quality flags as explicit columns, and ensure IDs unique.
# Remove helper raw columns and internal calculation field.
df=df.drop(columns=['SignupDate_raw','ChurnDate_raw','MonthlyChargeINR_raw','TotalChargesINR_raw','TenureMonths_raw','SupportTickets90d_raw','AvgMonthlyDataGB_raw','_date_tenure'],errors='ignore')
clean_path=os.path.join(OUT,'zephyrlink_customers_clean.csv')
df.to_csv(clean_path,index=False)
# QA summary
check=pd.read_csv(clean_path,dtype=str,keep_default_na=False)
qa=[]
qa.append(('Rows in raw file',f'{original_rows:,}'))
qa.append(('Exact duplicate rows removed',str(exact_dups)))
qa.append(('Repeated CustomerIDs resolved',str(repeat_extra)))
qa.append(('Rows in clean file',f'{len(check):,}'))
qa.append(('CustomerID unique',str(check['CustomerID'].is_unique)))
qa.append(('SignupDate parse failures',str(pd.to_datetime(check['SignupDate'],errors='coerce').isna().sum())))
qa.append(('ChurnDate before SignupDate',str(((pd.to_datetime(check['ChurnDate'],errors='coerce')<pd.to_datetime(check['SignupDate'],errors='coerce')) & check['ChurnDate'].ne('')).sum())))
qa.append(('MonthlyChargeINR outside 399–2,148',str((pd.to_numeric(check['MonthlyChargeINR'],errors='coerce').dropna().between(399,2148)==False).sum())))
qa.append(('TenureMonths outside 0–47',str((pd.to_numeric(check['TenureMonths'],errors='coerce').dropna().between(0,47)==False).sum())))
qa.append(('AvgMonthlyDataGB above 1,400',str((pd.to_numeric(check['AvgMonthlyDataGB'],errors='coerce')>1400).sum())))
qa.append(('Charge reconstruction agreement on known records',f'{charge_test_accuracy:.1%}'))
qa.append(('Churn status/date exceptions flagged',str(int(churn_mismatch.sum()))))
# Insights using clean data
ins=[]
for col in ['City','Plan','PaymentMethod','ContractType','Churned']:
    pass
n=len(check)
def top_share(col):
    s=check[col].replace('',np.nan).dropna(); vc=s.value_counts();
    return vc.index[0],int(vc.iloc[0]),float(vc.iloc[0]/len(s)) if len(s) else 0
for col,label in [('Plan','Most common plan'),('PaymentMethod','Most common payment method'),('City','Largest customer city')]:
    v,cnt,share=top_share(col); ins.append(f'{label}: {v} accounts for {cnt:,} records ({share:.1%} of nonblank {col} values).')
# churn rate among explicit Yes/No
ch=check['Churned'].value_counts(); valid=int(ch.get('Yes',0)+ch.get('No',0)); rate=int(ch.get('Yes',0))/valid if valid else 0
ins.append(f'Churn: {int(ch.get("Yes",0)):,} of {valid:,} customers with a Yes/No status are marked Yes ({rate:.1%}).')
# Part B counts from post-dedup, pre-imputation-ish data capture from df after clean; use raw-derived after dedup counts.
missing_rows=[]
for col in ['Gender','AgeBand','MonthlyChargeINR','TotalChargesINR','SupportTickets90d','ChurnDate']:
    cnt=int((df[col].astype(str).str.strip()=='').sum()) if col in df else 0
    if col=='ChurnDate': expected='Yes: expected for Churned=No; mismatch exceptions flagged'
    elif col=='TotalChargesINR': expected='Yes for TenureMonths=0; other blanks retained'
    elif col in ['Gender','AgeBand','SupportTickets90d']: expected='Unknown; retained blank'
    elif col=='MonthlyChargeINR': expected='Not expected; imputed when evidence supported, otherwise retained blank'
    missing_rows.append((col,cnt,expected))
# Log PDF
styles=getSampleStyleSheet(); styles.add(ParagraphStyle(name='Small',parent=styles['BodyText'],fontSize=7.2,leading=9)); styles.add(ParagraphStyle(name='Tiny',parent=styles['BodyText'],fontSize=6.5,leading=8));
pdf=os.path.join(OUT,'Workora_Task_1_Cleaning_Log.pdf')
doc=SimpleDocTemplate(pdf,pagesize=landscape(A4),rightMargin=12*mm,leftMargin=12*mm,topMargin=12*mm,bottomMargin=12*mm)
story=[Paragraph('Workora Data Analytics – Task 1',styles['Title']),Paragraph('Data Cleaning & Structural Validation | Zephyrlink Fibre customer data',styles['Heading2']),Paragraph('Prepared by: N. Harish',styles['BodyText']),Spacer(1,5)]
story += [Paragraph('Scope and method',styles['Heading2']),Paragraph('The raw CSV was read with all columns as text and left unchanged. Cleaning was performed with a reproducible Python script. Exact duplicate rows were removed first; repeated CustomerIDs were resolved using date-derived tenure and plan-price consistency, with earliest row retained when evidence tied. Standardisation and corrections follow the supplied Workora cleaning guide and data dictionary.',styles['BodyText']),Spacer(1,6)]
story.append(Paragraph('Part A – Problems found and decisions',styles['Heading2']))
data=[[Paragraph(x,styles['Tiny']) for x in ['Problem','Column(s)','Rows affected','Action taken','Reason']]]
for p in problems:
    data.append([Paragraph(str(p[k]),styles['Tiny']) for k in ['Problem','Column(s)','Rows affected','Action taken','Reason']])
t=Table(data,colWidths=[42*mm,35*mm,20*mm,82*mm,82*mm],repeatRows=1)
t.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),colors.HexColor('#24476B')),('TEXTCOLOR',(0,0),(-1,0),colors.white),('GRID',(0,0),(-1,-1),0.35,colors.grey),('VALIGN',(0,0),(-1,-1),'TOP'),('ROWBACKGROUNDS',(0,1),(-1,-1),[colors.white,colors.HexColor('#F2F5F8')]),('LEFTPADDING',(0,0),(-1,-1),4),('RIGHTPADDING',(0,0),(-1,-1),4),('TOPPADDING',(0,0),(-1,-1),4),('BOTTOMPADDING',(0,0),(-1,-1),4)])); story.append(t)
story += [Spacer(1,8),Paragraph('Part B – Missing values',styles['Heading2'])]
data=[[Paragraph(x,styles['Tiny']) for x in ['Column','Blank count in clean file','Treatment / explanation']]]
for c,nm,exp in missing_rows: data.append([Paragraph(c,styles['Tiny']),Paragraph(str(nm),styles['Tiny']),Paragraph(exp,styles['Tiny'])])
t=Table(data,colWidths=[55*mm,35*mm,171*mm],repeatRows=1); t.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),colors.HexColor('#24476B')),('TEXTCOLOR',(0,0),(-1,0),colors.white),('GRID',(0,0),(-1,-1),0.35,colors.grey),('VALIGN',(0,0),(-1,-1),'TOP'),('ROWBACKGROUNDS',(0,1),(-1,-1),[colors.white,colors.HexColor('#F2F5F8')]) ])); story.append(t)
story += [Spacer(1,8),Paragraph('Part C – Standardisation',styles['Heading2'])]
std=[['Item','Before (examples)','After / method'],['Column names','Mixed case, spaces and punctuation','Renamed all 18 columns to the exact clean names in the data dictionary.'],['Dates','YYYY-MM-DD, DD/MM/YYYY, Mon DD, YYYY, DD-MM-YYYY','Parsed day-first where applicable; exported as YYYY-MM-DD.'],['City','Bangalore, Calcutta, Gurgaon; mixed case','Bengaluru, Kolkata, Gurugram; trimmed and title-cased.'],['State','MH, KA, GJ, TN, etc.','Mapped known state/UT abbreviations to full names.'],['ContractType','month to month, Monthly, 1 Year, 2 yr','Month-to-month, One year, Two year.'],['PaymentMethod','UPI autopay, credit card, Netbanking, cash','UPI AutoPay, Credit card, Net banking, Cash at store.'],['Gender / Yes-No','F/M and Y/N/1/0','Female/Male and Yes/No.'],['Money','Rs., INR and decimal strings','Plain numeric rupee values.']]
t=Table([[Paragraph(str(x),styles['Tiny']) for x in row] for row in std],colWidths=[38*mm,83*mm,140*mm],repeatRows=1); t.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),colors.HexColor('#24476B')),('TEXTCOLOR',(0,0),(-1,0),colors.white),('GRID',(0,0),(-1,-1),0.35,colors.grey),('VALIGN',(0,0),(-1,-1),'TOP'),('ROWBACKGROUNDS',(0,1),(-1,-1),[colors.white,colors.HexColor('#F2F5F8')]) ])); story.append(t)
story += [Spacer(1,8),Paragraph('Part D – Row count',styles['Heading2'])]
data=[['Count','Result'],['Rows in raw file',str(original_rows)],['Exact duplicate rows removed',str(exact_dups)],['Repeated CustomerID extra rows resolved',str(repeat_extra)],['Rows in clean file',str(len(check))]]
t=Table(data,colWidths=[100*mm,45*mm]); t.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),colors.HexColor('#24476B')),('TEXTCOLOR',(0,0),(-1,0),colors.white),('GRID',(0,0),(-1,-1),0.4,colors.grey),('ROWBACKGROUNDS',(0,1),(-1,-1),[colors.white,colors.HexColor('#F2F5F8')]) ])); story.append(t)
story += [Spacer(1,8),Paragraph('Part E – Final validation',styles['Heading2'])]
data=[['Check','Result']]+[[a,b] for a,b in qa]
t=Table([[Paragraph(str(x),styles['Tiny']) for x in row] for row in data],colWidths=[110*mm,175*mm],repeatRows=1); t.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),colors.HexColor('#24476B')),('TEXTCOLOR',(0,0),(-1,0),colors.white),('GRID',(0,0),(-1,-1),0.35,colors.grey),('VALIGN',(0,0),(-1,-1),'TOP'),('ROWBACKGROUNDS',(0,1),(-1,-1),[colors.white,colors.HexColor('#F2F5F8')]) ])); story.append(t)
story += [Spacer(1,8),Paragraph('Part F – Business findings',styles['Heading2'])]
for x in ins: story.append(Paragraph('• '+x,styles['BodyText']))
story += [Spacer(1,8),Paragraph('Important limitations and review notes',styles['Heading2']),Paragraph('The source guide explicitly allows the two Churned=Yes records without a ChurnDate to be retained either way if flagged. These have been retained as supplied and marked ChurnStatusException=Yes. Missing Gender, AgeBand and SupportTickets90d values were not guessed. Missing TotalChargesINR for non-zero tenure remains blank where no reliable source value exists. Imputed and corrected values are identified by flag columns in the clean CSV. Zephyrlink is fictional practice data; findings are descriptive only.',styles['Small'])]
doc.build(story)
# Generate reproducible Python script (copy this builder logic as runnable script) by copying current file itself.
import shutil
# This script is already the reproducible deliverable; no self-copy is needed.
# Create notebook wrapper that runs the same script from folder containing raw file.
nb={'cells':[{'cell_type':'markdown','metadata':{},'source':['# Workora Data Analytics – Task 1\n','## Data Cleaning & Structural Validation\n','This notebook runs the reproducible cleaning pipeline. Keep the raw CSV in the same folder.\n']},{'cell_type':'code','execution_count':None,'metadata':{},'outputs':[],'source':['# Install dependencies if needed: pandas, numpy, reportlab, python-docx\n','import subprocess, sys\n','subprocess.check_call([sys.executable, "-m", "pip", "install", "pandas", "numpy", "reportlab", "python-docx"])\n']},{'cell_type':'code','execution_count':None,'metadata':{},'outputs':[],'source':['# Run the cleaning pipeline. Update BASE and OUT paths if your folder locations differ.\n','%run workora_task1_cleaning.py\n']}], 'metadata':{'kernelspec':{'display_name':'Python 3','language':'python','name':'python3'}},'nbformat':4,'nbformat_minor':5}
with open(os.path.join(OUT,'Workora_Task_1_Cleaning.ipynb'),'w') as f: json.dump(nb,f,indent=2)
print('OUTPUT',OUT)
print('CLEAN_ROWS',len(check),'COLS',len(check.columns),'DUP_IDS',check['CustomerID'].duplicated().sum())
print('PROBLEMS',problems)
print('QA',qa)
print('INSIGHTS',ins)
