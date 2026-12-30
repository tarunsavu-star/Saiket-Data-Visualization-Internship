import pandas as pd, numpy as np, os
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import ColorScaleRule, CellIsRule
from openpyxl.chart import BarChart, Reference
from openpyxl.utils import get_column_letter

BASE=os.path.expanduser('~/workspace/saiket')
OUT=os.path.join(BASE,'Tarunkumar_Savu_Saiket_Data_Visualization')
os.makedirs(os.path.join(OUT,'charts'),exist_ok=True)
df=pd.read_csv(os.path.join(BASE,'Telco_Customer_Churn_Dataset.csv'))
df['TotalCharges']=pd.to_numeric(df['TotalCharges'],errors='coerce')
# stats
churn=df['Churn'].value_counts()
gender=pd.crosstab(df['gender'],df['Churn'],margins=True)
gender_rate=(pd.crosstab(df['gender'],df['Churn'],normalize='index')*100).round(2)
bins=list(range(0,121,10))
hist,_=np.histogram(df['MonthlyCharges'],bins=bins)
# heatmap churn rate tenure band x monthly band
df['TenureBand']=pd.cut(df['tenure'],[-1,6,12,24,48,72],labels=['0-6','7-12','13-24','25-48','49-72'])
df['ChargeBand']=pd.cut(df['MonthlyCharges'],[0,35,55,75,95,120],labels=['0-35','36-55','56-75','76-95','96-120'])
heat=df.assign(is_churn=(df['Churn']=='Yes')).pivot_table(index='TenureBand',columns='ChargeBand',values='is_churn',aggfunc='mean',observed=True)*100
heat=heat.round(1)
counts=df.pivot_table(index='TenureBand',columns='ChargeBand',values='customerID',aggfunc='count',observed=True)

# charts images
plt.rcParams['font.family']='DejaVu Sans'
colors={'No':'#2E86AB','Yes':'#E4572E'}
fig,ax=plt.subplots(figsize=(7,4.5))
vals=[churn.get('No',0),churn.get('Yes',0)]
bars=ax.bar(['Non-churned (No)','Churned (Yes)'],vals,color=[colors['No'],colors['Yes']],width=.55)
for b,v in zip(bars,vals): ax.text(b.get_x()+b.get_width()/2,v+80,f"{v:,}\n({v/len(df)*100:.1f}%)",ha='center',fontweight='bold')
ax.set_title('Task 2: Churned vs Non-Churned Customers',fontweight='bold'); ax.set_ylabel('Number of customers'); ax.set_ylim(0,max(vals)*1.18); ax.grid(axis='y',alpha=.25)
plt.tight_layout(); plt.savefig(os.path.join(OUT,'charts','task2_churn_count.png'),dpi=220); plt.close()

fig,ax=plt.subplots(figsize=(8,4.5))
ax.hist(df['MonthlyCharges'],bins=bins,color='#2E86AB',edgecolor='white')
for i,c in enumerate(hist): ax.text(bins[i]+5,c+18,str(c),ha='center',fontsize=8)
ax.set_title('Task 3: Monthly Charges Distribution (bin width = 10)',fontweight='bold'); ax.set_xlabel('Monthly Charges'); ax.set_ylabel('Number of customers'); ax.set_xticks(bins); ax.grid(axis='y',alpha=.25)
plt.tight_layout(); plt.savefig(os.path.join(OUT,'charts','task3_monthly_charges_histogram.png'),dpi=220); plt.close()

fig,ax=plt.subplots(figsize=(7.5,4.5))
genders=['Female','Male']; x=np.arange(len(genders)); w=.36
no=[gender.loc[g,'No'] for g in genders]; yes=[gender.loc[g,'Yes'] for g in genders]
b1=ax.bar(x-w/2,no,w,label='Non-churned',color=colors['No']); b2=ax.bar(x+w/2,yes,w,label='Churned',color=colors['Yes'])
for bars in [b1,b2]:
 for b in bars: ax.text(b.get_x()+b.get_width()/2,b.get_height()+45,f"{int(b.get_height()):,}",ha='center',fontweight='bold',fontsize=9)
ax.set_xticks(x); ax.set_xticklabels(genders); ax.set_title('Task 4: Churn Counts by Gender',fontweight='bold'); ax.set_ylabel('Number of customers'); ax.legend(); ax.grid(axis='y',alpha=.25); ax.set_ylim(0,max(no)*1.15)
plt.tight_layout(); plt.savefig(os.path.join(OUT,'charts','task4_churn_by_gender.png'),dpi=220); plt.close()

fig,ax=plt.subplots(figsize=(8,4.8))
im=ax.imshow(heat.values,cmap='YlOrRd',vmin=0,vmax=max(50,np.nanmax(heat.values)))
ax.set_xticks(range(len(heat.columns))); ax.set_xticklabels(heat.columns); ax.set_yticks(range(len(heat.index))); ax.set_yticklabels(heat.index)
ax.set_xlabel('Monthly Charges band'); ax.set_ylabel('Tenure band (months)'); ax.set_title('Task 5: Churn Rate (%) — Tenure vs Monthly Charges',fontweight='bold')
for i in range(heat.shape[0]):
 for j in range(heat.shape[1]):
  v=heat.iloc[i,j]
  if not pd.isna(v): ax.text(j,i,f"{v:.1f}%",ha='center',va='center',fontsize=9,fontweight='bold',color='black')
fig.colorbar(im,ax=ax,label='Churn rate (%)'); plt.tight_layout(); plt.savefig(os.path.join(OUT,'charts','task5_heatmap.png'),dpi=220); plt.close()

# Excel
wb=Workbook()
NAVY='12355B'; TEAL='2E86AB'; ORANGE='E4572E'; LIGHT='DCEBF5'
title_font=Font(name='Calibri',size=16,bold=True,color='FFFFFF'); head_font=Font(name='Calibri',size=11,bold=True,color='FFFFFF')
thin=Side(style='thin',color='B0BEC5'); border=Border(left=thin,right=thin,top=thin,bottom=thin)
def style_header(ws,row,ncols,fill=NAVY):
 for c in range(1,ncols+1):
  cell=ws.cell(row=row,column=c); cell.font=head_font; cell.fill=PatternFill('solid',fgColor=fill); cell.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True); cell.border=border
def title(ws,text,ncols):
 ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=ncols)
 c=ws.cell(row=1,column=1,value=text); c.font=title_font; c.fill=PatternFill('solid',fgColor=NAVY); c.alignment=Alignment(horizontal='left',vertical='center'); ws.row_dimensions[1].height=30
def write_df(ws,data,start_row=3):
 for j,col in enumerate(data.columns,1): ws.cell(row=start_row,column=j,value=str(col))
 style_header(ws,start_row,len(data.columns))
 for i,row in enumerate(data.itertuples(index=False),start_row+1):
  for j,v in enumerate(row,1):
   cell=ws.cell(row=i,column=j,value=v); cell.border=border; cell.alignment=Alignment(vertical='center')
   if i%2==0: cell.fill=PatternFill('solid',fgColor='F4F8FB')
 ws.freeze_panes=ws.cell(row=start_row+1,column=1).coordinate
 ws.auto_filter.ref=f"A{start_row}:{get_column_letter(len(data.columns))}{start_row+len(data)}"
 for j,col in enumerate(data.columns,1): ws.column_dimensions[get_column_letter(j)].width=min(24,max(13,len(str(col))+3))
 return start_row+len(data)

# Cover
ws=wb.active; ws.title='Cover'; ws.sheet_properties.pageSetUpPr.fitToPage=True
ws.column_dimensions['A'].width=28; ws.column_dimensions['B'].width=75
title(ws,'Saiket Systems — Data Visualization Internship',2)
rows=[('Project','Customer Segmentation Visualization & Advanced Analysis'),('Intern','Tarunkumar Savu'),('Reference','SKS/A2/C176216'),('Dataset','Telco Customer Churn Dataset'),('Records',f"{len(df):,} customers, {len(df.columns)-2} original columns"),('Tasks completed','All 5 tasks (requirement: any 4 of 5)'),('Tools','Microsoft Excel-compatible workbook, Python (pandas, matplotlib, openpyxl)')]
r=3
for k,v in rows:
 ws.cell(row=r,column=1,value=k).font=Font(bold=True,color=NAVY); ws.cell(row=r,column=2,value=v); ws.cell(row=r,column=2).alignment=Alignment(wrap_text=True); r+=1
ws.cell(row=r+1,column=1,value='Key finding').font=Font(bold=True,color=ORANGE)
ws.merge_cells(start_row=r+1,start_column=2,end_row=r+2,end_column=2)
ws.cell(row=r+1,column=2,value=f"{churn.get('Yes',0):,} of {len(df):,} customers churned ({churn.get('Yes',0)/len(df)*100:.1f}%). Churn is highest among short-tenure customers paying higher monthly charges; see Task 5 heatmap.").alignment=Alignment(wrap_text=True,vertical='top')

# Task1 overview + sorted + churned only (top/bottom? include all sorted in separate sheet maybe large but fine)
ws=wb.create_sheet('Task1_Overview')
title(ws,'Task 1: Data Overview and Simple Sorting',4)
ws.column_dimensions['A'].width=34; ws.column_dimensions['B'].width=22; ws.column_dimensions['C'].width=34; ws.column_dimensions['D'].width=22
overview=[('Total customers',len(df)),('Columns',21),('Churned customers',int(churn.get('Yes',0))),('Non-churned customers',int(churn.get('No',0))),('Overall churn rate',f"{churn.get('Yes',0)/len(df)*100:.2f}%"),('Shortest tenure (months)',int(df.tenure.min())),('Longest tenure (months)',int(df.tenure.max())),('Average tenure (months)',round(df.tenure.mean(),2)),('Average monthly charges',round(df.MonthlyCharges.mean(),2)),('Median monthly charges',round(df.MonthlyCharges.median(),2)),('Missing TotalCharges (blank in source)',int(df.TotalCharges.isna().sum()))]
ws.cell(row=3,column=1,value='Measure'); ws.cell(row=3,column=2,value='Value'); style_header(ws,3,2)
for i,(k,v) in enumerate(overview,4):
 ws.cell(row=i,column=1,value=k); ws.cell(row=i,column=2,value=v)
 for c in range(1,3): ws.cell(row=i,column=c).border=border
ws.cell(row=3,column=3,value='Column'); ws.cell(row=3,column=4,value='Data type / note')
for c in range(3,5):
 cell=ws.cell(row=3,column=c); cell.font=head_font; cell.fill=PatternFill('solid',fgColor=NAVY); cell.alignment=Alignment(horizontal='center')
orig_cols=[c for c in df.columns if c not in ('TenureBand','ChargeBand')]
for i,col in enumerate(orig_cols,4):
 ws.cell(row=i,column=3,value=col); ws.cell(row=i,column=4,value=str(df[col].dtype))
ws.cell(row=27,column=1,value='Method: Dataset explored; full data sorted by tenure in Task1_Sorted_by_Tenure; churned-only filter in Task1_Churned_Only.').font=Font(italic=True,color='555555')
ws.merge_cells('A27:D28'); ws.cell(row=27,column=1).alignment=Alignment(wrap_text=True,vertical='top')

sorted_df=df[orig_cols].sort_values(['tenure','customerID'])
ws=wb.create_sheet('Task1_Sorted_by_Tenure'); title(ws,'Task 1: All Customers Sorted by Tenure (shortest to longest)',len(orig_cols)); write_df(ws,sorted_df)
churned=df[df.Churn=='Yes'][orig_cols].sort_values(['tenure','customerID'])
ws=wb.create_sheet('Task1_Churned_Only'); title(ws,f'Task 1: Filtered Data — Churned Customers Only ({len(churned):,})',len(orig_cols)); write_df(ws,churned)

# Task2
ws=wb.create_sheet('Task2_Churn_Count'); title(ws,'Task 2: Churn Count Visualization',4)
data=pd.DataFrame({'Churn':['No (Non-churned)','Yes (Churned)'],'Customer Count':[int(churn.get('No',0)),int(churn.get('Yes',0))],'Percentage':[round(churn.get('No',0)/len(df)*100,2),round(churn.get('Yes',0)/len(df)*100,2)]})
write_df(ws,data); ws.column_dimensions['A'].width=24; ws.column_dimensions['B'].width=20; ws.column_dimensions['C'].width=16
chart=BarChart(); chart.type='col'; chart.title='Churned vs Non-Churned Customers'; chart.y_axis.title='Number of customers'; chart.x_axis.title='Churn status'; chart.height=8; chart.width=14; chart.legend=None
chart.add_data(Reference(ws,min_col=2,min_row=3,max_row=5),titles_from_data=True); chart.set_categories(Reference(ws,min_col=1,min_row=4,max_row=5)); chart.dataLabels=None
ws.add_chart(chart,'A8')
ws['A25']=f"Insight: {churn.get('Yes',0):,} customers ({churn.get('Yes',0)/len(df)*100:.1f}%) churned, while {churn.get('No',0):,} ({churn.get('No',0)/len(df)*100:.1f}%) were retained."

# Task3
ws=wb.create_sheet('Task3_Monthly_Charges'); title(ws,'Task 3: Monthly Charges Distribution (Histogram, bin width 10)',4)
hdata=pd.DataFrame({'Monthly Charges Bin':[f"{bins[i]}–{bins[i+1]}" for i in range(len(hist))],'Customer Count':hist,'Percentage':(hist/len(df)*100).round(2)})
write_df(ws,hdata); ws.column_dimensions['A'].width=24; ws.column_dimensions['B'].width=20; ws.column_dimensions['C'].width=16
chart=BarChart(); chart.type='col'; chart.title='Monthly Charges Distribution'; chart.y_axis.title='Number of customers'; chart.x_axis.title='Monthly Charges bin'; chart.height=8; chart.width=16; chart.legend=None; chart.gapWidth=20
chart.add_data(Reference(ws,min_col=2,min_row=3,max_row=3+len(hist)),titles_from_data=True); chart.set_categories(Reference(ws,min_col=1,min_row=4,max_row=3+len(hist)))
ws.add_chart(chart,'A18')
peak=int(np.argmax(hist)); ws['A36']=f"Insight: The largest group falls in the {bins[peak]}–{bins[peak+1]} monthly-charges bin ({hist[peak]:,} customers). Charges are spread widely, with a second concentration at higher price bands."

# Task4 pivot + chart
ws=wb.create_sheet('Task4_Churn_by_Gender'); title(ws,'Task 4: Churn Rates by Gender (Pivot Table + Clustered Bar Chart)',6)
piv=pd.DataFrame({'Gender':['Female','Male'],'Non-churned (No)':[int(gender.loc['Female','No']),int(gender.loc['Male','No'])],'Churned (Yes)':[int(gender.loc['Female','Yes']),int(gender.loc['Male','Yes'])],'Total':[int(gender.loc['Female','All']),int(gender.loc['Male','All'])],'Churn Rate (%)':[float(gender_rate.loc['Female','Yes']),float(gender_rate.loc['Male','Yes'])]})
write_df(ws,piv)
for col,w in zip('ABCDE',[16,20,16,14,16]): ws.column_dimensions[col].width=w
chart=BarChart(); chart.type='col'; chart.grouping='clustered'; chart.title='Churned and Non-Churned Counts by Gender'; chart.y_axis.title='Number of customers'; chart.x_axis.title='Gender'; chart.height=8; chart.width=15
chart.add_data(Reference(ws,min_col=2,min_row=3,max_row=5),titles_from_data=True); chart.add_data(Reference(ws,min_col=3,min_row=3,max_row=5),titles_from_data=True); chart.set_categories(Reference(ws,min_col=1,min_row=4,max_row=5))
ws.add_chart(chart,'A8')
ws['A25']=f"Insight: Female churn rate is {gender_rate.loc['Female','Yes']:.2f}% and male churn rate is {gender_rate.loc['Male','Yes']:.2f}%, so gender alone shows only a small difference in churn behaviour."
ws.merge_cells('A25:F26'); ws['A25'].alignment=Alignment(wrap_text=True,vertical='top')

# Task5 heatmap
ws=wb.create_sheet('Task5_Heatmap'); title(ws,'Task 5: Heatmap — Monthly Charges and Tenure Interaction (Churn Rate %)',7)
ws.cell(row=3,column=1,value='Tenure band (months) \\ Monthly Charges')
for j,c in enumerate(heat.columns,2): ws.cell(row=3,column=j,value=str(c))
style_header(ws,3,1+len(heat.columns))
for i,idx in enumerate(heat.index,4):
 ws.cell(row=i,column=1,value=str(idx)).font=Font(bold=True)
 for j,c in enumerate(heat.columns,2):
  v=heat.loc[idx,c]; cell=ws.cell(row=i,column=j,value=None if pd.isna(v) else float(v)); cell.number_format='0.0"%"'; cell.border=border; cell.alignment=Alignment(horizontal='center')
ws.column_dimensions['A'].width=38
for j in range(2,7): ws.column_dimensions[get_column_letter(j)].width=16
ws.conditional_formatting.add(f'B4:F8',ColorScaleRule(start_type='num',start_value=0,start_color='FFF7BC',mid_type='num',mid_value=25,mid_color='FEC44F',end_type='num',end_value=55,end_color='CC4C02'))
# counts below
ws.cell(row=10,column=1,value='Customer count in each band (supporting table)').font=Font(bold=True,color=NAVY)
ws.cell(row=11,column=1,value='Tenure band \\ Monthly Charges')
for j,c in enumerate(counts.columns,2): ws.cell(row=11,column=j,value=str(c))
style_header(ws,11,1+len(counts.columns),TEAL)
for i,idx in enumerate(counts.index,12):
 ws.cell(row=i,column=1,value=str(idx)).font=Font(bold=True)
 for j,c in enumerate(counts.columns,2):
  v=counts.loc[idx,c]; cell=ws.cell(row=i,column=j,value=0 if pd.isna(v) else int(v)); cell.border=border; cell.alignment=Alignment(horizontal='center')
maxcell=heat.stack().idxmax(); ws['A18']=f"Insight: The highest churn rate is {heat.loc[maxcell]:.1f}% for tenure {maxcell[0]} months with monthly charges {maxcell[1]}. Short-tenure, high-charge customers are the highest-risk segment and should be prioritised for retention offers and onboarding support."
ws.merge_cells('A18:F20'); ws['A18'].alignment=Alignment(wrap_text=True,vertical='top')

# Conclusions
ws=wb.create_sheet('Conclusions'); title(ws,'Conclusions and Recommendations',2); ws.column_dimensions['A'].width=8; ws.column_dimensions['B'].width=105
recs=[f"Overall churn is {churn.get('Yes',0)/len(df)*100:.1f}% ({churn.get('Yes',0):,} of {len(df):,} customers), so retention deserves focused action.",
"Gender shows only a small churn difference; it should not be the main segmentation variable.",
"Monthly charges are widely distributed, so pricing/plan value should be reviewed by charge band rather than by average alone.",
"Short-tenure customers paying high monthly charges have the highest churn risk in the heatmap.",
"Recommended actions: early-life onboarding checks in the first 6–12 months, targeted discounts or plan reviews for high-charge new customers, proactive support outreach, and monitoring churn rate by tenure × charge band every month."]
for i,t in enumerate(recs,3):
 ws.cell(row=i,column=1,value=i-2).font=Font(bold=True,color=ORANGE); c=ws.cell(row=i,column=2,value=t); c.alignment=Alignment(wrap_text=True,vertical='top'); ws.row_dimensions[i].height=32

for ws in wb.worksheets:
 ws.sheet_properties.pageSetUpPr.fitToPage=True; ws.page_setup.orientation='landscape'; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0; ws.print_title_rows='1:3'
xlsx=os.path.join(OUT,'Tarunkumar_Savu_Data_Visualization_Tasks.xlsx'); wb.save(xlsx)
# summary csvs
data.to_csv(os.path.join(OUT,'task2_churn_counts.csv'),index=False); hdata.to_csv(os.path.join(OUT,'task3_monthly_charges_histogram.csv'),index=False); piv.to_csv(os.path.join(OUT,'task4_churn_by_gender_pivot.csv'),index=False); heat.to_csv(os.path.join(OUT,'task5_heatmap_churn_rate.csv'))
print(churn.to_dict(), gender_rate.to_dict(), 'peak',bins[peak],hist[peak],'maxheat',maxcell,heat.loc[maxcell])
print(xlsx)
