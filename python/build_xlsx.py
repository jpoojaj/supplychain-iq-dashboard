import pandas as pd, numpy as np, json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule, CellIsRule, FormulaRule
from openpyxl.chart import BarChart, LineChart, DoughnutChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.comments import Comment

d=pd.read_pickle('d2.pkl'); top=pd.read_pickle('top.pkl'); mj=json.load(open('model.json'))
d=d.reset_index(drop=True)
d['First']=(~d['Order Id'].duplicated()).astype(int)
N=len(d); LAST=N+1
NAVY='0B1F3A'; TEAL='14B8A6'; ORANGE='F97316'; RED='EF4444'; BLUE='3B82F6'; PURPLE='8B5CF6'; BG='EEF3FA'; WHITE='FFFFFF'; GREY='64748B'
F='Arial'
def fill(c): return PatternFill('solid',start_color=c,end_color=c)
thin=Side(style='thin',color='D5DDE8'); box=Border(left=thin,right=thin,top=thin,bottom=thin)

wb=Workbook()
ws=wb.active; ws.title='Dashboard'
names=['Orders_Trend','Delivery','Regions','Products','Risk_Matrix','Top_Risk_Orders','ML_Model','Recommendations','DAX_Measures','SQL_Queries','Data_Dictionary','Lists','Data']
S={n:wb.create_sheet(n) for n in names}

# ---------- Data ----------
dw=S['Data']
cols=['Order Id','Order Date','Year','Year-Month','Shipping Mode','Delivery Status','Late Flag','Days Real','Days Scheduled','Delay Days','Market','Region','Category','Department','Segment','Sales','Profit','Quantity','Discount Rate','Payment Type','Order Status','New Order Flag','Risk Prob','Product']
src=['Order Id','Order Date','Year','Year-Month','Shipping Mode','Delivery Status','Late Flag','Days Real','Days Scheduled','Delay Days','Market','Region','Category','Department','Segment','Sales','Profit','Quantity','Discount Rate','Payment Type','Order Status','First','Risk Prob','Product']
dw.append(cols)
dd=d[src].copy(); dd['Order Date']=dd['Order Date'].dt.to_pydatetime(); dd['Risk Prob']=dd['Risk Prob'].round(4)
for r in dd.itertuples(index=False): dw.append(list(r))
for i,c in enumerate(cols,1):
    x=dw.cell(1,i); x.font=Font(name=F,bold=True,color=WHITE); x.fill=fill(NAVY)
    dw.column_dimensions[L(i)].width=16
for r in range(2,LAST+1): dw.cell(r,2).number_format='yyyy-mm-dd'
dw.freeze_panes='A2'; dw.auto_filter.ref=f'A1:{L(len(cols))}{LAST}'
dw.sheet_properties.tabColor='94A3B8'
dn={'Order':'A','Date':'B','Year':'C','YM':'D','Mode':'E','Status':'F','Late':'G','Real':'H','Sched':'I','Delay':'J','Market':'K','Region':'L','Cat':'M','Dept':'N','Seg':'O','Sales':'P','Profit':'Q','Qty':'R','Disc':'S','Pay':'T','OStat':'U','NewOrd':'V','Risk':'W','Prod':'X'}
for k,c in dn.items():
    wb.defined_names['d_'+k]=DefinedName('d_'+k,attr_text=f"Data!${c}$2:${c}${LAST}")

# ---------- Lists ----------
ls=S['Lists']
def col(ws,c,title,vals):
    ws[f'{c}1']=title; ws[f'{c}1'].font=Font(name=F,bold=True)
    for i,v in enumerate(vals,2): ws[f'{c}{i}']=v; ws[f'{c}{i}'].font=Font(name=F)
markets=['All']+sorted(d['Market'].unique()); years=['All']+sorted(d['Year'].unique())
modes=['Same Day','First Class','Second Class','Standard Class']
regs=sorted(d['Region'].unique())
col(ls,'A','Market',markets); col(ls,'B','Year',years); col(ls,'C','Shipping Mode',modes); col(ls,'D','Region',regs)
ls['F1']='Filter criteria (driven by Dashboard selectors)'; ls['F1'].font=Font(name=F,bold=True)
ls['F2']='Market criterion'; ls['G2']='=IF(Dashboard!$E$5="All","*",Dashboard!$E$5)'
ls['F3']='Year criterion'; ls['G3']='=IF(Dashboard!$L$5="All","*",Dashboard!$L$5)'
for r in (2,3): ls[f'F{r}'].font=Font(name=F); ls[f'G{r}'].font=Font(name=F,color='008000')
ls.column_dimensions['F'].width=22; ls.column_dimensions['G'].width=16
for c in 'ABCD': ls.column_dimensions[c].width=20
wb.defined_names['fMkt']=DefinedName('fMkt',attr_text="Lists!$G$2")
wb.defined_names['fYr']=DefinedName('fYr',attr_text="Lists!$G$3")
FIL="d_Market,fMkt,d_Year,fYr"
ls.sheet_properties.tabColor='94A3B8'

def title(ws,text,sub,width=14):
    ws.sheet_view.showGridLines=False
    for r in (1,2):
        for c in range(1,width+1): ws.cell(r,c).fill=fill(NAVY)
    ws['A1']=text; ws['A1'].font=Font(name=F,size=18,bold=True,color=WHITE)
    ws['A2']=sub; ws['A2'].font=Font(name=F,size=10,color='A7B8D1')
    ws.row_dimensions[1].height=30
def hdr(ws,row,c0,heads,color=NAVY):
    for i,h in enumerate(heads):
        x=ws.cell(row,c0+i,h); x.font=Font(name=F,bold=True,color=WHITE,size=10); x.fill=fill(color)
        x.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True); x.border=box
    ws.row_dimensions[row].height=32
def body(ws,r,c,v,fmt=None,bold=False,color='000000'):
    x=ws.cell(r,c,v); x.font=Font(name=F,size=10,bold=bold,color=color); x.border=box
    if fmt: x.number_format=fmt
    return x
def widths(ws,ws_):
    for i,w in enumerate(ws_,1): ws.column_dimensions[L(i)].width=w
PCT='0.0%'; MONEY='$#,##0;($#,##0);-'; INT='#,##0'; DEC='0.00'
def note(ws,cell,t):
    ws[cell]=t; ws[cell].font=Font(name=F,size=9,italic=True,color=GREY)

# ---------- Orders_Trend ----------
ws=S['Orders_Trend']; title(ws,'Order Analysis — Volume & Trend','Monthly order lines, sales, profit and late rate. Responds to the Market selector on Dashboard (Year selector is ignored here so the full timeline shows).',9)
hdr(ws,4,1,['Year-Month','Order Lines','Sales ($)','Profit ($)','Profit Margin','Late Lines','Late Delivery %','Avg Delay (days)'])
yms=sorted(d['Year-Month'].unique())
for i,m in enumerate(yms):
    r=5+i
    body(ws,r,1,m)
    body(ws,r,2,f'=COUNTIFS(d_YM,$A{r},d_Market,fMkt)',INT)
    body(ws,r,3,f'=SUMIFS(d_Sales,d_YM,$A{r},d_Market,fMkt)',MONEY)
    body(ws,r,4,f'=SUMIFS(d_Profit,d_YM,$A{r},d_Market,fMkt)',MONEY)
    body(ws,r,5,f'=IFERROR(D{r}/C{r},0)',PCT)
    body(ws,r,6,f'=COUNTIFS(d_YM,$A{r},d_Market,fMkt,d_Late,1)',INT)
    body(ws,r,7,f'=IFERROR(F{r}/B{r},0)',PCT)
    body(ws,r,8,f'=IFERROR(SUMIFS(d_Delay,d_YM,$A{r},d_Market,fMkt)/B{r},0)',DEC)
TL=4+len(yms); T=TL+1
body(ws,T,1,'Total',bold=True)
for c,f in [(2,INT),(3,MONEY),(4,MONEY),(6,INT)]: body(ws,T,c,f'=SUM({L(c)}5:{L(c)}{TL})',f,True)
body(ws,T,5,f'=IFERROR(D{T}/C{T},0)',PCT,True); body(ws,T,7,f'=IFERROR(F{T}/B{T},0)',PCT,True); body(ws,T,8,f'=IFERROR(SUMPRODUCT(H5:H{TL},B5:B{TL})/B{T},0)',DEC,True)
note(ws,f'A{T+1}','Note: 2018-01 is a partial month (the dataset ends 31-Jan-2018). Rows are order LINES (one product per line); unique orders are on Dashboard.')
widths(ws,[14,13,15,15,13,12,15,15])
ws.conditional_formatting.add(f'G5:G{TL}',DataBarRule(start_type='num',start_value=0,end_type='num',end_value=1,color=ORANGE))
ws.conditional_formatting.add(f'B5:B{TL}',DataBarRule(start_type='min',end_type='max',color=BLUE))
ws.freeze_panes='A5'; ws.sheet_properties.tabColor=BLUE
TREND=(5,TL)

# ---------- Delivery ----------
ws=S['Delivery']; title(ws,'Delivery Analysis — Who Ships Late?','Shipping-mode performance vs the scheduled SLA. Responds to Market and Year selectors.',12)
hdr(ws,4,1,['Shipping Mode','Order Lines','Late Lines','Late Delivery %','Avg Real Days','Avg Scheduled Days','Avg Delay (days)','Sales ($)','Profit ($)','Share of All Late Lines'])
for i,m in enumerate(modes):
    r=5+i
    body(ws,r,1,m,bold=True)
    body(ws,r,2,f'=COUNTIFS(d_Mode,$A{r},{FIL})',INT)
    body(ws,r,3,f'=COUNTIFS(d_Mode,$A{r},{FIL},d_Late,1)',INT)
    body(ws,r,4,f'=IFERROR(C{r}/B{r},0)',PCT)
    body(ws,r,5,f'=IFERROR(SUMIFS(d_Real,d_Mode,$A{r},{FIL})/B{r},0)',DEC)
    body(ws,r,6,f'=IFERROR(SUMIFS(d_Sched,d_Mode,$A{r},{FIL})/B{r},0)',DEC)
    body(ws,r,7,f'=E{r}-F{r}',DEC)
    body(ws,r,8,f'=SUMIFS(d_Sales,d_Mode,$A{r},{FIL})',MONEY)
    body(ws,r,9,f'=SUMIFS(d_Profit,d_Mode,$A{r},{FIL})',MONEY)
    body(ws,r,10,f'=IFERROR(C{r}/C$9,0)',PCT)
body(ws,9,1,'Total',bold=True)
for c,f in [(2,INT),(3,INT),(8,MONEY),(9,MONEY)]: body(ws,9,c,f'=SUM({L(c)}5:{L(c)}8)',f,True)
body(ws,9,4,'=IFERROR(C9/B9,0)',PCT,True); body(ws,9,5,'=IFERROR(SUMPRODUCT(E5:E8,B5:B8)/B9,0)',DEC,True); body(ws,9,6,'=IFERROR(SUMPRODUCT(F5:F8,B5:B8)/B9,0)',DEC,True); body(ws,9,7,'=E9-F9',DEC,True); body(ws,9,10,'=SUM(J5:J8)',PCT,True)
ws.conditional_formatting.add('D5:D8',ColorScaleRule(start_type='num',start_value=0.3,start_color='63BE7B',mid_type='num',mid_value=0.6,mid_color='FFEB84',end_type='num',end_value=1,end_color='F8696B'))
hdr(ws,12,1,['Delivery Status','Order Lines','Share'],TEAL)
sts=['Late delivery','Advance shipping','Shipping on time','Shipping canceled']
for i,s in enumerate(sts):
    r=13+i; body(ws,r,1,s,bold=True); body(ws,r,2,f'=COUNTIFS(d_Status,$A{r},{FIL})',INT); body(ws,r,3,f'=IFERROR(B{r}/B$17,0)',PCT)
body(ws,17,1,'Total',bold=True); body(ws,17,2,'=SUM(B13:B16)',INT,True); body(ws,17,3,'=SUM(C13:C16)',PCT,True)
hdr(ws,20,1,['Delay (days vs SLA)','Late Lines','Share of Late'],ORANGE)
for i,dl in enumerate([1,2,3,4]):
    r=21+i; body(ws,r,1,dl); body(ws,r,2,f'=COUNTIFS(d_Delay,$A{r},d_Late,1,{FIL})',INT); body(ws,r,3,f'=IFERROR(B{r}/SUM(B$21:B$24),0)',PCT)
hdr(ws,28,1,['Payment Type','Order Lines','Late Delivery %'],PURPLE)
for i,p in enumerate(sorted(d['Payment Type'].unique())):
    r=29+i; body(ws,r,1,p,bold=True); body(ws,r,2,f'=COUNTIFS(d_Pay,$A{r},{FIL})',INT); body(ws,r,3,f'=IFERROR(COUNTIFS(d_Pay,$A{r},{FIL},d_Late,1)/B{r},0)',PCT)
note(ws,'A34','Insight: First Class is scheduled for 1 day but always takes 2 days, so ~95% of First Class lines are flagged late. The SLA, not the carrier, is the main lever.')
widths(ws,[22,14,14,16,14,16,16,16,16,18]); ws.sheet_properties.tabColor=ORANGE

# ---------- Regions ----------
ws=S['Regions']; title(ws,'Regional & Market Delivery Performance','Late rate, sales and profit by order region and market. Responds to Market and Year selectors. Regions sorted by overall late rate (worst first).',10)
reg_order=d.groupby('Region')['Late Flag'].mean().sort_values(ascending=False).index.tolist()
hdr(ws,4,1,['Order Region','Order Lines','Late Lines','Late Delivery %','Sales ($)','Profit ($)','Profit Margin','Rank (worst=1)'])
for i,g in enumerate(reg_order):
    r=5+i; body(ws,r,1,g,bold=True)
    body(ws,r,2,f'=COUNTIFS(d_Region,$A{r},{FIL})',INT)
    body(ws,r,3,f'=COUNTIFS(d_Region,$A{r},{FIL},d_Late,1)',INT)
    body(ws,r,4,f'=IFERROR(C{r}/B{r},0)',PCT)
    body(ws,r,5,f'=SUMIFS(d_Sales,d_Region,$A{r},{FIL})',MONEY)
    body(ws,r,6,f'=SUMIFS(d_Profit,d_Region,$A{r},{FIL})',MONEY)
    body(ws,r,7,f'=IFERROR(F{r}/E{r},0)',PCT)
    body(ws,r,8,f'=IF(B{r}=0,"-",RANK(D{r},D$5:D$27))',INT)
RL=4+len(reg_order)
ws.conditional_formatting.add(f'D5:D{RL}',ColorScaleRule(start_type='min',start_color='63BE7B',mid_type='percentile',mid_value=50,mid_color='FFEB84',end_type='max',end_color='F8696B'))
ws.conditional_formatting.add(f'F5:F{RL}',DataBarRule(start_type='num',start_value=0,end_type='max',color=TEAL))
hdr(ws,31,1,['Market','Order Lines','Late Lines','Late Delivery %','Sales ($)','Profit ($)','Profit Margin'],TEAL)
mk=sorted(d['Market'].unique())
for i,m in enumerate(mk):
    r=32+i; body(ws,r,1,m,bold=True)
    body(ws,r,2,f'=COUNTIFS(d_Market,$A{r},d_Year,fYr)',INT); body(ws,r,3,f'=COUNTIFS(d_Market,$A{r},d_Year,fYr,d_Late,1)',INT)
    body(ws,r,4,f'=IFERROR(C{r}/B{r},0)',PCT); body(ws,r,5,f'=SUMIFS(d_Sales,d_Market,$A{r},d_Year,fYr)',MONEY); body(ws,r,6,f'=SUMIFS(d_Profit,d_Market,$A{r},d_Year,fYr)',MONEY); body(ws,r,7,f'=IFERROR(F{r}/E{r},0)',PCT)
note(ws,'A38','Market table ignores the Market selector (shows all markets) but respects the Year selector. Late rates differ by only ~1-2 pts across regions: geography is NOT the main driver.')
widths(ws,[20,13,13,16,16,16,14,14]); ws.sheet_properties.tabColor=TEAL; ws.freeze_panes='A5'
REG=(5,RL)

# ---------- Products ----------
ws=S['Products']; title(ws,'Product & Profit Analysis','Category profitability (sorted by overall profit), segments and top products. Responds to Market and Year selectors.',12)
cat_order=d.groupby('Category')['Profit'].sum().sort_values(ascending=False).index.tolist()
hdr(ws,4,1,['Category','Order Lines','Sales ($)','Profit ($)','Profit Margin','Profit / Line ($)','Late Delivery %','Profit Rank'])
for i,g in enumerate(cat_order):
    r=5+i; body(ws,r,1,g,bold=True)
    body(ws,r,2,f'=COUNTIFS(d_Cat,$A{r},{FIL})',INT)
    body(ws,r,3,f'=SUMIFS(d_Sales,d_Cat,$A{r},{FIL})',MONEY)
    body(ws,r,4,f'=SUMIFS(d_Profit,d_Cat,$A{r},{FIL})',MONEY)
    body(ws,r,5,f'=IFERROR(D{r}/C{r},0)',PCT)
    body(ws,r,6,f'=IFERROR(D{r}/B{r},0)','$#,##0.00')
    body(ws,r,7,f'=IFERROR(COUNTIFS(d_Cat,$A{r},{FIL},d_Late,1)/B{r},0)',PCT)
    body(ws,r,8,f'=IF(B{r}=0,"-",RANK(D{r},D$5:D$54))',INT)
CL=4+len(cat_order)
ws.conditional_formatting.add(f'D5:D{CL}',DataBarRule(start_type='num',start_value=0,end_type='max',color=TEAL))
ws.conditional_formatting.add(f'E5:E{CL}',ColorScaleRule(start_type='min',start_color='F8696B',mid_type='percentile',mid_value=50,mid_color='FFEB84',end_type='max',end_color='63BE7B'))
ws.conditional_formatting.add(f'G5:G{CL}',ColorScaleRule(start_type='min',start_color='63BE7B',end_type='max',end_color='F8696B'))
# segment + discount at right
hdr(ws,4,10,['Customer Segment','Sales ($)','Profit ($)','Margin','Late %'],PURPLE)
for i,s in enumerate(['Consumer','Corporate','Home Office']):
    r=5+i; body(ws,r,10,s,bold=True); body(ws,r,11,f'=SUMIFS(d_Sales,d_Seg,$J{r},{FIL})',MONEY); body(ws,r,12,f'=SUMIFS(d_Profit,d_Seg,$J{r},{FIL})',MONEY)
    body(ws,r,13,f'=IFERROR(L{r}/K{r},0)',PCT); body(ws,r,14,f'=IFERROR(COUNTIFS(d_Seg,$J{r},{FIL},d_Late,1)/COUNTIFS(d_Seg,$J{r},{FIL}),0)',PCT)
hdr(ws,10,10,['Discount Band','Order Lines','Profit ($)','Avg Profit / Line','Loss-making %'],ORANGE)
bands=[('0-5%',0,0.05),('5-10%',0.05,0.10),('10-15%',0.10,0.15),('15-20%',0.15,0.20),('20-25%',0.20,0.26)]
for i,(nm,lo,hi) in enumerate(bands):
    r=11+i; body(ws,r,10,nm,bold=True)
    crit=f'd_Disc,">={lo}",d_Disc,"<{hi if hi!=0.26 else 0.26}"'
    if lo==0: crit=f'd_Disc,">=0",d_Disc,"<=0.05"'
    elif hi!=0.26: crit=f'd_Disc,">{lo}",d_Disc,"<={hi}"'
    else: crit=f'd_Disc,">{lo}",d_Disc,"<=0.26"'
    body(ws,r,11,f'=COUNTIFS({crit},{FIL})',INT); body(ws,r,12,f'=SUMIFS(d_Profit,{crit},{FIL})',MONEY)
    body(ws,r,13,f'=IFERROR(L{r}/K{r},0)','$#,##0.00'); body(ws,r,14,f'=IFERROR(COUNTIFS({crit},{FIL},d_Profit,"<0")/K{r},0)',PCT)
hdr(ws,18,10,['Top 15 Products (by overall profit)','Order Lines','Sales ($)','Profit ($)','Margin'],BLUE)
tp=d.groupby('Product')['Profit'].sum().sort_values(ascending=False).head(15).index.tolist()
for i,p in enumerate(tp):
    r=19+i; body(ws,r,10,p,bold=True)
    body(ws,r,11,f'=COUNTIFS(d_Prod,$J{r},{FIL})',INT); body(ws,r,12,f'=SUMIFS(d_Sales,d_Prod,$J{r},{FIL})',MONEY); body(ws,r,13,f'=SUMIFS(d_Profit,d_Prod,$J{r},{FIL})',MONEY); body(ws,r,14,f'=IFERROR(M{r}/L{r},0)',PCT)
note(ws,'J35','Discount bands: upper bound inclusive, lower exclusive (first band includes 0%). Deeper discounts lower the profit per line.')
widths(ws,[26,12,15,15,13,15,15,12,3,34,14,15,15,13]); ws.sheet_properties.tabColor=PURPLE; ws.freeze_panes='A5'
CAT=(5,CL)

# ---------- Risk_Matrix ----------
ws=S['Risk_Matrix']; title(ws,'Risk Analysis — Late-Delivery Heatmap & Risk Scorer','Late % for every Shipping Mode x Region over the full dataset (ignores selectors). Use the scorer below to estimate risk for a planned shipment.',26)
hdr(ws,4,1,['Region \\ Mode']+modes+['All Modes'])
for i,g in enumerate(regs):
    r=5+i; body(ws,r,1,g,bold=True)
    for j,m in enumerate(modes):
        c=L(2+j)
        body(ws,r,2+j,f'=IFERROR(COUNTIFS(d_Region,$A{r},d_Mode,{c}$4,d_Late,1)/COUNTIFS(d_Region,$A{r},d_Mode,{c}$4),0)',PCT)
    body(ws,r,6,f'=IFERROR(COUNTIFS(d_Region,$A{r},d_Late,1)/COUNTIFS(d_Region,$A{r}),0)',PCT,True)
ML=4+len(regs)
ws.conditional_formatting.add(f'B5:F{ML}',ColorScaleRule(start_type='num',start_value=0.3,start_color='63BE7B',mid_type='num',mid_value=0.6,mid_color='FFEB84',end_type='num',end_value=1,end_color='F8696B'))
ws['H4']='Late-Delivery Risk Scorer'; ws['H4'].font=Font(name=F,size=13,bold=True,color=NAVY)
ws['H5']='Shipping Mode'; ws['H6']='Region'; ws['H7']='Estimated late probability'; ws['H8']='Risk tier'; ws['H9']='Recommended action'
for r in range(5,10): ws[f'H{r}'].font=Font(name=F,bold=True,size=10)
ws['I5']='First Class'; ws['I6']='Western Europe'
for a in ('I5','I6'): ws[a].fill=fill('FFFF00'); ws[a].font=Font(name=F,color='0000FF',bold=True); ws[a].border=box
ws['I7']=f'=INDEX($B$5:$E${ML},MATCH(I6,$A$5:$A${ML},0),MATCH(I5,$B$4:$E$4,0))'; ws['I7'].number_format=PCT; ws['I7'].font=Font(name=F,bold=True,size=12)
ws['I8']='=IF(I7>=0.75,"HIGH",IF(I7>=0.5,"MEDIUM","LOW"))'
ws['I9']='=IF(I8="HIGH","Re-set SLA or switch carrier; alert customer",IF(I8="MEDIUM","Monitor daily; add buffer day","Standard handling"))'
for a in ('I8','I9'): ws[a].font=Font(name=F,bold=True)
ws.conditional_formatting.add('I8',CellIsRule(operator='equal',formula=['"HIGH"'],fill=fill('F8696B')))
ws.conditional_formatting.add('I8',CellIsRule(operator='equal',formula=['"MEDIUM"'],fill=fill('FFEB84')))
ws.conditional_formatting.add('I8',CellIsRule(operator='equal',formula=['"LOW"'],fill=fill('63BE7B')))
dv1=DataValidation(type='list',formula1='=Lists!$C$2:$C$5'); dv2=DataValidation(type='list',formula1='=Lists!$D$2:$D$24'); ws.add_data_validation(dv1); ws.add_data_validation(dv2); dv1.add('I5'); dv2.add('I6')
ws['H12']='Order-level model score lookup'; ws['H12'].font=Font(name=F,size=13,bold=True,color=NAVY)
ws['H13']='Order Id'; ws['I13']=int(d['Order Id'].iloc[0]); ws['I13'].fill=fill('FFFF00'); ws['I13'].font=Font(name=F,color='0000FF',bold=True); ws['I13'].border=box
ws['H14']='ML late probability'; ws['I14']='=IFERROR(INDEX(d_Risk,MATCH(I13,d_Order,0)),"Not found")'; ws['I14'].number_format=PCT; ws['I14'].font=Font(name=F,bold=True)
ws['H15']='Shipping mode'; ws['I15']='=IFERROR(INDEX(d_Mode,MATCH(I13,d_Order,0)),"")'
ws['H16']='Actual outcome'; ws['I16']='=IFERROR(INDEX(d_Status,MATCH(I13,d_Order,0)),"")'
for r in (13,14,15,16): ws[f'H{r}'].font=Font(name=F,bold=True,size=10)
note(ws,'H18','Yellow cells with blue text are inputs. Probabilities come from the Gradient Boosting model (see ML_Model).')
widths(ws,[20,14,14,14,14,14,3,28,40]); ws.sheet_properties.tabColor=RED; ws.freeze_panes='A5'

# ---------- Top_Risk_Orders ----------
ws=S['Top_Risk_Orders']; title(ws,'Highest Operational-Risk Orders','Risk score = ML late probability x order sales value. Top 25 of 65,752 orders. Static output of the Python model (see ML_Model).',11)
hdr(ws,4,1,['#','Order Id','Order Date','Ship Mode','Region','Market','Lines','Order Sales ($)','Order Profit ($)','Late Probability','Risk Score ($ at risk)','Actually Late?','Order Status'][:13],RED)
for i,t in enumerate(top.itertuples()):
    r=5+i; body(ws,r,1,i+1); body(ws,r,2,int(t._1)); body(ws,r,3,t.date.to_pydatetime(),'yyyy-mm-dd'); body(ws,r,4,t.mode); body(ws,r,5,t.region); body(ws,r,6,t.market)
    body(ws,r,7,int(t.items),INT); body(ws,r,8,float(t.sales),MONEY); body(ws,r,9,float(t.profit),MONEY); body(ws,r,10,float(t.prob),PCT); body(ws,r,11,float(t.score),MONEY); body(ws,r,12,'Yes' if t.late else 'No'); body(ws,r,13,t.status)
ws.conditional_formatting.add('K5:K29',DataBarRule(start_type='num',start_value=0,end_type='max',color=RED))
widths(ws,[5,11,13,15,18,14,8,15,15,14,18,13,16]); ws.sheet_properties.tabColor=RED; ws.freeze_panes='A5'

# ---------- ML_Model ----------
ws=S['ML_Model']; title(ws,'Late-Delivery Risk Prediction — Model Card','HistGradientBoosting classifier (scikit-learn), trained on features known at order time only (no leakage from real shipping days).',6)
r_=mj['res']
rows=[('Algorithm','Gradient Boosting (HistGradientBoostingClassifier), 200 iterations, lr 0.08'),('Target','Late_delivery_risk (1 = delivered later than scheduled)'),('Train / test split',f"{r_['n_train']:,} / {r_['n_test']:,} lines (75/25, stratified, seed 42)"),('Baseline late rate',r_['base']),('ROC-AUC (test)',r_['auc']),('Accuracy (test)',r_['acc']),('Precision (test, threshold 0.5)',r_['prec']),('Recall (test, threshold 0.5)',r_['rec']),('F1 (test)',r_['f1'])]
for i,(a,b) in enumerate(rows):
    r=4+i; body(ws,r,1,a,bold=True); x=body(ws,r,2,b); 
    if isinstance(b,float): x.number_format='0.000' if 'AUC' in a or 'F1' in a else PCT
hdr(ws,15,1,['Feature (known at order time)','Permutation importance (AUC drop)'],PURPLE)
fi=mj['fi']
for i,(f,v) in enumerate(fi): body(ws,16+i,1,f); body(ws,16+i,2,max(v,0),'0.0000')
ws.conditional_formatting.add(f'B16:B{15+len(fi)}',DataBarRule(start_type='num',start_value=0,end_type='max',color=PURPLE))
note(ws,'A31','Reading: Shipping Mode explains almost all predictable lateness. Order hour & payment type add small signal; category/quantity/discount add none. Importance values <0 are shown as 0 (noise).')
note(ws,'A32','Why not use "Days for shipping (real)"? It is only known after delivery, so using it would leak the answer. Model scores per line are in Data column W (Risk Prob).')
widths(ws,[38,70]); ws.sheet_properties.tabColor=PURPLE

# ---------- Recommendations ----------
ws=S['Recommendations']; title(ws,'Findings & Recommendations','Answers to the 6 business questions, grounded in the full 180,519-line dataset.',5)
Q=[('Which shipping modes experience more delays?','First Class: 95.3% late (always 2 days vs 1 scheduled). Second Class 76.6% (avg 3.99 vs 2 days). Same Day 45.7%. Standard Class 38.1% - the lowest rate but 41% of all late lines because of volume (60% of orders).'),
('Which regions have poor delivery performance?','Surprisingly little variation: all 23 regions sit between 48.8% (Canada) and 58.0% (Central Africa). Weakest: Central Africa, South Asia, East Africa, Western Europe (large volume). Market-level late rates are all 54-56%. Geography is not the main driver.'),
('Which product categories generate higher profits?','Top profit: Fishing ($756K), Cleats ($495K), Camping & Hiking ($427K), Cardio Equipment ($383K), Women\'s Apparel ($350K). Margins are tight and similar (~10-11%). Weak margin: Strength Training (0.6%), As Seen on TV! (3.5%), Men\'s Clothing (4.6%).'),
('What factors contribute to late deliveries?','(1) SLA design: Shipping Mode / scheduled days dominates (model AUC 0.79, mode alone 0.73). (2) Order hour: afternoon/evening orders ~58% late vs ~52% morning. (3) Payment type: TRANSFER 48.5% vs 57-58% others. Category, quantity, discount and customer segment add ~nothing.'),
('Which orders have the highest operational risk?','High-value First Class / Second Class orders with several lines - see Top_Risk_Orders (score = probability x order value). 18.7% of lines are loss-making (-$3.88M total) and 4,062 lines are flagged SUSPECTED_FRAUD, which compounds risk.'),
('How should the company improve its logistics?','See the 7 actions below.')]
hdr(ws,4,1,['Business question','Finding'],NAVY)
for i,(a,b) in enumerate(Q):
    r=5+i; x=body(ws,r,1,a,bold=True); y=body(ws,r,2,b); x.alignment=Alignment(wrap_text=True,vertical='top'); y.alignment=Alignment(wrap_text=True,vertical='top'); ws.row_dimensions[r].height=62
hdr(ws,13,1,['Action','Detail / expected impact'],TEAL)
A=[('1. Re-baseline First Class & Second Class SLAs','First Class never delivers in under 2 days and Second Class averages ~4. Promise 2 days for First Class (actual: always 2) and ~4-5 days for Second Class, or upgrade carriers. First Class alone accounts for 26.5K late lines (27% of all late lines).'),
('2. Add buffer to Standard Class','Standard Class takes 2-6 days against a 4-day promise; 38% overrun by 1-2 days. A 6-day promise (the observed maximum) or carrier SLA penalties removes the overrun; Standard Class is 41% of all late lines.'),
('3. Order cut-off times','Afternoon/evening orders are ~6 pts more likely to be late. Set an earlier dispatch cut-off or add a second picking wave.'),
('4. Use the risk model at checkout','Score every order at placement. For HIGH-risk (>75%) orders, show a realistic date, offer a faster mode or pre-alert the customer.'),
('5. Fix discount policy','Profit per line drops from ~$23.9 (0-5% discount) to ~$18.4 (20-25%). Cap discounts on low-margin categories (Strength Training, As Seen on TV!).'),
('6. Focus on loss-making lines','33,784 lines (18.7%) lose money. Review pricing and shipping cost on these before cutting delivery spend.'),
('7. Monitor weekly','Track Late %, Avg Delay, and Risk Matrix on this dashboard. Alert when any mode x region cell moves >5 pts.')]
for i,(a,b) in enumerate(A):
    r=14+i; x=body(ws,r,1,a,bold=True); y=body(ws,r,2,b); x.alignment=Alignment(wrap_text=True,vertical='top'); y.alignment=Alignment(wrap_text=True,vertical='top'); ws.row_dimensions[r].height=52
note(ws,'A22','Figures above are computed from the full dataset (all years, all markets) and are static text; live numbers are on the analysis sheets.')
widths(ws,[44,120]); ws.sheet_properties.tabColor=TEAL

# ---------- DAX ----------
ws=S['DAX_Measures']; title(ws,'DAX Measures for Power BI / Power Pivot','Load the Data sheet as a table named Data (or DataCo), mark Order Date as a date table, then paste these measures. (Excel formulas on other sheets are the equivalent.)',3)
dax=[('Total Sales','Total Sales = SUM(Data[Sales])'),('Total Profit','Total Profit = SUM(Data[Profit])'),('Profit Margin','Profit Margin % = DIVIDE([Total Profit],[Total Sales])'),
('Order Lines','Order Lines = COUNTROWS(Data)'),('Unique Orders','Unique Orders = DISTINCTCOUNT(Data[Order Id])'),
('Late Lines','Late Lines = CALCULATE(COUNTROWS(Data),Data[Late Flag]=1)'),('Late Delivery %','Late Delivery % = DIVIDE([Late Lines],[Order Lines])'),
('On-time %','On-time % = 1 - [Late Delivery %] - DIVIDE(CALCULATE(COUNTROWS(Data),Data[Delivery Status]="Shipping canceled"),[Order Lines])'),
('Avg Delay','Avg Delay Days = AVERAGE(Data[Delay Days])'),('Avg Real Days','Avg Shipping Days = AVERAGE(Data[Days Real])'),
('Loss-making %','Loss-making % = DIVIDE(CALCULATE(COUNTROWS(Data),Data[Profit]<0),[Order Lines])'),
('Profit per Line','Profit per Line = DIVIDE([Total Profit],[Order Lines])'),
('Sales YoY %','Sales YoY % = VAR prev = CALCULATE([Total Sales],SAMEPERIODLASTYEAR(Data[Order Date])) RETURN DIVIDE([Total Sales]-prev,prev)'),
('Sales YTD','Sales YTD = TOTALYTD([Total Sales],Data[Order Date])'),
('Late % vs Overall','Late % vs Overall = [Late Delivery %] - CALCULATE([Late Delivery %],ALL(Data))'),
('High-Risk Lines','High-Risk Lines = CALCULATE(COUNTROWS(Data),Data[Risk Prob]>=0.75)'),
('At-Risk Sales','At-Risk Sales $ = SUMX(Data,Data[Risk Prob]*Data[Sales])'),
('Late Rank by Region','Region Late Rank = RANKX(ALL(Data[Region]),[Late Delivery %],,DESC)'),
('Risk Tier (calc column)','Risk Tier = SWITCH(TRUE(),Data[Risk Prob]>=0.75,"High",Data[Risk Prob]>=0.5,"Medium","Low")')]
hdr(ws,4,1,['Measure','DAX expression'],NAVY)
for i,(a,b) in enumerate(dax):
    r=5+i; body(ws,r,1,a,bold=True); x=body(ws,r,2,b); x.font=Font(name='Consolas',size=10); x.alignment=Alignment(wrap_text=True,vertical='top')
widths(ws,[26,120]); ws.sheet_properties.tabColor='0EA5E9'

# ---------- SQL ----------
ws=S['SQL_Queries']; title(ws,'SQL Queries (PostgreSQL / SQL Server compatible)','Load the CSV into a table named supply_chain with the same column names as the Data sheet (spaces -> underscores).',3)
sq=[('Late % by shipping mode','SELECT shipping_mode, COUNT(*) AS lines, AVG(late_flag)::numeric(5,3) AS late_pct, AVG(days_real) AS avg_days\nFROM supply_chain GROUP BY shipping_mode ORDER BY late_pct DESC;'),
('Worst regions','SELECT region, COUNT(*) AS lines, AVG(late_flag) AS late_pct\nFROM supply_chain GROUP BY region HAVING COUNT(*) > 500 ORDER BY late_pct DESC LIMIT 10;'),
('Category profit & margin','SELECT category, SUM(sales) AS sales, SUM(profit) AS profit, SUM(profit)/SUM(sales) AS margin\nFROM supply_chain GROUP BY category ORDER BY profit DESC;'),
('Monthly trend','SELECT year_month, COUNT(*) AS lines, SUM(sales) AS sales, SUM(profit) AS profit, AVG(late_flag) AS late_pct\nFROM supply_chain GROUP BY year_month ORDER BY year_month;'),
('Highest-risk orders','SELECT order_id, MAX(risk_prob) AS p_late, SUM(sales) AS order_value, MAX(risk_prob)*SUM(sales) AS risk_score\nFROM supply_chain GROUP BY order_id ORDER BY risk_score DESC LIMIT 25;'),
('Mode x region late matrix','SELECT region, shipping_mode, AVG(late_flag) AS late_pct, COUNT(*) AS lines\nFROM supply_chain GROUP BY region, shipping_mode ORDER BY late_pct DESC;'),
('Loss-making lines by category','SELECT category, COUNT(*) FILTER (WHERE profit<0) AS loss_lines, SUM(profit) FILTER (WHERE profit<0) AS loss_amount\nFROM supply_chain GROUP BY category ORDER BY loss_amount;')]
hdr(ws,4,1,['Purpose','Query'],NAVY)
for i,(a,b) in enumerate(sq):
    r=5+i; body(ws,r,1,a,bold=True); x=body(ws,r,2,b); x.font=Font(name='Consolas',size=10); x.alignment=Alignment(wrap_text=True,vertical='top'); ws.row_dimensions[r].height=48
widths(ws,[30,120]); ws.sheet_properties.tabColor='0EA5E9'

# ---------- Data dictionary ----------
ws=S['Data_Dictionary']; title(ws,'Data Dictionary, Method & Assumptions','Source: DataCo Smart Supply Chain (Mendeley Data, CC BY 4.0). 180,519 order lines x 53 columns; 24 kept here.',3)
dic=[('Order Id','Original','Order identifier; multiple lines (products) per order'),('Order Date','Original','Order date (time stripped)'),('Year / Year-Month','Derived','From Order Date; Year is text so selector wildcards work'),
('Shipping Mode','Original','Same Day, First Class, Second Class, Standard Class'),('Delivery Status','Original','Late delivery, Advance shipping, Shipping on time, Shipping canceled'),
('Late Flag','Original','Late_delivery_risk: 1 = late (identical to Delivery Status = Late delivery)'),('Days Real / Days Scheduled','Original','Actual vs promised shipping days'),
('Delay Days','Derived','Days Real - Days Scheduled'),('Market / Region / Category / Department / Segment','Original','Dimensions'),('Sales','Original','Line sales amount'),('Profit','Original','"Order Profit Per Order" (profit of the line)'),
('Quantity / Discount Rate / Payment Type / Order Status','Original','As in source'),('New Order Flag','Derived','1 on the first line of each Order Id; SUM gives unique orders'),('Risk Prob','Model output','ML probability that the line is late (Python)'),('Product','Original','Product Name (trimmed)')]
hdr(ws,4,1,['Field','Origin','Description'],NAVY)
for i,(a,b,c) in enumerate(dic): body(ws,5+i,1,a,bold=True); body(ws,5+i,2,b); body(ws,5+i,3,c)
r0=5+len(dic)+1
ws.cell(r0,1,'Assumptions & caveats').font=Font(name=F,bold=True,size=12)
for i,t in enumerate(['Columns dropped for privacy / no analytic value: customer name, email, password, street, zip, images, product description (empty).','Dataset has no supplier field, so supplier analysis is proxied by Shipping Mode (carrier service level).','Profit = "Order Profit Per Order" per line; 18.7% of lines are negative.','Dashboard selectors (Market, Year) drive KPI cards and analysis tables via wildcard criteria (Lists!G2:G3). Risk_Matrix and Top_Risk_Orders always use the full data.','Excel "PivotTables" are implemented as live COUNTIFS/SUMIFS summary tables so they recalculate with the selectors; native PivotTables/Power Pivot can be built from the Data sheet in one click (Insert > PivotTable).','Dates range 2015-01-01 to 2018-01-31; Jan-2018 is partial.']):
    c=ws.cell(r0+1+i,1,'- '+t); c.font=Font(name=F,size=10)
widths(ws,[44,16,90]); ws.sheet_properties.tabColor=GREY

# ---------- Dashboard ----------
ws=S['Dashboard'] if 'Dashboard' in S else wb['Dashboard']
ws.sheet_view.showGridLines=False; ws.sheet_view.zoomScale=90
NC=26
for r in range(1,75):
    for c in range(1,NC+1): ws.cell(r,c).fill=fill(BG)
for c in range(1,NC+1): ws.column_dimensions[L(c)].width=7.3
ws.column_dimensions['A'].width=2; ws.column_dimensions[L(NC)].width=2
for r in range(1,4):
    for c in range(1,NC+1): ws.cell(r,c).fill=fill(NAVY)
ws['B1']='SupplyChain IQ'; ws['B1'].font=Font(name=F,size=26,bold=True,color=WHITE)
ws['B2']='Smart Supply Chain Intelligence  |  DataCo dataset  |  Delivery performance, profit & risk monitoring'; ws['B2'].font=Font(name=F,size=11,color='A7B8D1')
ws.row_dimensions[1].height=38; ws.row_dimensions[2].height=20; ws.row_dimensions[3].height=8
for c in range(1,NC+1): ws.cell(3,c).fill=fill(TEAL)
ws.row_dimensions[4].height=8
ws['B5']='FILTERS'; ws['B5'].font=Font(name=F,bold=True,color=NAVY,size=11)
ws['D5']='Market'; ws['K5']='Year'
for a in ('D5','K5'): ws[a].font=Font(name=F,bold=True,color=GREY); ws[a].alignment=Alignment(horizontal='right')
ws.merge_cells('E5:G5'); ws.merge_cells('L5:M5')
ws['E5']='All'; ws['L5']='All'
for a in ('E5','L5'):
    ws[a].fill=fill('FFFF00'); ws[a].font=Font(name=F,bold=True,color='0000FF',size=11); ws[a].alignment=Alignment(horizontal='center')
for rg in ('E5:G5','L5:M5'):
    for row in ws[rg]:
        for c in row: c.border=box; c.fill=fill('FFFF00')
dvm=DataValidation(type='list',formula1='=Lists!$A$2:$A$7',allow_blank=False); dvy=DataValidation(type='list',formula1='=Lists!$B$2:$B$6',allow_blank=False)
ws.add_data_validation(dvm); ws.add_data_validation(dvy); dvm.add('E5'); dvy.add('L5')
ws['O5']='<- pick from the dropdowns; every KPI and table recalculates'; ws['O5'].font=Font(name=F,italic=True,size=9,color=GREY)
ws.row_dimensions[5].height=22; ws.row_dimensions[6].height=8

def card(r,c,label,formula,fmt,color,sub):
    for rr in range(r,r+4):
        for cc in range(c,c+6): ws.cell(rr,cc).fill=fill(WHITE)
    for cc in range(c,c+6): ws.cell(r,cc).fill=fill(color)
    ws.merge_cells(start_row=r+1,start_column=c,end_row=r+1,end_column=c+5)
    ws.merge_cells(start_row=r+2,start_column=c,end_row=r+2,end_column=c+5)
    ws.merge_cells(start_row=r+3,start_column=c,end_row=r+3,end_column=c+5)
    ws.cell(r,c).value=None
    x=ws.cell(r+1,c,label); x.font=Font(name=F,size=9,bold=True,color=GREY); x.alignment=Alignment(horizontal='center',vertical='bottom')
    y=ws.cell(r+2,c,formula); y.font=Font(name=F,size=22,bold=True,color=color); y.alignment=Alignment(horizontal='center',vertical='center'); y.number_format=fmt
    z=ws.cell(r+3,c,sub); z.font=Font(name=F,size=9,color=GREY); z.alignment=Alignment(horizontal='center',vertical='top'); 
    if isinstance(sub,str) and sub.startswith('='): z.number_format='General'
    ws.row_dimensions[r].height=5; ws.row_dimensions[r+1].height=18; ws.row_dimensions[r+2].height=34; ws.row_dimensions[r+3].height=18
# hidden KPI calc block (col AB+)
K={}
calc=[('sales','=SUMIFS(d_Sales,'+FIL+')'),('profit','=SUMIFS(d_Profit,'+FIL+')'),('lines','=COUNTIFS('+FIL+')'),('orders','=SUMIFS(d_NewOrd,'+FIL+')'),
('late','=COUNTIFS('+FIL+',d_Late,1)'),('adv','=COUNTIFS('+FIL+',d_Status,"Advance shipping")'),('ont','=COUNTIFS('+FIL+',d_Status,"Shipping on time")'),('canc','=COUNTIFS('+FIL+',d_Status,"Shipping canceled")'),
('real','=SUMIFS(d_Real,'+FIL+')'),('sched','=SUMIFS(d_Sched,'+FIL+')'),('loss','=COUNTIFS('+FIL+',d_Profit,"<0")'),('hirisk','=COUNTIFS('+FIL+',d_Risk,">=0.75")')]
ws['AB4']='KPI calculation block (helper)'; ws['AB4'].font=Font(name=F,bold=True)
for i,(k,f) in enumerate(calc):
    r=5+i; ws[f'AB{r}']=k; ws[f'AC{r}']=f; K[k]=f'$AC${r}'; ws[f'AC{r}'].font=Font(name=F); ws[f'AB{r}'].font=Font(name=F)
ws.column_dimensions['AB'].width=14; ws.column_dimensions['AC'].width=16
cards1=[('TOTAL SALES','='+K['sales'],'$#,##0,,"M"',BLUE,'="Across "&TEXT('+K['lines']+',"#,##0")&" order lines"'),
('TOTAL PROFIT','='+K['profit'],'$#,##0.00,,"M"',TEAL,'="Margin "&TEXT(IFERROR('+K['profit']+'/'+K['sales']+',0),"0.0%")'),
('UNIQUE ORDERS','='+K['orders'],'#,##0',PURPLE,'="Avg "&TEXT(IFERROR('+K['lines']+'/'+K['orders']+',0),"0.0")&" lines / order"'),
('AVG SALE / ORDER','=IFERROR('+K['sales']+'/'+K['orders']+',0)','$#,##0',ORANGE,'="Profit / order $"&TEXT(IFERROR('+K['profit']+'/'+K['orders']+',0),"0.00")')]
cards2=[('LATE DELIVERY RATE','=IFERROR('+K['late']+'/'+K['lines']+',0)','0.0%',RED,'=TEXT('+K['late']+',"#,##0")&" late lines"'),
('ON-TIME / EARLY','=IFERROR(('+K['adv']+'+'+K['ont']+')/'+K['lines']+',0)','0.0%',TEAL,'="Advance "&TEXT(IFERROR('+K['adv']+'/'+K['lines']+',0),"0%")&" | On time "&TEXT(IFERROR('+K['ont']+'/'+K['lines']+',0),"0%")'),
('AVG DELAY (DAYS)','=IFERROR(('+K['real']+'-'+K['sched']+')/'+K['lines']+',0)','0.00',ORANGE,'="Real "&TEXT(IFERROR('+K['real']+'/'+K['lines']+',0),"0.00")&" vs SLA "&TEXT(IFERROR('+K['sched']+'/'+K['lines']+',0),"0.00")'),
('LOSS-MAKING LINES','=IFERROR('+K['loss']+'/'+K['lines']+',0)','0.0%',RED,'=TEXT('+K['loss']+',"#,##0")&" lines  |  HIGH-risk lines "&TEXT('+K['hirisk']+',"#,##0")')]
for i,cd in enumerate(cards1): card(7,2+i*6,*cd)
ws.row_dimensions[11].height=8
for i,cd in enumerate(cards2): card(12,2+i*6,*cd)
ws.row_dimensions[16].height=10

def sec(r,text):
    ws.cell(r,2,text).font=Font(name=F,bold=True,size=13,color=NAVY)
def style_chart(ch,t,w,h):
    ch.title=t; ch.width=w; ch.height=h; ch.roundedCorners=False
    if ch.legend is not None: ch.legend.overlay=False; ch.legend.position='b'
    ch.title.overlay=False
    ch.graphical_properties=GraphicalProperties(solidFill=WHITE); ch.graphical_properties.line.solidFill='D5DDE8'
CW=12.4 # cm per 12 cols approx
# Chart 1: monthly orders + late %
sec(17,'Order volume & late-delivery trend')
c1=BarChart(); c1.type='col'
o=S['Orders_Trend']
c1.add_data(Reference(o,min_col=2,min_row=4,max_row=TL),titles_from_data=True); c1.set_categories(Reference(o,min_col=1,min_row=5,max_row=TL))
c1.series[0].graphicalProperties.solidFill=BLUE; c1.y_axis.title='Order lines'; c1.y_axis.majorGridlines=None
c2=LineChart(); c2.add_data(Reference(o,min_col=7,min_row=4,max_row=TL),titles_from_data=True); c2.y_axis.axId=200; c2.y_axis.title='Late %'; c2.y_axis.number_format='0%'; c2.y_axis.crosses='max'
c2.series[0].graphicalProperties.line.solidFill=RED; c2.series[0].graphicalProperties.line.width=28000; c2.series[0].smooth=True
c1.y_axis.delete=False; c1.x_axis.delete=False; c2.y_axis.delete=False; c1.x_axis.tickLblSkip=3
c1+=c2; style_chart(c1,'Monthly order lines (bars) vs late delivery % (line)',31.5,8.2); ws.add_chart(c1,'B18')
# Chart 2: late by mode
sec(35,'Shipping mode & delivery status')
dl=S['Delivery']
c3=BarChart(); c3.type='col'; c3.add_data(Reference(dl,min_col=4,min_row=4,max_row=8),titles_from_data=True); c3.set_categories(Reference(dl,min_col=1,min_row=5,max_row=8))
c3.series[0].graphicalProperties.solidFill=ORANGE; c3.y_axis.number_format='0%'; c3.y_axis.scaling.min=0; c3.y_axis.scaling.max=1; c3.legend=None
c3.dataLabels=DataLabelList(); c3.dataLabels.showVal=True; c3.dataLabels.showSerName=False; c3.dataLabels.showCatName=False; c3.dataLabels.showLegendKey=False; c3.y_axis.delete=False; c3.x_axis.delete=False
style_chart(c3,'Late delivery % by shipping mode',15.6,8.2); ws.add_chart(c3,'B36')
c4=DoughnutChart(); c4.add_data(Reference(dl,min_col=2,min_row=12,max_row=16),titles_from_data=True); c4.set_categories(Reference(dl,min_col=1,min_row=13,max_row=16)); c4.holeSize=55
from openpyxl.chart.series import DataPoint
for idx,colr in enumerate([RED,TEAL,BLUE,'94A3B8']):
    pt=DataPoint(idx=idx); pt.graphicalProperties.solidFill=colr; c4.series[0].dPt.append(pt)
c4.dataLabels=DataLabelList(); c4.dataLabels.showPercent=True; c4.dataLabels.showVal=False; c4.dataLabels.showCatName=False; c4.dataLabels.showSerName=False; c4.dataLabels.showLegendKey=False
style_chart(c4,'Delivery status mix',15.6,8.2); ws.add_chart(c4,'N36')
# Chart 3: category profit + region late
sec(53,'Profit leaders & regional delivery')
pr=S['Products']
c5=BarChart(); c5.type='bar'; c5.add_data(Reference(pr,min_col=4,min_row=4,max_row=14),titles_from_data=True); c5.set_categories(Reference(pr,min_col=1,min_row=5,max_row=14))
c5.series[0].graphicalProperties.solidFill=TEAL; c5.x_axis.scaling.orientation='maxMin'; c5.legend=None; c5.y_axis.number_format='$#,##0'; c5.y_axis.delete=False; c5.x_axis.delete=False
style_chart(c5,'Top 10 categories by profit ($)',15.6,9); ws.add_chart(c5,'B54')
rg=S['Regions']
c6=BarChart(); c6.type='bar'; c6.add_data(Reference(rg,min_col=4,min_row=4,max_row=14),titles_from_data=True); c6.set_categories(Reference(rg,min_col=1,min_row=5,max_row=14))
c6.series[0].graphicalProperties.solidFill=RED; c6.x_axis.scaling.orientation='maxMin'; c6.legend=None; c6.y_axis.number_format='0%'; c6.y_axis.scaling.min=0.4; c6.y_axis.scaling.max=0.65; c6.y_axis.delete=False; c6.x_axis.delete=False
style_chart(c6,'10 worst regions by late delivery %',15.6,9); ws.add_chart(c6,'N54')
# key takeaways box
for r in range(72,80):
    for c in range(1,NC+1): ws.cell(r,c).fill=fill(BG)
sec(72,'Key takeaways')
tk=['1. Shipping mode, not geography, drives lateness: First Class 95% late (SLA 1 day vs 2 actual), Second Class 77%, Standard 38%.','2. Regions differ by under 10 pts (49%-58%): fixing carrier SLAs beats region-specific fixes.','3. Profit is spread thin: ~10-11% margins; 18.7% of lines lose money - discount discipline matters.','4. ML model (AUC 0.79) flags high-risk orders at checkout. See Risk_Matrix for the scorer and Recommendations for 7 actions.']
for i,t in enumerate(tk):
    c=ws.cell(73+i,2,t); c.font=Font(name=F,size=10,color=NAVY)
ws.sheet_properties.tabColor=NAVY
wb.move_sheet('Dashboard',0)
wb.save('/mnt/user-data/outputs/SupplyChain_IQ_Dashboard.xlsx')
print('saved')
