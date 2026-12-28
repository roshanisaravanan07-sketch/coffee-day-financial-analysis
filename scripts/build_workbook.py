"""Builds the Coffee Day financial model. All analysis cells are live Excel formulas; only sourced data and assumptions are typed in."""
import sys, os
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from source_data import *
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.axis import ChartLines
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.drawing.line import LineProperties
from openpyxl.chart.text import RichText
from openpyxl.drawing.text import Paragraph,ParagraphProperties,CharacterProperties,RichTextProperties
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.utils import get_column_letter as L
assert not check(), check()
wb=Workbook()
F='Calibri'
HDR=PatternFill('solid',fgColor='1F4E78');SUB=PatternFill('solid',fgColor='DDEBF7');YEL=PatternFill('solid',fgColor='FFFF99')
thin=Side(style='thin',color='808080')
NUM='#,##0.00;(#,##0.00);"-"';PCT='0.0%;(0.0%);"-"';X='0.00"x";(0.00"x");"-"';INT='#,##0;(#,##0);"-"'
def ws_(name,title,note=None,widths=None):
    w=wb.create_sheet(name); w.sheet_view.showGridLines=False
    w['A1']=title; w['A1'].font=Font(name=F,size=14,bold=True,color='1F4E78')
    if note: w['A2']=note; w['A2'].font=Font(name=F,size=10,italic=True,color='595959')
    for c,x in (widths or {}).items(): w.column_dimensions[c].width=x
    return w
def put(w,ref,v,fmt=None,bold=False,color='000000',fill=None,wrap=False,al=None,size=11):
    c=w[ref]; c.value=v; c.font=Font(name=F,size=size,bold=bold,color=color)
    if fmt:c.number_format=fmt
    if fill:c.fill=fill
    if wrap or al:c.alignment=Alignment(wrap_text=wrap,vertical='top',horizontal=al)
    return c
def header(w,r,vals,c0=1):
    for i,v in enumerate(vals):
        c=w.cell(r,c0+i,v); c.font=Font(name=F,bold=True,color='FFFFFF'); c.fill=HDR
        c.alignment=Alignment(horizontal='left' if i==0 else 'center',vertical='center',wrap_text=True)
def section(w,r,t,n):
    for i in range(1,n+1): w.cell(r,i).fill=SUB
    put(w,f'A{r}',t,bold=True,fill=SUB)
def total(w,r,n):
    for i in range(1,n+1):
        c=w.cell(r,i); c.font=Font(name=F,bold=True,size=c.font.size or 11); c.border=Border(top=thin)
BLUE='0000FF';GREEN='007A33'
HC=[L(i) for i in range(3,12)]           # C..K = FY18..FY26
R={}                                      # R[sheet][key]=row
def data_row(w,sh,r,key,label,vals,fmt=NUM,note=None,color=BLUE):
    R.setdefault(sh,{})[key]=r; put(w,f'A{r}',label)
    if note: put(w,f'B{r}',note,size=9,color='7F7F7F')
    for c,v in zip(HC,vals):
        put(w,f'{c}{r}',v if v is not None else 'n/a',fmt,color=color if v is not None else '7F7F7F',al=None if v is not None else 'right')
def frow(w,sh,r,key,label,fn,fmt=NUM,note=None,tot=False,cols=HC,color='000000'):
    R.setdefault(sh,{})[key]=r; put(w,f'A{r}',label)
    if note: put(w,f'B{r}',note,size=9,color='7F7F7F')
    for i,c in enumerate(cols):
        v=fn(c,i); put(w,f'{c}{r}',v,fmt,color=color,al='right' if v=='n/a' else None)
    if tot: total(w,r,2+len(cols))
W3={'A':46,'B':34,**{c:12 for c in HC}}
URL={**{y:f'https://coffeeday.com/Stakeholders/Annual_Report/AnnualReport_20{y}CDEL.pdf' for y in('18','19','20','21','22','23')},**{y:f'https://coffeeday.com/Stakeholders/Annual_Report/CDEL_Annual_Report_20{y}.pdf' for y in('24','25','26')}}
import re as _re
def link(c,t):
    m=_re.search(r'AR ?(?:20\d\d-)?(\d\d)(?: PDF)? p(\d+)',str(t))
    if m: c.hyperlink=f'{URL[m[1]]}#page={m[2]}'; c.font=Font(name=F,size=c.font.size,color='0563C1',underline='single')
def src_row(w,r,s):
    put(w,f'A{r}','Source',size=9,color='7F7F7F')
    for c,t in zip(HC,s): link(put(w,f'{c}{r}',t,size=8,color='7F7F7F',wrap=True),t)
    w.row_dimensions[r].height=48
# ---------- Income statement
s='Income_Statement'; w=ws_(s,'Consolidated Income Statement (Rs crore)','As originally reported in each annual report. Blue = typed from filing, black = formula.',W3)
header(w,4,['Particulars','Notes']+Y); w.freeze_panes='C5'; r=5
def r_(sh,k,c): return f'{c}{R[sh][k]}'
def x_(sh,k,c): return f'{sh}!{c}{R[sh][k]}'
data_row(w,s,5,'rev','Revenue from operations',IS['rev'],note='FY20 onwards excludes discontinued businesses')
lab=dict(mat='Cost of materials consumed',logi='Cost of integrated logistics services',pur='Purchases of stock-in-trade',inv='Changes in inventories',emp='Employee benefits expense',oth='Other expenses')
for i,k in enumerate(lab): data_row(w,s,6+i,k,lab[k],IS[k],note={'logi':'Sical Logistics; left the group from March 2021','oth':'FY20 and FY23 include large write-offs'}.get(k))
frow(w,s,12,'ebitda','EBITDA (before other income & exceptionals)',lambda c,i:f'={c}5-SUM({c}6:{c}11)',tot=True)
data_row(w,s,13,'da','Depreciation and amortisation',IS['da'],note='Ind AS 116 (leases) adopted in FY20')
frow(w,s,14,'ebit','EBIT',lambda c,i:f'={c}12-{c}13',tot=True)
data_row(w,s,15,'oi','Other income',IS['oi']); data_row(w,s,16,'fin','Finance costs',IS['fin'],note='FY21-FY24 understated: interest not recorded')
frow(w,s,17,'pbe','Profit before exceptional items',lambda c,i:f'={c}14+{c}15-{c}16',tot=True)
data_row(w,s,18,'exc','Exceptional items',IS['exc'],note='FY20 Mindtree gain; FY24 impairments; FY26 loan settlements')
data_row(w,s,19,'assoc','Share of profit of associates / JVs',IS['assoc'])
frow(w,s,20,'pbt','Profit before tax',lambda c,i:f'=SUM({c}17:{c}19)',tot=True)
data_row(w,s,21,'ctax','Current tax',IS['ctax']); data_row(w,s,22,'dtax','Deferred tax',IS['dtax'])
data_row(w,s,23,'disc','Profit from discontinued operations',IS['disc'],note='FY20 includes the Global Village tech park sale')
frow(w,s,24,'pat','Profit / (loss) for the year',lambda c,i:f'={c}20-{c}21-{c}22+{c}23',tot=True)
data_row(w,s,25,'own','  of which owners of the company',OWN)
data_row(w,s,26,'patrep','PAT as printed in annual report',PAT,note='used in Checks')
src_row(w,28,SRC_IS)
put(w,'A30','NOT FULLY COMPARABLE: FY18-FY19 include Way2Wealth financial services and Global Village rentals, which were later shown as discontinued. On the restated basis FY19 revenue was Rs 3,568.91 crore (AR 2019-20 PDF p176). See the revenue bridge in Other_Data, section F.',size=9,color='595959')
# ---------- Balance sheet
s='Balance_Sheet'; w=ws_(s,'Consolidated Balance Sheet (Rs crore)','For FY18-FY20, current maturities of long-term debt and leases are moved out of "other financial liabilities" so that debt is comparable.',W3)
header(w,4,['Particulars','Notes']+Y); w.freeze_panes='C5'
al=dict(ppe='Property, plant & equipment (incl. right-of-use)',cwip='Capital work-in-progress',ip='Investment property',gw='Goodwill',intang='Other intangible assets',associ='Equity accounted investees',nci_inv='Non-current investments',ncfa='Other non-current financial assets',dta='Deferred tax assets',onca='Other non-current assets')
ac=dict(invt='Inventories',cinv='Current investments',tr='Trade receivables',cash='Cash and cash equivalents',bank='Other bank balances',loans='Loans',ocfa='Other current financial assets',oca='Other current & tax assets',hfs='Assets held for sale')
section(w,5,'ASSETS',11); r=6
for k,v in al.items(): data_row(w,s,r,k,v,BS_A[k],note={'onca':'includes Rs 275 cr Mumbai land advance','gw':'FY24: Rs 359 cr impairment'}.get(k)); r+=1
frow(w,s,r,'tnca','Total non-current assets',lambda c,i:f'=SUM({c}6:{c}15)',tot=True); r+=1; a=r
for k,v in ac.items(): data_row(w,s,r,k,v,BS_A[k],note={'loans':'almost entirely due from MACEL','ocfa':'almost entirely due from MACEL'}.get(k)); r+=1
frow(w,s,r,'tca','Total current assets',lambda c,i,a=a,b=r-1:f'=SUM({c}{a}:{c}{b})',tot=True); r+=1
frow(w,s,r,'ta','TOTAL ASSETS',lambda c,i:f"={r_(s,'tnca',c)}+{r_(s,'tca',c)}",tot=True); r+=1
section(w,r,'EQUITY AND LIABILITIES',11); r+=1; a=r
for k,v in dict(cap='Equity share capital',oeq='Other equity',nci='Non-controlling interests').items(): data_row(w,s,r,k,v,BS_E[k]); r+=1
frow(w,s,r,'teq','Total equity',lambda c,i,a=a,b=r-1:f'=SUM({c}{a}:{c}{b})',tot=True); r+=1; a=r
for k,v in dict(ncb='Non-current borrowings',ncl='Non-current lease liabilities',ncol='Other non-current liabilities').items(): data_row(w,s,r,k,v,BS_L[k]); r+=1
frow(w,s,r,'tncl','Total non-current liabilities',lambda c,i,a=a,b=r-1:f'=SUM({c}{a}:{c}{b})',tot=True); r+=1; a=r
for k,v in dict(cb='Current borrowings (incl. current maturities)',cl='Current lease liabilities',tp='Trade payables',ocfl='Other current financial liabilities',ctl='Current tax liabilities',ocl='Other current liabilities & provisions').items(): data_row(w,s,r,k,v,BS_L[k]); r+=1
frow(w,s,r,'tcl','Total current liabilities',lambda c,i,a=a,b=r-1:f'=SUM({c}{a}:{c}{b})',tot=True); r+=1
frow(w,s,r,'tel','TOTAL EQUITY AND LIABILITIES',lambda c,i:f"={r_(s,'teq',c)}+{r_(s,'tncl',c)}+{r_(s,'tcl',c)}",tot=True); r+=1
data_row(w,s,r,'tarep','Total assets as printed in annual report',TA,note='used in Checks'); r+=2
frow(w,s,r,'debt','Total borrowings (excl. leases)',lambda c,i:f"={r_(s,'ncb',c)}+{r_(s,'cb',c)}"); r+=1
frow(w,s,r,'ll','Total lease liabilities',lambda c,i:f"={r_(s,'ncl',c)}+{r_(s,'cl',c)}"); r+=1
frow(w,s,r,'nd','Net debt (borrowings less cash and bank)',lambda c,i:f"={r_(s,'debt',c)}-{r_(s,'cash',c)}-{r_(s,'bank',c)}",tot=True); r+=2
src_row(w,r,SRC_BS)
# ---------- Cash flow
s='Cash_Flow'; w=ws_(s,'Consolidated Cash Flow Statement (Rs crore)','Condensed from the filings. From FY23 the reports show purchase and sale of PPE as one net figure.',W3)
header(w,4,['Particulars','Notes']+Y); w.freeze_panes='C5'
data_row(w,s,5,'prewc','Operating cash flow before working capital',CF['prewc'])
frow(w,s,6,'wc','Changes in working capital',lambda c,i:f'={c}7-{c}5'); data_row(w,s,7,'cgo','Cash generated from operations',CF['cgo'])
data_row(w,s,8,'tax','Income taxes and exchange differences',CF['tax']); frow(w,s,9,'cfo','Net cash from operating activities (A)',lambda c,i:f'={c}7+{c}8',tot=True)
for i,(k,v,n) in enumerate([('capex','Purchase of PPE (net of sales from FY23)','FY20 disclosed only as a net inflow'),('ppes','Proceeds from PPE / investment property',None),('ipa','Purchase of investment property',None),('invs','Sale of investments / associates','FY20 Mindtree and Global Village; FY24 Rs 350 cr'),('rpl','Loans (given to) / recovered from related parties','MACEL'),('fd','Fixed deposits withdrawn / (placed)','FY26: Rs 227 cr released'),('intr','Interest received',None),('oinv','Other investing items',None)]): data_row(w,s,10+i,k,v,CF[k],note=n)
frow(w,s,18,'cfi','Net cash from investing activities (B)',lambda c,i:f'=SUM({c}10:{c}17)',tot=True)
for i,(k,v,n) in enumerate([('bpro','Proceeds from borrowings','FY23-FY24: overdraft reclassified as loan'),('brep','Repayment of borrowings',None),('intp','Interest paid',None),('lease','Lease payments',None),('ofin','Other financing items',None)]): data_row(w,s,19+i,k,v,CF[k],note=n)
frow(w,s,24,'cff','Net cash from financing activities (C)',lambda c,i:f'=SUM({c}19:{c}23)',tot=True)
frow(w,s,25,'net','Net change in cash (A+B+C)',lambda c,i:f'={c}9+{c}18+{c}24'); data_row(w,s,26,'opn','Opening cash (net of overdrafts)',CF['opn']); data_row(w,s,27,'adj','Discontinued / deconsolidated entities',CF['adj'])
frow(w,s,28,'clo','Closing cash (net of overdrafts)',lambda c,i:f'=SUM({c}25:{c}27)',tot=True); data_row(w,s,29,'clorep','Closing cash as printed in annual report',CLO,note='used in Checks')
frow(w,s,31,'fcf','Free cash flow (CFO less net capex)',lambda c,i:f'={c}9+{c}10+{c}11+{c}12',note='includes property sale proceeds',tot=True)
frow(w,s,32,'fcfl','Free cash flow after lease payments',lambda c,i:f'={c}31+{c}22')
src_row(w,34,SRC_CF)
# ---------- Other data
s='Other_Data'; w=ws_(s,'Notes, KPIs, Subsidiary and Standalone Data','Rs crore unless stated.',W3)
header(w,4,['Particulars','Source']+Y); w.freeze_panes='C5'; r=5
section(w,r,'A. Items from notes to accounts',11); r+=1
for k,v,n in [('macel','Due from MACEL on the balance sheet','RPT + CDGL notes; FY20 derived'),('maceltot','Due from MACEL incl. joint venture','AR notes; e.g. AR26 p187'),('landadv','Mumbai land advance (Mrs Vasanthi Hegde)','AR26 p142; FY19 land advances were Rs 415 cr in total'),('accint','Interest accrued on borrowings','AR notes on financial liabilities'),('unrec','Interest not recorded for the year','SEBI order 2 Mar 2026; auditor: AR22 p98'),('dtl','Deferred tax asset on tax losses','AR26 PDF p158'),('ult','Tax losses with no deferred tax asset','AR26 PDF p159'),('re','Retained earnings','Statement of changes in equity'),('macelrec','Recovered from MACEL through operations','CDGL notes on related parties'),('clm','Contingent liabilities','AR notes; e.g. AR26 p160')]:
    data_row(w,s,r,k,v,NOTES[k],note=n); r+=1
r+=1; section(w,r,'B. Operating KPIs (number)',11); r+=1
for k,v in dict(cafes='Cafes',cities='Cities',kiosks='Value Express kiosks',vend='Vending machines').items(): data_row(w,s,r,k,v,KPI[k],INT,'AR20 p32 to AR26 p43'); r+=1
r+=1; section(w,r,'C. Coffee Day Global (cafe & vending subsidiary, consolidated)',11); r+=1
for k,v in dict(rev='Revenue',fin='Finance costs',pat='Profit after tax',cfo='Operating cash flow',eq='Total equity',macel='Due from MACEL').items(): data_row(w,s,r,'g_'+k,v,CDGL[k]); r+=1
src_row(w,r,CDGL_SRC); r+=2
section(w,r,'D. Coffee Day Enterprises standalone (Rs million in filings, converted here)',11); r+=1
for k,v in dict(rev='Revenue',pat='Profit after tax',loans='Loans to group companies',bor='Borrowings',eq='Total equity').items():
    R[s]['s_'+k]=r; put(w,f'A{r}',v)
    for c,vv in zip(HC,SA[k]): put(w,f'{c}{r}',f'={vv}/10' if vv is not None else 'n/a',NUM,color=BLUE)
    r+=1
src_row(w,r,SA_SRC); r+=2
section(w,r,'E. Half-year results to 30 September 2026 (H1 FY27) - unaudited',11); r+=1
header(w,r,['Rs crore','Source: results filed 6 Nov 2026','H1 FY27','H1 FY26']); r+=1
for k,v,p,q in [('h_rev','Revenue',588.08,548.85),('h_mat','Cost of materials',277.55,279.29),('h_emp','Employee cost',88.99,76.83),('h_oth','Other expenses',140.25,128.81),('h_oi','Other income',13.85,9.01),('h_as','Share of associates',0.78,2.46),('h_exc','Exceptional items',47.44,34.98),('h_pbe','Profit before exceptional items',0.36,-29.84),('h_dt','Total tax expense',8.16,-0.01),('h_tp','Income tax paid in cash (cash flow statement)',2.21,1.72),('h_da','Depreciation',57.32,56.45),('h_fin','Finance costs',37.47,46.33),('h_pat','Profit after tax',40.42,7.60)]:
    R[s][k]=r; put(w,f'A{r}',v); put(w,f'C{r}',p,NUM,color=BLUE); put(w,f'D{r}',q,NUM,color=BLUE); r+=1
R[s]['h_e']=r; put(w,f'A{r}','EBITDA (excl. other income)',bold=True)
for c in 'CD': put(w,f'{c}{r}',f"={c}{R[s]['h_rev']}-{c}{R[s]['h_mat']}-{c}{R[s]['h_emp']}-{c}{R[s]['h_oth']}",NUM,bold=True)
r+=1; R[s]['h_m']=r; put(w,f'A{r}','EBITDA margin')
for c in 'CD': put(w,f'{c}{r}',f"={c}{r-1}/{c}{R[s]['h_rev']}",PCT)
r+=3; section(w,r,'F. Why revenue fell: business exits and operating change (Rs crore)',11); r+=1
header(w,r,['Step','Source','FY19 to FY20','FY20 to FY21','FY21 to FY22']); r+=1
R[s]['b0']=r
BR=[('Opening revenue as reported','Income_Statement',('=Income_Statement!D5','=Income_Statement!E5','=Income_Statement!F5')),
('Businesses reclassified as discontinued','AR20 PDF p176: FY19 restated to 3,568.91',('=3568.91-Income_Statement!D5',0,0)),
('Logistics (Sical): lower sales, then exit in March 2021','Segment notes: AR20 p244, AR21 p177, AR22 p178',('=958.98-1452.92','=387.08-958.98','=0-387.08')),
('Coffee business','Segment notes',('=1508.69-2024.73','=400.80-1508.69','=496.25-400.80')),
('Hospitality and others','Segment notes',('=(30.08+54.69)-(29.64+61.62)','=(25.43+40.11)-(30.08+54.69)','=(35.32+50.01)-(25.43+40.11)'))]
for l,n,v in BR:
    put(w,f'A{r}',l); put(w,f'B{r}',n,size=9,color='7F7F7F')
    for c,x in zip('CDE',v): put(w,f'{c}{r}',x,NUM,color=GREEN if 'Income' in str(x) and '-' not in str(x) else BLUE)
    r+=1
put(w,f'A{r}','Closing revenue as reported',bold=True)
for c in 'CDE': put(w,f'{c}{r}',f'=SUM({c}{r-5}:{c}{r-1})',NUM,bold=True)
total(w,r,5); R[s]['bend']=r; r+=1
put(w,f'A{r}','Share of the fall that came from the coffee business')
for c in 'CD': put(w,f'{c}{r}',f'={c}{r-3}/({c}{r-1}-{c}{r-6})',PCT)
R[s]['bshare']=r
IN,BA,CA,OD='Income_Statement','Balance_Sheet','Cash_Flow','Other_Data'
# ---------- Ratios
s='Ratios'; w=ws_(s,'Financial Ratio Analysis','12 main ratios, then supporting ratios. All are formulas on the statement sheets. Average balances are used for ROE, ROCE and asset turnover (closing balance for FY18).',{**W3,'B':44})
header(w,4,['Ratio','Formula']+Y); w.freeze_panes='C5'; r=5
def I(k,c):return x_(IN,k,c)
def B(k,c):return x_(BA,k,c)
def C(k,c):return x_(CA,k,c)
def O(k,c):return x_(OD,k,c)
def avg(k,c,i): return B(k,c) if i==0 else f"AVERAGE({B(k,HC[i-1])},{B(k,c)})"
groups=[('MAIN RATIOS: growth, profitability and returns',[
('g','Revenue growth','Change in revenue',lambda c,i:'n/a' if i==0 else f"={I('rev',c)}/{I('rev',HC[i-1])}-1",PCT),
('gm','Gross margin','(Revenue - materials, logistics, purchases, stock change) / Revenue',lambda c,i:f"=({I('rev',c)}-SUM({I('mat',c)}:{c}{R[IN]['inv']}))/{I('rev',c)}",PCT),
('em','EBITDA margin','EBITDA / Revenue',lambda c,i:f"={I('ebitda',c)}/{I('rev',c)}",PCT),
('nm','Net profit margin','PAT / Revenue',lambda c,i:f"={I('pat',c)}/{I('rev',c)}",PCT),
('roe','Return on equity','PAT / Average equity',lambda c,i:f"={I('pat',c)}/{avg('teq',c,i)}",PCT),
('roce','Return on capital employed','EBIT / Average (equity + borrowings + leases)',lambda c,i:f"={I('ebit',c)}/({avg('teq',c,i)}+{avg('debt',c,i)}+{avg('ll',c,i)})",PCT)]),
('MAIN RATIOS: liquidity, leverage, coverage and cash',[
('cr','Current ratio','Current assets / Current liabilities',lambda c,i:f"={B('tca',c)}/{B('tcl',c)}",X),
('qr','Adjusted quick ratio (excluding MACEL)','(Cash + bank + investments + trade receivables) / Current liabilities. Excludes MACEL',lambda c,i:f"=({B('cash',c)}+{B('bank',c)}+{B('cinv',c)}+{B('tr',c)})/{B('tcl',c)}",X),
('de','Debt to equity','Borrowings / Total equity',lambda c,i:f"={B('debt',c)}/{B('teq',c)}",X),
('dx','Debt to EBITDA','Borrowings / EBITDA; n.m. if EBITDA is negative',lambda c,i:f"=IF({I('ebitda',c)}>0,{B('debt',c)}/{I('ebitda',c)},\"n.m.\")",X),
('ic','Interest coverage','EBIT / Finance costs',lambda c,i:f"={I('ebit',c)}/{I('fin',c)}",X),
('cd','Operating cash flow / debt','Operating cash flow / Borrowings',lambda c,i:f"={C('cfo',c)}/{B('debt',c)}",PCT)]),
('SUPPORTING RATIOS: used only in the investigation and forecast',[
('eb','EBIT margin','EBIT / Revenue',lambda c,i:f"={I('ebit',c)}/{I('rev',c)}",PCT),
('at','Asset turnover','Revenue / Average total assets',lambda c,i:f"={I('rev',c)}/{avg('ta',c,i)}",X),
('cra','Current ratio excluding MACEL','(Current assets - MACEL) / Current liabilities',lambda c,i:'n/a' if i==0 else f"=({B('tca',c)}-{O('macel',c)})/{B('tcl',c)}",X),
('ir','Implied interest rate','Finance costs / Average borrowings (excl. leases)',lambda c,i:f"={I('fin',c)}/{avg('debt',c,i)}",PCT),
('invd','Inventory days (on materials)','Inventory / Materials x 365',lambda c,i:f"={B('invt',c)}/({I('mat',c)}+{I('pur',c)})*365",INT),
('trd','Receivable days','Receivables / Revenue x 365',lambda c,i:f"={B('tr',c)}/{I('rev',c)}*365",INT),
('cc','Cash conversion','Operating cash flow / EBITDA; n.m. if EBITDA is negative',lambda c,i:f"=IF({I('ebitda',c)}>0,{C('cfo',c)}/{I('ebitda',c)},\"n.m.\")",PCT),
('cl','Cash after leases and interest (Rs cr)','CFO excl. MACEL - lease payments - interest paid',lambda c,i:f"={C('cfo',c)}-{O('macelrec',c)}+{C('lease',c)}+{C('intp',c)}",NUM)])]
for g,items in groups:
    section(w,r,g,11); r+=1
    for k,l,n,fn,fm in items: frow(w,s,r,k,l,fn,fm,n); r+=1
    r+=1
RA='Ratios'
section(w,r,'What the ratios say',11); r+=1
for t in ['Before the crisis (FY18-FY19): EBITDA margin was a thin 13-16% while borrowings rose from Rs 5,049 cr to Rs 7,213 cr. EBIT covered interest only 1.03 times in FY18 and 0.62 times in FY19.',
'The crash (FY20-FY21): reported revenue fell 80% in two years, and coffee fell just as sharply, but about half of the rupee fall is business exits (Other_Data, section F). FY20 PAT came only from selling Mindtree and Global Village.',
'FY22-FY24 interest looks too low: the implied rate fell to about 2-5% because interest on disputed loans was not recognised. Profit in these years is overstated.',
'FY25-FY26: EBITDA margin is stable at about 12%, but EBIT still does not cover interest. FY26 profit is due to exceptional gains.',
'The reported current ratio of 3.5x is misleading. Excluding MACEL dues it is only about 0.17x.']:
    put(w,f'A{r}','- '+t); r+=1
# ---------- Distress
s='Distress'; w=ws_(s,"Altman Z''-Score: Reported vs Adjusted Balance Sheet Sensitivity","Z''-score = 6.56 X1 + 3.26 X2 + 6.72 X3 + 1.05 X4 (non-manufacturers). Cut-offs in the original model: 2.60 and 1.10. See the notes at the bottom.",{**W3,'B':44})
header(w,4,['Particulars','Formula']+Y); w.freeze_panes='C5'
section(w,5,"A. Reported score",11)
frow(w,s,6,'x1','X1 Working capital / Total assets',lambda c,i:f"=({B('tca',c)}-{B('tcl',c)})/{B('ta',c)}",'0.000')
frow(w,s,7,'x2','X2 Retained earnings / Total assets',lambda c,i:f"={O('re',c)}/{B('ta',c)}",'0.000')
frow(w,s,8,'x3','X3 EBIT / Total assets',lambda c,i:f"={I('ebit',c)}/{B('ta',c)}",'0.000')
frow(w,s,9,'x4','X4 Book equity / Total liabilities',lambda c,i:f"={B('teq',c)}/({B('ta',c)}-{B('teq',c)})",'0.000')
frow(w,s,10,'z',"Z''-score (reported)",lambda c,i:f'=6.56*{c}6+3.26*{c}7+6.72*{c}8+1.05*{c}9','0.00',tot=True)
zone=lambda q:lambda c,i:f'=IF(ISNUMBER({c}{q}),IF({c}{q}>2.6,"Above 2.60",IF({c}{q}>=1.1,"1.10-2.60","Below 1.10")),"n/a")'
frow(w,s,11,'zz','Range',zone(10))
section(w,13,"B. Adjusted sensitivity: MACEL dues removed",11)
nz=lambda f:lambda c,i:'n/a' if i==0 else f(c)
frow(w,s,14,'aa','Total assets excluding MACEL',nz(lambda c:f"={B('ta',c)}-{O('macel',c)}"))
frow(w,s,15,'ae','Total equity excluding MACEL',nz(lambda c:f"={B('teq',c)}-{O('macel',c)}"))
frow(w,s,16,'ax1','X1 adjusted',nz(lambda c:f"=({B('tca',c)}-{O('macel',c)}-{B('tcl',c)})/{c}14"),'0.000')
frow(w,s,17,'ax2','X2 adjusted',nz(lambda c:f"=({O('re',c)}-{O('macel',c)})/{c}14"),'0.000')
frow(w,s,18,'ax3','X3 adjusted',nz(lambda c:f"={I('ebit',c)}/{c}14"),'0.000')
frow(w,s,19,'ax4','X4 adjusted',nz(lambda c:f"={c}15/({B('ta',c)}-{B('teq',c)})"),'0.000')
frow(w,s,20,'az',"Z''-score (excluding MACEL)",nz(lambda c:f'=6.56*{c}16+3.26*{c}17+6.72*{c}18+1.05*{c}19'),'0.00',tot=True)
frow(w,s,21,'azz','Range',zone(20))
section(w,23,'C. Hidden weakness in net worth (Rs crore)',11)
frow(w,s,24,'n1','Reported equity',lambda c,i:f"={B('teq',c)}")
frow(w,s,25,'n2','Less: due from MACEL',nz(lambda c:f"=-{O('macel',c)}"))
frow(w,s,26,'n3','Equity excluding MACEL',nz(lambda c:f'={c}24+{c}25'),tot=True)
frow(w,s,27,'n4','Less: Mumbai land advance under dispute',lambda c,i:f"=-{O('landadv',c)}")
frow(w,s,28,'n5','Equity excluding MACEL and land advance',nz(lambda c:f'={c}26+{c}27'),tot=True)
frow(w,s,29,'n6','MACEL dues as % of reported equity',nz(lambda c:f"={O('macel',c)}/{c}24"),PCT)
section(w,31,'D. How FY26 debt reduction was funded (Rs crore)',11)
rows=[('Borrowings at 31 March 2025',f"={B('debt','J')}"),('Borrowings at 31 March 2026',f"={B('debt','K')}"),('Reduction in borrowings','=C32-C33'),('Borrowings repaid in cash',f"=-{C('brep','K')}"),('Reduction without cash (mainly waivers and shares sold by lenders)','=C34-C35'),('Fixed deposits released in the year',f"={C('fd','K')}"),('Cash after leases, interest and net capex',f"={C('cfo','K')}+{C('lease','K')}+{C('intp','K')}+{C('capex','K')}"),('Share of cash repayment funded by fixed deposits','=C37/C35')]
for i,(a,b) in enumerate(rows): put(w,f'A{32+i}',a); put(w,f'C{32+i}',b,PCT if i==7 else NUM)
section(w,41,'E. Where the FY26 reduction in borrowings came from (Rs crore)',11)
for i,(l,v,n_) in enumerate([('Paid in cash','=C35','AR26 PDF p111'),('Invoked shares sold by lenders','=55+16.4','AR26 PDF p149 (55.00) and p183 (16.40)'),('Lender waivers in named settlements','=78.55+35.43+18.58','AR26 PDF p149-150: SSG 78.55, Phoenix/Clix 18.58; Axis 35.43: H1 FY27 note 7'),('CDGL settlement (RARE) and other non-cash items','=307.99-C43-C44','Balance of the 307.99 non-cash change, AR26 PDF p147'),('Unallocated reconciliation adjustment (analyst-derived)','=C47-SUM(C42:C45)','Residual; not a separately disclosed transaction'),('Reduction in borrowings','=C34','Balance_Sheet')]):
    put(w,f'A{42+i}',l); c_=put(w,f'B{42+i}',n_,size=9,color='7F7F7F'); link(c_,n_); put(w,f'C{42+i}',v,NUM,color=BLUE if i in(1,2) else '000000')
total(w,47,3)
section(w,49,'F. Effect of interest that was not recorded (Rs crore)',11)
nr=lambda f:lambda c,i:'n/a' if i>6 else f(c)
frow(w,s,50,'u1','Profit before exceptional items, as reported',lambda c,i:f"={I('pbe',c)}")
frow(w,s,51,'u2','Less: interest not recorded',nr(lambda c:f"=-{O('unrec',c)}"),note='SEBI adjudication order, 2 March 2026')
frow(w,s,52,'u3','Profit before exceptional items after this interest',nr(lambda c:f'={c}50+{c}51'),tot=True)
frow(w,s,53,'u4','EBIT interest coverage after this interest',nr(lambda c:f"={I('ebit',c)}/({I('fin',c)}-{c}51)"),X)
put(w,'A55','Notes on the Z-score',bold=True)
for i,t in enumerate(['Method: MACEL dues are taken out of current assets, total assets, retained earnings and equity. Nothing else is changed.','This is a what-if sensitivity. The company has not written off the dues, and part of the money may be recovered.','A reported score above 2.60 does not mean that Coffee Day is financially safe. The accounts carry audit disclaimers and the score depends on one doubtful receivable.','The Z-score is one indicator. It is not a stand-alone prediction of insolvency.']): put(w,f'A{56+i}','- '+t)
DI='Distress'
# ---------- Timeline
s='Timeline'; w=ws_(s,'Company Background and Event Timeline',None,{'A':16,'B':74,'C':16,'D':54})
put(w,'A3','Coffee Day Enterprises Ltd (CDEL) is a listed holding company. Its main business is Coffee Day Global Ltd (CDGL), which runs the Cafe Coffee Day outlets and vending machines and earns about 98% of group revenue. The group also has a small resorts business (The Serai).',wrap=True); w.merge_cells('A3:D3'); w.row_dimensions[3].height=48
header(w,5,['Date','Event','Type','Source'])
TL=[('Nov 2015','IPO; shares listed on BSE and NSE','Business','AR 2017-18 PDF p153'),
('Sep 2017','Income Tax Department search on the company and subsidiaries (21-24 September)','Regulatory','AR 2017-18 PDF p218'),
('Mar 2019','Borrowings peak at about Rs 7,213 cr. Loans and advances given to MACEL in FY19 are Rs 2,227 cr, against Rs 725 cr in FY18','Warning sign','AR 2018-19 PDF p136, p219'),
('Apr-May 2019','Mindtree stake sold to Larsen & Toubro at Rs 980 per share','Asset sale','FY19 results filing, note 5'),
('Jul 2019','Founder V.G. Siddhartha dies; his letter dated 27 July says management and auditors did not know of his transactions','Crisis','AR 2019-20; press reports'),
('Mar 2020','First phase of Global Village tech park sale to Blackstone and Salarpuria Sattva closes; Rs 1,644 cr paid to lenders','Asset sale','Business Standard, 30 Mar 2020'),
('Jul 2020','Investigation report: MACEL owes subsidiaries Rs 3,535 cr, of which Rs 2,693 cr is after March 2019','Governance','AR 2019-20 PDF p99'),
('Nov 2020','New auditor Venkatesh & Co. issues a disclaimer of opinion for FY20','Audit','AR 2019-20 PDF p98-106'),
('Mar 2021','Insolvency process starts at Sical Logistics; it leaves the group','Restructuring','AR 2021-22 auditor report'),
('Jan 2023','SEBI order: Rs 26 cr penalty and direction to recover MACEL dues','Regulatory','AR 2022-23 PDF p185'),
('Feb 2023','CDGL board starts debt restructuring under the RBI framework','Restructuring','AR 2025-26 PDF p184'),
('FY24','Rs 350 cr received from sale of investments; goodwill of Rs 359 cr impaired','Asset sale','AR 2023-24 PDF p120; results note'),
('Aug 2024','NCLT Bengaluru admits insolvency plea by IDBI Trusteeship over a Rs 228 cr default; NCLAT stays it on 14 August','Crisis','AR 2024-25 PDF p11'),
('Feb 2025','NCLAT sets aside the insolvency proceedings (27 February)','Recovery','AR 2025-26 PDF p196'),
('Apr-Jul 2025','Debenture holders settled: Rs 28.9 cr + Rs 82.32 cr paid, Rs 55 cr from shares; Rs 50 cr more is contingent (June 2028)','Recovery','AR 2025-26 PDF p149'),
('Dec 2025-Feb 2026','Axis Bank dues settled for Rs 70 cr; gain of Rs 35.43 cr','Recovery','H1 FY27 results, note 7'),
('2 Mar 2026','SEBI adjudication order: Rs 489 cr of interest was not recorded in FY21-FY24. Penalties total Rs 38 lakh, including Rs 10 lakh on the company','Regulatory','SEBI order AK/RK/2025-26/32161-32170'),
('Mar 2026','FY26 PAT of Rs 210 cr, including Rs 238 cr of exceptional gains. Audit opinion is still a disclaimer','Recovery','AR 2025-26 PDF p95, p110'),
('Sep 2026','Kemfin Services settled for Rs 25 cr; Mangalore land sold with a gain of Rs 41.66 cr','Recovery','H1 FY27 results, notes 7 and 17'),
('5 Nov 2026','Securities Appellate Tribunal (SAT) sets aside the SEBI order of January 2023 and tells SEBI to investigate again within six months','Regulatory','H1 FY27 results, note 5; press'),
('Nov-Dec 2026','SEBI appoints a forensic auditor (25 Nov); company appeals to the Supreme Court (8 Dec)','Regulatory','Moneylife, Dec 2026')]
for i,t in enumerate(TL):
    for j,v in enumerate(t): link(put(w,f'{"ABCD"[j]}{6+i}',v,wrap=True),v if j==3 else '')
    w.row_dimensions[6+i].height=32
r=6+len(TL)+1; put(w,f'A{r}','Questions this project answers',bold=True)
for i,q in enumerate(['What were the first visible warning signs before July 2019?','Why did a company with a Rs 1,849 crore profit in FY20 remain in distress?','How much of the FY26 recovery is operating improvement and how much is one-off gains?','What is the company worth on its books if MACEL does not pay?','Can the business pay its remaining debt from its own cash flow by FY29?']): put(w,f'A{r+1+i}',f'{i+1}. {q}')
w.freeze_panes='A6'
# ---------- Red flags
s='Red_Flags'; w=ws_(s,'Financial Red-Flag Register','The "Fact" column is taken from filings. The "My interpretation" column is analysis, not a finding by any authority.',{'A':5,'B':9,'C':22,'D':58,'E':14,'F':50,'G':11,'H':32})
header(w,4,['#','Year','Area','Fact (documented)','Value (linked)','My interpretation','Severity','Source'])
RF=[('FY19','Related party','Current loans rose from Rs 137.37 cr to Rs 918.69 cr in the results published on 24 May 2019 (value = increase)',f"={B('loans','D')}-{B('loans','C')}",NUM,'Earliest warning visible to investors, two months before the crisis. It should have raised the question: loans to whom?','High','FY19 results; Balance_Sheet'),
('FY19','Related party','Loans and advances of Rs 2,226.80 cr given to MACEL in FY19 (FY18: Rs 724.63 cr)',2226.80,NUM,'The detail behind the jump in loans. Accounts were signed on 24 May 2019, but the annual report was not yet out when the crisis broke in July.','High','AR19 PDF p219'),
('FY19','Borrowing','Borrowings rose sharply in one year (value = increase, Rs cr)',f"={B('debt','D')}-{B('debt','C')}",NUM,'Debt grew much faster than profit, so it was not funding the operating business alone.','High','Balance_Sheet'),
('FY20','Earnings quality','Profit of Rs 1,848.51 cr after a loss before exceptional items (value, Rs cr)',f"={I('pbe','E')}",NUM,'Asset sales hid a large operating loss.','High','AR20 PDF p176'),
('FY20','Governance','Investigation found MACEL owed Rs 3,535 cr at 31 July 2019',3535,NUM,'Subsidiary money had gone to a promoter-linked company outside the listed group.','High','AR20 PDF p99'),
('FY20','Audit','First disclaimer of opinion. It has been repeated every year up to FY26',7,INT,'Seven years of disclaimers. No year since FY19 has assured numbers.','High','AR20 p98 to AR26 p95'),
('FY21','Operations','Cafes fell from 1,752 (FY19) to 572 (value = change)',f"={O('cafes','F')}-{O('cafes','D')}",INT,'COVID and lack of cash permanently reduced the network.','High','AR21 PDF p30'),
('FY21-24','Interest','Rs 489.49 cr of loan interest was not recorded over four years (SEBI order, March 2026)',489.49,NUM,'Losses were understated. FY24 profit before exceptional items of Rs 111 cr becomes a small loss.','High','SEBI order 2 Mar 2026; AR22 PDF p98'),
('FY23','Write-off','Rs 398.54 cr of advances written off, mainly dues from Sical',398.54,NUM,'Losses in group companies reached the parent two years late.','High','AR23 PDF p102, p151'),
('FY26','Net worth','MACEL dues are more than the whole reported equity (value = equity without MACEL, Rs cr)',f"={DI}!K26",NUM,'Going-concern argument rests on "positive net worth", which depends on one doubtful receivable.','High','AR26 PDF p109, p187'),
('FY26','Earnings quality','Loss before exceptional items (value, Rs cr) but reported profit of Rs 210 cr',f"={I('pbe','K')}",NUM,'The recovery is mostly from lenders accepting less, not from selling more coffee.','High','AR26 PDF p110'),
('FY26','Legal','Rs 275 cr advance for Mumbai land acquired by CIDCO; case pending',275,NUM,'Recovery depends on a court case by a related person.','Medium','AR26 PDF p142')]
for i,(y,ar,fa,v,fm,itp,sev,src) in enumerate(RF):
    rr=5+i
    for c,vv in zip('ABCDEFGH',(i+1,y,ar,fa,v,itp,sev,src)): link(put(w,f'{c}{rr}',vv,fm if c=='E' else None,wrap=True,color=BLUE if c=='E' and not isinstance(vv,str) else '000000'),vv if c=='H' else '')
    w.row_dimensions[rr].height=48
rng=f'G5:G{4+len(RF)}'
w.conditional_formatting.add(rng,CellIsRule(operator='equal',formula=['"High"'],fill=PatternFill('solid',bgColor='F8CBAD')))
w.conditional_formatting.add(rng,CellIsRule(operator='equal',formula=['"Medium"'],fill=PatternFill('solid',bgColor='FFE699')))
w.freeze_panes='A5'
# ---------- Half-year build of FY27
s='Half_Year_Build'; w=ws_(s,'FY27 Forecast = H1 Actual + H2 Forecast (Rs crore)','April to September 2026 is actual (unaudited results filed 6 November 2026). Only October 2026 to March 2027 is forecast. Yellow cells are inputs.',{'A':36,**{c:12 for c in 'BCDEFGHIJK'},'L':18,'M':70})
header(w,4,['','H1 FY26 actual','H2 FY26 (balance)','FY26 actual','H1 FY27 actual','H2 FY27 Base','H2 FY27 Downside','H2 FY27 Recovery','FY27 Base','FY27 Downside','FY27 Recovery','Basis','Reason for H2 assumption']); w.freeze_panes='B5'
section(w,5,'H2 assumptions (Downside and Recovery are my estimates)',13); q=R.setdefault(s,{})
HA=[('ig','Growth over H2 FY26',(.065,.01,.085),'H1 grew 7.1%. H2 Base is a little lower because H2 FY26 is a higher base than H1 FY26.','rev'),('imat','Materials % of revenue',(.48,.51,.47),'H1 actual 47.2%, H2 FY26 49.4%. Base allows for some rise in coffee cost.','mat'),('iemp','Employee cost % of revenue',(.15,.154,.148),'H1 actual 15.1%.','emp'),('ioth','Other expenses % of revenue',(.235,.245,.23),'H1 actual 23.8%. H2 FY26 included a Rs 14 cr impairment.','oth')]
for i,(k,l,v,why,ln) in enumerate(HA):
    rr=6+i; q[k]=rr; put(w,f'A{rr}',l); put(w,f'L{rr}','From actuals (Base)',size=10); put(w,f'M{rr}',why,size=9,color='595959')
    for c,x in zip('FGH',v): put(w,f'{c}{rr}',x,PCT,color=BLUE,fill=YEL)
section(w,11,'Result',13)
def hrow(rr,k,l,oc,fy,h2,tot=False):
    q[k]=rr; put(w,f'A{rr}',l)
    put(w,f'B{rr}',f"={OD}!D{R[OD][oc]}" if oc else f'=B12-B13-B14-B15',NUM,color=GREEN if oc else '000000'); put(w,f'D{rr}',fy,NUM,color=GREEN if oc else '000000'); put(w,f'C{rr}',f'=D{rr}-B{rr}',NUM)
    put(w,f'E{rr}',f"={OD}!C{R[OD][oc]}" if oc else '=E12-E13-E14-E15',NUM,color=GREEN if oc else '000000')
    for c,d_ in zip('FGH','IJK'): put(w,f'{c}{rr}',h2(c),NUM); put(w,f'{d_}{rr}',f'=$E{rr}+{c}{rr}',NUM)
    if tot: total(w,rr,11)
hrow(12,'rev','Revenue','h_rev',f"={I('rev','K')}",lambda c:f'=$C12*(1+{c}6)')
hrow(13,'mat','Materials','h_mat',f"={I('mat','K')}+{I('pur','K')}+{I('inv','K')}",lambda c:f'={c}12*{c}7')
hrow(14,'emp','Employee cost','h_emp',f"={I('emp','K')}",lambda c:f'={c}12*{c}8')
hrow(15,'oth','Other expenses','h_oth',f"={I('oth','K')}",lambda c:f'={c}12*{c}9')
hrow(16,'ebitda','EBITDA',None,'=D12-D13-D14-D15',lambda c:f'={c}12-{c}13-{c}14-{c}15',True)
for rr,k,l,fn in ((17,'em','EBITDA margin',lambda c:f'={c}16/{c}12'),(18,'mp','Materials % of revenue',lambda c:f'={c}13/{c}12')):
    q[k]=rr; put(w,f'A{rr}',l)
    for c in 'BCDEFGHIJK': put(w,f'{c}{rr}',fn(c),PCT)
q['gr']=19; put(w,'A19','Growth over same period last year')
for c,b in (('E','B'),('F','C'),('G','C'),('H','C'),('I','D'),('J','D'),('K','D')): put(w,f'{c}19',f'={c}12/${b}12-1',PCT)
HB=s
section(w,22,'Reconciliation: my EBITDA and the EBITDA published by the company (Rs crore)',13)
header(w,23,['','H1 FY26','','FY26','H1 FY27']); q['rc']=24
for i,(l,k_,ik) in enumerate([('Operating EBITDA (this project)',None,None),('Add: other income','h_oi','oi'),('Add: share of associates','h_as','assoc'),('EBITDA before exceptional items',None,None),('Add: exceptional items','h_exc','exc'),('EBITDA including exceptional items',None,None)]):
    rr=24+i; put(w,f'A{rr}',l,bold=i in(0,3,5))
    for c,oc in (('B','D'),('E','C')):
        put(w,f'{c}{rr}',f'={c}16' if i==0 else f'=SUM({c}24:{c}26)' if i==3 else f'={c}27+{c}28' if i==5 else f"={OD}!{oc}{R[OD][k_]}",NUM,bold=i in(0,3,5))
    put(w,f'D{rr}','=D16' if i==0 else '=SUM(D24:D26)' if i==3 else '=D27+D28' if i==5 else f"={I(ik,'K')}",NUM,bold=i in(0,3,5))
for rr,l,v in ((30,'Published by company, without one-time items (rounded)',(76,None,96)),(31,'Published by company, with one-time items (rounded)',(110,420,143))):
    put(w,f'A{rr}',l)
    for c,x in zip('BDE',v): put(w,f'{c}{rr}',x if x else 'n/a',INT,color=BLUE,al='right')
put(w,'A32','Growth in H1: operating EBITDA (this project)'); put(w,'E32','=E24/B24-1',PCT); put(w,'A33','Growth in H1: company measure without one-time items'); put(w,'E33','=E30/B30-1',PCT)
put(w,'A34','I use the narrower measure because other income and associates do not come from running cafes. The Rs 0.6 cr difference in H1 FY26 comes from rounding in the published figures. Source: H1 FY27 results, financial highlights page.',size=9,color='595959')
# ---------- Assumptions
s='Assumptions'; w=ws_(s,'Forecast Assumptions (FY27-FY29)','Yellow cells are inputs - change them and the whole model updates. FY27 growth and cost ratios (green) come from Half_Year_Build: H1 actual plus H2 forecast.',{'A':44,'B':13,'C':12,'D':12,'E':12,'F':12,'G':24,'H':90})
header(w,4,['Driver','Scenario','FY26 actual','FY27E','FY28E','FY29E','Basis','Reason'])
put(w,'A3','Basis: Reported = published by the company. From actuals = my reading of recent results. My estimate = no published figure. What-if = tests one possible event. No forecast here is a management target.',size=9,color='595959')
AC,ES,WI,RP='From actuals','My estimate','What-if','Reported'
BASIS={**{k:(AC,ES,ES) for k in('g','mat','emp','oth','cx','lp','id','rd','pd','ib')},**{k:(ES,ES,ES) for k in('oi','as','cp','la')},'rp':('FY27 reported, then est.',ES,ES),'ss':(WI,WI,WI),'mw':(WI,WI,WI),'ar':(WI,WI,WI),'tx':'Statutory rate, simplified','da':AC,'il':AC,'it':AC,'ex':RP,'ec':RP,'sp':RP,'si2':RP,'sg2':'Reported, timing assumed','mc':ES}
w.freeze_panes='A5'
K='K'
DR=[('g','Revenue growth',PCT,f"={I('rev',K)}/{I('rev','J')}-1",(.07,.06,.06),(.04,0,-.02),(.08,.09,.10),'FY27 = H1 actual + H2 forecast. Base stays near the H1 trend of 7.1%. Downside: cafe closures continue. Recovery: vending and same-store growth improve.'),
('mat','Materials cost % of revenue',PCT,f"=({I('mat',K)}+{I('pur',K)}+{I('inv',K)})/{I('rev',K)}",(.48,.48,.48),(.495,.51,.51),(.475,.465,.465),'H1 FY27 was 47.2%, FY26 50.2%, FY25 48.7%, FY24 43.1%. Depends on coffee prices.'),
('emp','Employee cost % of revenue',PCT,f"={I('emp',K)}/{I('rev',K)}",(.15,.15,.15),(.152,.158,.158),(.148,.143,.142),'H1 FY27 was 15.1% after the new labour codes.'),
('oth','Other expenses % of revenue',PCT,f"={I('oth',K)}/{I('rev',K)}",(.236,.234,.232),(.24,.248,.25),(.233,.226,.223),'H1 FY27 was 23.8%. Recovery takes EBITDA margin to 17%, about the FY24 level (16.5%), which has been achieved before.'),
('da','Depreciation % of opening PPE',PCT,f"={I('da',K)}/{B('ppe','J')}",(.33,.33,.33),(.33,.33,.33),(.33,.33,.33),'H1 FY27 annualised is 33% of opening PPE.'),
('oi','Other income (Rs cr)',NUM,f"={I('oi',K)}",(18,15,15),(16,12,10),(18,16,16),'FY26 included a Rs 10.24 cr write-back that will not repeat.'),
('as','Share of associates (Rs cr)',NUM,f"={I('assoc',K)}",(2,2,2),(0,0,0),(3,4,5),'H1 FY27 was Rs 0.78 cr.'),
('ib','Interest rate on borrowings',PCT,None,(.08,.08,.08),(.09,.095,.095),(.08,.08,.08),'About 8% reproduces the H1 FY27 finance cost. CDGL plan rate is 8.5% but some group loans carry no interest yet.'),
('il','Interest rate on leases',PCT,None,(.075,.075,.075),(.075,.075,.075),(.075,.075,.075),'Estimated from H1 FY27 finance costs.'),
('it','Interest on unpaid tax demands',PCT,None,(.06,.06,.06),(.06,.06,.06),(.06,.06,.06),'Tax liabilities rose Rs 4.59 cr in H1 FY27, which is about 6% a year.'),
('cp','Share of interest paid in cash',PCT,f"=-{C('intp',K)}/{I('fin',K)}",(.85,.95,1),(.75,.75,.75),(.9,1,1),'H1 FY27: Rs 15.62 cr paid. One lender (Rs 47.88 cr) is in dispute and unpaid.'),
('rp','Loan repayment (Rs cr)',NUM,f"=-{C('brep',K)}",(40,45,60),(40,25,25),(40,70,75),'FY27: Rs 25 cr paid to Kemfin and Rs 15 cr due to RARE by December 2026. FY28-29 are my estimates: the CDGL repayment plan has not been published.'),
('cx','Capital expenditure (Rs cr)',NUM,f"=-{C('capex',K)}",(44,40,42),(40,25,25),(44,60,70),'H1 FY27 was Rs 21.87 cr.'),
('la','New leases added (Rs cr)',NUM,None,(30,60,60),(20,30,30),(40,75,80),'Non-cash. Lower in FY27 because leases were ended in H1.'),
('lp','Lease payments (Rs cr)',NUM,f"=-{C('lease',K)}",(78,76,78),(78,72,68),(78,82,88),'H1 FY27 was Rs 38.93 cr.'),
('id','Inventory days (on materials)',INT,f"={B('invt',K)}/{I('mat',K)}*365",(26,26,26),(28,30,30),(25,23,22),'FY26 was 24 days; stock rose in H1 FY27.'),
('rd','Receivable days',INT,f"={B('tr',K)}/{I('rev',K)}*365",(19,19,19),(21,24,24),(18,17,16),'FY26 was 19 days.'),
('pd','Payable days (on materials)',INT,f"={B('tp',K)}/{I('mat',K)}*365",(28,28,28),(26,23,22),(29,30,30),'FY26 was 31 days. Downside: suppliers ask for faster payment.'),
('tx','Tax rate on forecast profit before tax',PCT,None,(.2517,)*3,(.2517,)*3,(.2517,)*3,'Simplified estimate: rate x positive profit before tax, paid in the same year. Tax losses carried forward are not modelled, so real tax may be lower. The reported deferred tax balance is kept, less the H1 FY27 tax not paid in cash. There is no detailed deferred tax forecast. Rate: section 115BAA (AR26 PDF p158).'),
('ex','Exceptional: land sale proceeds (Rs cr)',NUM,None,(44.89,0,0),(44.89,0,0),(44.89,0,0),'Actual H1 FY27 sale of Mangalore land.'),
('ec','Book value of land sold (Rs cr)',NUM,None,(3.23,0,0),(3.23,0,0),(3.23,0,0),'Proceeds Rs 44.89 cr less gain Rs 41.66 cr.'),
('sp','Loan principal waived on settlement (Rs cr)',NUM,None,(4.10,0,0),(4.10,0,0),(4.10,0,0),'Kemfin: loan Rs 29.10 cr settled for Rs 25 cr.'),
('si2','Accrued interest waived (Rs cr)',NUM,None,(1.68,0,0),(1.68,0,0),(1.68,0,0),'Kemfin total gain Rs 5.78 cr less principal part.'),
('sg2','Sical guarantee added to debt (Rs cr)',NUM,None,(0,41.67,0),(0,41.67,0),(0,41.67,0),'Invoked guarantee, not yet booked. Assumed booked when the CDGL plan is approved (AR26 p184).'),
('ss','Contingent payment to debenture holders (Rs cr)',NUM,None,(0,0,0),(0,0,0),(0,0,50),'Rs 50 cr due 30 June 2028 only if share price or EBITDA targets are met. Assumed only in Recovery.'),
('mw','MACEL dues written off (%)',PCT,None,(0,0,0),(0,1,0),(0,0,0),'Downside assumption only; the company has not written off the dues. Tests a full write-off in FY28. Non-cash: it lowers PAT and equity, but no money leaves.'),
('ar','Recovery of land advance (% of Rs 275 cr)',PCT,None,(0,0,0),(0,0,0),(0,0,.25),'Recovery only: part of the CIDCO case is settled.'),
('mc','Minimum cash balance (Rs cr)',NUM,None,(15,15,15),(15,15,15),(15,15,15),'About five days of revenue.')]
r=5
COMMON=('tx','da','il','it','ex','ec','sp','si2','sg2','mc')
DR=[x for x in DR if x[0] not in COMMON]+sorted([x for x in DR if x[0] in COMMON],key=lambda x:COMMON.index(x[0]))
R[s]={}
for k,l,fm,act,b,d,u,why in DR:
    R[s][k]=r
    if k in COMMON:
        if k==COMMON[0]: section(w,r,'Same in all scenarios',8); r+=1; R[s][k]=r
        put(w,f'A{r}',l,bold=True); put(w,f'B{r}','All'); put(w,f'G{r}',BASIS[k],size=10); put(w,f'H{r}',why,size=9,color='595959',wrap=k=='tx'); w.row_dimensions[r].height=38 if k=='tx' else None
        if act: put(w,f'C{r}',act,fm,color=GREEN)
        for c,x in zip('DEF',b): put(w,f'{c}{r}',x,fm,color=BLUE,fill=YEL)
        r+=1; continue
    for j,(sc,v) in enumerate((('Base',b),('Downside',d),('Recovery',u))):
        if j==0:
            put(w,f'A{r}',l,bold=True); put(w,f'H{r}',why,size=9,color='595959')
            if act: put(w,f'C{r}',act,fm,color=GREEN)
        put(w,f'B{r+j}',sc); put(w,f'G{r+j}',BASIS[k][j],size=10)
        for c,x in zip('DEF',v):
            if c=='D' and k in('g','mat','emp','oth'):
                hc='IJK'[j]; put(w,f'D{r+j}',f"={HB}!{hc}19" if k=='g' else f"={HB}!{hc}{R[HB][k]}/{HB}!{hc}12",fm,color=GREEN)
            else: put(w,f'{c}{r+j}',x,fm,color=BLUE,fill=YEL)
    r+=3
AS='Assumptions'
# ---------- Models
def model(name,title,idx):
    s=name; w=ws_(s,title,'Same formulas in all three model sheets; only the scenario number in C3 changes. FY26 is actual.',{'A':46,'B':34,'C':12,'D':12,'E':12,'F':12})
    put(w,'A3','Scenario number (1 Base, 2 Downside, 3 Recovery)'); put(w,'C3',idx,'0',color=BLUE)
    header(w,4,['Rs crore','How it is calculated','FY26A','FY27E','FY28E','FY29E']); w.freeze_panes='C5'
    def A(k,c):
        if k in COMMON: return f"{AS}!{c}{R[AS][k]}"
        return f"INDEX({AS}!{c}{R[AS][k]}:{c}{R[AS][k]+2},$C$3)"
    P={'D':'C','E':'D','F':'E'}; q=R.setdefault(s,{})
    def row(r,k,l,act,fn,fm=NUM,note=None,tot=False):
        assert k not in q,k; q[k]=r; put(w,f'A{r}',l)
        if note: put(w,f'B{r}',note,size=9,color='7F7F7F')
        if act is not None: put(w,f'C{r}',act,fm,color=GREEN if '!' in str(act) else '000000')
        for c in 'DEF': put(w,f'{c}{r}',fn(c,P[c]),fm)
        if tot: total(w,r,6)
    e=lambda k,c:f'{c}{q[k]}'
    section(w,5,'INCOME STATEMENT',6)
    row(6,'rev','Revenue',f"={I('rev',K)}",lambda c,p:f"={p}6*(1+{A('g',c)})",note='previous year x (1 + growth)')
    row(7,'mat','Materials',f"={I('mat',K)}+{I('pur',K)}+{I('inv',K)}",lambda c,p:f"={c}6*{A('mat',c)}")
    row(8,'emp','Employee cost',f"={I('emp',K)}",lambda c,p:f"={c}6*{A('emp',c)}")
    row(9,'oth','Other expenses',f"={I('oth',K)}",lambda c,p:f"={c}6*{A('oth',c)}")
    row(10,'ebitda','EBITDA','=C6-C7-C8-C9',lambda c,p:f'={c}6-{c}7-{c}8-{c}9',tot=True)
    row(11,'da','Depreciation',f"={I('da',K)}",lambda c,p:f"={A('da',c)}*{p}30")
    row(12,'ebit','EBIT','=C10-C11',lambda c,p:f'={c}10-{c}11',tot=True)
    row(13,'oi','Other income',f"={I('oi',K)}",lambda c,p:f"={A('oi',c)}")
    row(14,'ib','Interest on borrowings',None,lambda c,p:f"=({p}47+{p}48)*{A('ib',c)}",note='opening loans x rate')
    row(15,'il','Interest on leases',None,lambda c,p:f"={p}49*{A('il',c)}")
    row(16,'it','Interest on unpaid tax',None,lambda c,p:f"={p}52*{A('it',c)}")
    row(17,'fin','Total finance costs',f"={I('fin',K)}",lambda c,p:f'=SUM({c}14:{c}16)',tot=True)
    row(18,'pbe','Profit before exceptional items','=C12+C13-C17',lambda c,p:f'={c}12+{c}13-{c}17',tot=True)
    row(19,'as','Share of associates',f"={I('assoc',K)}",lambda c,p:f"={A('as',c)}")
    row(20,'exg','Exceptional items excl. MACEL',f"={I('exc',K)}",lambda c,p:f"={A('ex',c)}-{A('ec',c)}+{A('sp',c)}+{A('si2',c)}-{A('sg2',c)}-{A('ss',c)}",note='land gain, settlements, guarantee')
    row(21,'mw','MACEL write-off',0,lambda c,p:f"=-{p}40*{A('mw',c)}",note='Downside assumption; non-cash')
    row(22,'pbt','Profit before tax','=SUM(C18:C21)',lambda c,p:f'=SUM({c}18:{c}21)',tot=True)
    row(23,'dt','Tax expense: reported',f"={I('ctax',K)}+{I('dtax',K)}",lambda c,p:(f"={OD}!C{R[OD]['h_dt']}" if c=='D' else 0),note='FY26 full year; FY27 is H1 only')
    row(24,'ct','Tax expense: forecast',0,lambda c,p:f"=MAX(0,{c}94)*{A('tx',c)}",note='tax rate x forecast-period profit')
    row(25,'pat','Profit after tax','=C22-C23-C24',lambda c,p:f'={c}22-{c}23-{c}24',tot=True)
    section(w,28,'BALANCE SHEET',6)
    row(30,'ppe','PPE incl. right-of-use assets',f"={B('ppe',K)}",lambda c,p:f"={p}30+{A('cx',c)}+{A('la',c)}-{c}11",note='opening + capex + new leases - depreciation')
    row(31,'ip','Investment property',f"={B('ip',K)}",lambda c,p:f"={p}31-{A('ec',c)}")
    row(32,'assoc','Equity accounted investees',f"={B('associ',K)}",lambda c,p:f'={p}32+{c}19')
    row(33,'dta','Deferred tax assets',f"={B('dta',K)}",lambda c,p:f'={p}33-({c}95-{c}96)',note='falls by tax expensed but not paid')
    row(34,'onca','Other non-current assets',f"={B('cwip',K)}+{B('gw',K)}+{B('intang',K)}+{B('nci_inv',K)}+{B('ncfa',K)}+{B('onca',K)}",lambda c,p:f"={p}34-{A('ar',c)}*{O('landadv',K)}",note='includes land advance')
    row(35,'inv','Inventories',f"={B('invt',K)}",lambda c,p:f"={c}7*{A('id',c)}/365")
    row(36,'tr','Trade receivables',f"={B('tr',K)}",lambda c,p:f"={c}6*{A('rd',c)}/365")
    row(37,'cash','Cash and cash equivalents',f"={B('cash',K)}",lambda c,p:f'={c}82',note='from cash flow below')
    row(38,'bank','Other bank balances',f"={B('bank',K)}",lambda c,p:f'={p}38')
    row(39,'olo','Other loans, financial and current assets',f"={B('loans',K)}+{B('ocfa',K)}+{B('oca',K)}+{B('hfs',K)}+{B('cinv',K)}-{O('macel',K)}",lambda c,p:f'={p}39')
    row(40,'mac','Due from MACEL',f"={O('macel',K)}",lambda c,p:f'={p}40+{c}21')
    row(41,'ta','TOTAL ASSETS','=SUM(C30:C40)',lambda c,p:f'=SUM({c}30:{c}40)',tot=True)
    row(43,'eq','Total equity',f"={B('teq',K)}",lambda c,p:f'={p}43+{c}25')
    row(47,'debt','Existing borrowings',f"={B('debt',K)}",lambda c,p:f"={p}47-{A('rp',c)}-{A('sp',c)}+{A('sg2',c)}",note='opening - repaid - waived + guarantee')
    row(48,'gap','Assumed additional funding (unarranged)',0,lambda c,p:f'={p}48+{c}80')
    row(49,'ll','Lease liabilities',f"={B('ll',K)}",lambda c,p:f"={p}49+{A('la',c)}+{c}15-{A('lp',c)}")
    row(50,'tp','Trade payables',f"={B('tp',K)}",lambda c,p:f"={c}7*{A('pd',c)}/365")
    row(51,'ai','Accrued interest on borrowings',f"={O('accint',K)}",lambda c,p:f"={p}51+{c}14*(1-{A('cp',c)})-{A('si2',c)}")
    row(52,'tl','Tax liabilities (disputed demands)',f"={B('ctl',K)}",lambda c,p:f'={p}52+{c}16')
    row(53,'ol','Other liabilities',f"={B('ncol',K)}+{B('ocfl',K)}+{B('ocl',K)}-{O('accint',K)}",lambda c,p:f'={p}53')
    row(54,'tel','TOTAL EQUITY AND LIABILITIES','=C43+SUM(C47:C53)',lambda c,p:f'={c}43+SUM({c}47:{c}53)',tot=True)
    row(55,'chk','Balance check (should be zero)','=ROUND(C41-C54,2)',lambda c,p:f'=ROUND({c}41-{c}54,2)','0.00')
    section(w,57,'CASH FLOW STATEMENT',6)
    T=lambda r,k,l,fn,**kw:row(r,k,l,None,fn,**kw)
    T(58,'c1','Profit before tax',lambda c,p:f'={c}22'); T(59,'c2','Add: depreciation',lambda c,p:f'={c}11'); T(60,'c3','Add: finance costs',lambda c,p:f'={c}17')
    T(61,'c4','Less: associates, exceptionals, MACEL write-off',lambda c,p:f'=-({c}19+{c}20+{c}21)')
    T(62,'c5','(Increase) / decrease in inventories',lambda c,p:f'={p}35-{c}35'); T(63,'c6','(Increase) / decrease in receivables',lambda c,p:f'={p}36-{c}36'); T(64,'c7','Increase / (decrease) in payables',lambda c,p:f'={c}50-{p}50')
    T(65,'c8','Cash tax',lambda c,p:f'=-{c}96',note='cash paid, not the tax expense')
    row(66,'cfo','Operating cash flow',f"={C('cfo',K)}",lambda c,p:f'=SUM({c}58:{c}65)',tot=True)
    T(67,'v1','Capital expenditure',lambda c,p:f"=-{A('cx',c)}"); T(68,'v2','Land sale proceeds',lambda c,p:f"={A('ex',c)}"); T(69,'v3','Recovery of land advance',lambda c,p:f"={A('ar',c)}*{O('landadv',K)}")
    row(70,'cfi','Investing cash flow',f"={C('cfi',K)}",lambda c,p:f'=SUM({c}67:{c}69)',tot=True)
    T(71,'f1','Loan repayment',lambda c,p:f"=-{A('rp',c)}"); T(72,'f2','Contingent debenture payment',lambda c,p:f"=-{A('ss',c)}"); T(73,'f3','Interest paid on borrowings',lambda c,p:f"=-{c}14*{A('cp',c)}"); T(74,'f4','Lease payments',lambda c,p:f"=-{A('lp',c)}")
    row(75,'cff','Financing cash flow before additional funding',f"={C('cff',K)}",lambda c,p:f'=SUM({c}71:{c}74)',tot=True)
    T(77,'o','Opening cash',lambda c,p:f'={p}37'); T(78,'pre','Cash before additional funding',lambda c,p:f'={c}77+{c}66+{c}70+{c}75'); T(79,'mn','Minimum cash requirement',lambda c,p:f"={A('mc',c)}")
    T(80,'ng','External funding requirement (unarranged)',lambda c,p:f'=MAX(0,{c}79-{c}78)',note='not secured; no lender has agreed'); row(82,'cl','Closing cash assuming funding is secured','=C37',lambda c,p:f'={c}78+{c}80',tot=True)
    T(83,'nf','Closing cash without additional funding',lambda c,p:f'={c}82-{c}48')
    section(w,84,'KEY RATIOS',6)
    row(85,'em','EBITDA margin','=C10/C6',lambda c,p:f'={c}10/{c}6',PCT); row(86,'dx','Borrowings / EBITDA','=(C47+C48)/C10',lambda c,p:f'=({c}47+{c}48)/{c}10',X)
    row(87,'ic','Interest coverage (EBIT / finance costs)','=C12/C17',lambda c,p:f'={c}12/{c}17',X)
    row(88,'ds','Debt service coverage (DSCR)',f"=({C('cfo',K)}+{C('lease',K)}+{C('capex',K)})/-({C('brep',K)}+{C('intp',K)})",lambda c,p:f'=({c}66+{c}74+{c}67)/-({c}71+{c}72+{c}73)',X,note='(CFO - leases - capex) / (interest + repayment)')
    row(89,'aeq','Equity excluding MACEL dues','=C43-C40',lambda c,p:f'={c}43-{c}40')
    row(90,'cf','Cash available for lenders',f"={C('cfo',K)}+{C('lease',K)}+{C('capex',K)}",lambda c,p:f'={c}66+{c}74+{c}67',note='CFO - leases - capex')
    row(91,'td','Borrowings including assumed additional funding (unarranged)','=C47+C48',lambda c,p:f'={c}47+{c}48')
    section(w,93,'TAX',6)
    H=lambda k:f"{OD}!C{R[OD][k]}"
    row(94,'t1','Profit before tax in the forecast period',None,lambda c,p:(f"={c}22-({H('h_pbe')}+{H('h_as')}+{H('h_exc')})" if c=='D' else f'={c}22'),note='FY27: full year less H1 actual')
    row(95,'t9','Total tax expense','=C23+C24',lambda c,p:f'={c}23+{c}24',tot=True)
    row(96,'txp','Income tax paid in cash',f"=-{C('tax',K)}",lambda c,p:(f"={H('h_tp')}+{c}24" if c=='D' else f'={c}24'),note='FY27: H1 actual + forecast')
def _n(): pass
model('Model_Base','Three-Statement Model - Base Case',1); model('Model_Downside','Three-Statement Model - Downside Case',2); model('Model_Recovery','Three-Statement Model - Recovery Case',3)
MS=['Model_Base','Model_Downside','Model_Recovery']; SN=['Base','Downside','Recovery']
# ---------- Scenarios
s='Scenarios'; w=ws_(s,'Scenario Comparison (Rs crore)','BEFORE turnaround actions. The effect of the turnaround plan is shown separately in the Turnaround sheet.',{'A':52,'B':14,**{c:12 for c in 'CDEF'}})
q=R.setdefault(s,{})
section(w,4,'FY29 AT A GLANCE',6); header(w,5,['Rs crore','','FY26 actual','Base','Downside','Recovery'])
for i,(l,k,fm) in enumerate([('Revenue','rev',NUM),('EBITDA','ebitda',NUM),('EBITDA margin','em',PCT),('Profit after tax','pat',NUM),('Cash available for lenders','cf',NUM),('Loan payments due (interest + repayment)','pay',NUM),('DSCR (below 1.0x = cannot pay from operations)','ds',X),('External funding requirement by FY29 (unarranged)','gap',NUM),('Equity excluding MACEL','aeq',NUM)]):
    if k=='pay':
        put(w,f'A{6+i}',l); put(w,f'C{6+i}',f"=-({C('brep',K)}+{C('intp',K)})",fm,color=GREEN)
        for c,m_ in zip('DEF',MS): put(w,f'{c}{6+i}','=-('+'+'.join(f'{m_}!F{R[m_][x]}' for x in('f1','f2','f3'))+')',fm,color=GREEN)
        continue
    put(w,f'A{6+i}',l,bold=k in('ebitda','ds','gap')); put(w,f'C{6+i}',f"=Model_Base!C{R['Model_Base'][k]}",fm,color=GREEN)
    for c,m_ in zip('DEF',MS): put(w,f'{c}{6+i}',f'={m_}!F{R[m_][k]}',fm,color=GREEN)
for i,t in enumerate(['Base: sales grow about 6% a year and coffee cost stays near the H1 FY27 level.','Downside: sales stop growing, coffee cost rises to 51% of revenue, and MACEL dues are written off in FY28.','Recovery: sales grow 8-10% and margin returns to about the FY24 level. DSCR is below Base only because much more debt is repaid (explained below).','External funding requirement = cash needed to keep the Rs 15 cr minimum. It is unarranged: no lender has agreed. The model adds it as debt only so that the balance sheet works.']): put(w,f'A{16+i}',t,size=10,color='595959')
r=21
for k,l,fm in [('rev','Revenue',NUM),('ebitda','EBITDA',NUM),('em','EBITDA margin',PCT),('pbe','Profit before exceptional items',NUM),('pat','Profit after tax',NUM),('cf','Cash available for lenders',NUM),('gap','Cumulative external funding requirement (unarranged)',NUM),('nf','Closing cash without additional funding',NUM),('td','Borrowings including assumed additional funding (unarranged)',NUM),('ic','Interest coverage',X),('ds','DSCR',X),('eq','Total equity (reported basis)',NUM),('aeq','Equity excluding MACEL',NUM)]:
    header(w,r,[l,'Scenario','FY26A','FY27E','FY28E','FY29E']); q[k]=r+1
    for j,(m,n) in enumerate(zip(MS,SN)):
        put(w,f'B{r+1+j}',n)
        for c in ('DEF' if k=='nf' else 'CDEF'): put(w,f'{c}{r+1+j}',f'={m}!{c}{R[m][k]}',fm,color=GREEN)
    r+=5
# ---------- Sensitivity
ml=lambda sc,k,c:f"=Model_{sc}!{c}{R['Model_'+sc][k]}"
section(w,r+1,'Why Recovery has a lower FY29 DSCR than Base',6); header(w,r+2,['FY29, Rs crore','','Base','Recovery']); q['w0']=r+3
WY=[('Cash available for lenders','cf',1),('Loan repayment','f1',-1),('Conditional debenture payment','f2',-1),('Interest paid','f3',-1)]
for i,(l,k,sg_) in enumerate(WY):
    put(w,f'A{r+3+i}',l)
    for c,sc in (('C','Base'),('D','Recovery')): put(w,f'{c}{r+3+i}',ml(sc,k,'F').replace('=','=-') if sg_<0 else ml(sc,k,'F'),NUM,color=GREEN)
z_=r+3; put(w,f'A{z_+4}','DSCR (as shown above)',bold=True); put(w,f'A{z_+5}','DSCR if Recovery repaid only the Base amount')
for c in 'CD': put(w,f'{c}{z_+4}',f'={c}{z_}/SUM({c}{z_+1}:{c}{z_+3})',X,bold=True)
put(w,f'C{z_+5}',f'=C{z_+4}',X); put(w,f'D{z_+5}',f'=D{z_}/(C{z_+1}+C{z_+2}+D{z_+3})',X)
put(w,f'A{z_+6}',f'="Recovery has more cash (Rs "&TEXT(D{z_},"0.0")&" cr against "&TEXT(C{z_},"0.0")&" cr), but it repays Rs "&TEXT(D{z_+1}+D{z_+2},"0")&" cr of debt against Rs "&TEXT(C{z_+1}+C{z_+2},"0")&" cr. On the same repayments, Recovery is stronger."',size=10,color='595959')
put(w,f'A{z_+7}','The Rs 50 cr is payable on 30 June 2028 (FY29) only if share price or EBITDA targets are met. I assume they are met in Recovery and not in Base.',size=10,color='595959')
r=z_+8
section(w,r+1,'Downside assumption: MACEL write-off in FY28 (non-cash)',6); header(w,r+2,['Rs crore','','FY27E','FY28E','FY29E']); q['d0']=r+3
for i,(l,k,b_) in enumerate([('Profit before exceptional items','pbe',1),('Share of associates','as',0),('Other exceptional items','exg',0),('MACEL write-off (non-cash)','mw',0),('Profit before tax','pbt',1),('PAT (reported)','pat',1)]):
    put(w,f'A{r+3+i}',l,bold=bool(b_))
    for c,mm in zip('CDE','DEF'): put(w,f'{c}{r+3+i}',ml('Downside',k,mm),NUM,bold=bool(b_),color=GREEN)
z_=r+3; put(w,f'A{z_+6}','PAT before the MACEL write-off')
for c in 'CDE': put(w,f'{c}{z_+6}',f'={c}{z_+5}-{c}{z_+3}',NUM)
put(w,f'A{z_+7}','Cash effect of the write-off')
for c in 'CDE': put(w,f'{c}{z_+7}',0,NUM)
put(w,f'A{z_+8}','Total equity (after the write-off)',bold=True); put(w,f'A{z_+9}','Total equity if there were no write-off')
for c,mm in zip('CDE','DEF'): put(w,f'{c}{z_+8}',ml('Downside','eq',mm),NUM,bold=True,color=GREEN); put(w,f'{c}{z_+9}',f'={c}{z_+8}-SUM($C{z_+3}:{c}{z_+3})',NUM)
put(w,f'A{z_+10}',f'="This is my what-if, not a company decision. It cuts FY28 PAT and equity by Rs "&TEXT(-D{z_+3},"#,##0.00")&" cr and removes the receivable from assets."',size=10,color='C00000')
put(w,f'A{z_+11}','It is an accounting entry. No cash leaves, so cash, borrowings, DSCR and the funding requirement do not change.',size=10,color='C00000')
r=z_+12
section(w,r+1,'Illustrative sensitivity (Base case, FY29)',6); SR=r+3
MB='Model_Base'; m=lambda k,c='F':f'{MB}!{c}{R[MB][k]}'
def grid(r0,title,rl,cl,rv,cv,fn,fm,rf,cf):
    put(w,f'A{r0}',title,bold=True); put(w,f'A{r0+1}',f'Rows: {rl}. Columns: {cl}.',size=9,color='595959')
    header(w,r0+2,['']+[None]*len(cv))
    for j,v in enumerate(cv): put(w,f'{L(2+j)}{r0+2}',v,cf,bold=True,color=BLUE,fill=YEL,al='center')
    for i,v in enumerate(rv):
        put(w,f'A{r0+3+i}',v,rf,bold=True,color=BLUE,fill=YEL,al='center')
        for j in range(len(cv)): put(w,f'{L(2+j)}{r0+3+i}',fn(f'$A{r0+3+i}',f'{L(2+j)}${r0+2}'),fm,al='center')
grid(SR,'1. Illustrative EBITDA sensitivity (Rs cr): revenue growth vs EBITDA margin','average revenue growth FY27-FY29','FY29 EBITDA margin',(0,.03,.06,.09,.12),(.08,.11,.14,.17,.20),lambda a,b:f'={MB}!$C${R[MB]["rev"]}*(1+{a})^3*{b}',INT,'0.0%',PCT)
grid(SR+10,'2. Illustrative DSCR sensitivity: loan repayment vs EBITDA margin','FY29 loan repayment (Rs cr)','FY29 EBITDA margin',(20,40,60,90,120),(.08,.11,.14,.17,.20),lambda a,b:f'=({m("cf")}+{m("rev")}*({b}-{m("em")}))/({a}-{m("f3")})',X,INT,PCT)
put(w,f'A{SR+19}','These tables are quick calculations. They do not rerun the full model or its tax.',size=10,color='C00000')
w.freeze_panes='A4'
# ---------- Turnaround
s='Turnaround'; w=ws_(s,'Turnaround Strategy - Quantified','Actions 1-4 are the plan. Items a-d only raise one-time cash for action 4. Yellow cells are my targets, not management targets, measured on the Base case for FY29.',{'A':5,'B':44,'C':13,'D':16,'E':16,'F':16,'G':20,'H':62})
header(w,4,['#','Action','Target','FY29 EBITDA (Rs cr)','Yearly cash (Rs cr)','One-time cash (Rs cr)','Basis','Why / evidence'])
TR=[('Reduce materials cost (percentage points of revenue)',.015,PCT,f'=C5*{m("rev")}','=D5',0,'Materials rose from 43.1% of revenue (FY24) to 50.2% (FY26). Coffee contracts, menu mix and wastage control.'),
('Reduce other expenses (percentage points of revenue)',.01,PCT,f'=C6*{m("rev")}','=D6',0,'Transport, sub-contracting and power are the largest items (AR26 p157).'),
('Renegotiate or exit leases (% of lease payments)',.10,PCT,0,f'=-C7*{m("f4")}',0,'Leases cost Rs 81 cr in FY26, almost half of operating cash flow.'),
('Settle Prudent ARC loans (Rs 151.34 cr) at a discount',.25,PCT,0,f"=$C$14*{AS}!F{R[AS]['ib']}",f'=-$C$14*(1-C8)','Recent lender settlements were done below book value. See the funding bridge below. Interest saving uses the model rate.'),
('Reduce inventory days',3,INT,0,0,f'=C9*{m("mat")}/365','Inventory days increased in H1 FY27.'),
('Reduce receivable days',2,INT,0,0,f'=C10*{m("rev")}/365','Vending customers are companies; monthly billing discipline.'),
('Sell non-core investment property (% of book value)',1,PCT,0,0,f'=C11*{m("ip")}','Land sold in H1 FY27 fetched about 14 times its book value.'),
('Recover land advance (% of Rs 275 cr)',.25,PCT,0,0,f"=C12*{O('landadv',K)}",'Settle the CIDCO case instead of waiting for full compensation.')]
for i,(a,t,fm,e1,y1,o1,why) in enumerate(TR):
    rr=5+i
    for c,v,f in (('A',str(i+1) if i<4 else 'abcd'[i-4],None),('B',a,None),('C',t,fm),('D',e1,NUM),('E',y1,NUM),('F',o1,NUM),('G','What-if' if i==7 else 'My target',None),('H',why,None)): put(w,f'{c}{rr}',v,f,wrap=True,color=BLUE if c=='C' else '000000',fill=YEL if c=='C' else None)
    w.row_dimensions[rr].height=34
put(w,'B13','Total impact',bold=True)
for c in 'DEF': put(w,f'{c}13',f'=SUM({c}5:{c}12)',NUM,bold=True)
total(w,13,8)
put(w,'B14','Prudent ARC loan balance (Rs cr)'); put(w,'C14',151.34,NUM,color=BLUE,fill=YEL); put(w,'G14','Reported'); put(w,'H14','127.93 + 23.41, AR26 note 23A (PDF p149, p151). Used in action 4.',size=9,color='595959')
w.freeze_panes='A5'
section(w,15,'Base case FY29: before and after turnaround actions',8); header(w,16,['','Measure','Before turnaround','After, before tax','Change','After, savings taxed'])
AF=[('EBITDA (Rs cr)',f'={m("ebitda")}','=C17+D13',NUM),('EBITDA margin',f'={m("em")}',f'=D17/{m("rev")}',PCT),('Cash available for lenders (Rs cr)',f'={m("cf")}','=C19+SUM(E5:E7)',NUM),('Interest and repayment due (Rs cr)',f'=-({m("f1")}+{m("f2")}+{m("f3")})','=C20-E8',NUM),('DSCR','=C19/C20','=D19/D20',X),('Borrowings (Rs cr)',f'={m("debt")}+{m("gap")}','=C22-$C$14',NUM),('Borrowings / EBITDA','=C22/C17','=D22/D17',X)]
for i,(a,b,c_,fm) in enumerate(AF):
    rr=17+i; put(w,f'B{rr}',a); put(w,f'C{rr}',b,fm); put(w,f'D{rr}',c_,fm); put(w,f'E{rr}',f'=D{rr}-C{rr}',fm)
put(w,'F19',f'=D19-E13*{AS}!F{R[AS]["tx"]}',NUM); put(w,'F20','=D20',NUM); put(w,'F21','=F19/F20',X,bold=True,fill=SUB)
for c in 'CD': w[f'{c}21'].font=Font(name=F,size=11,bold=True)
put(w,'B24','="CONDITIONAL. Use the after-tax "&TEXT(F21,"0.00")&"x as the main result. It needs the loan settlement and every target, and part of the money is not arranged."',size=10,color='C00000')
section(w,25,'Order of priority for cash',8)
for i,t in enumerate(['Keep cafes and vending running: rent, salaries, coffee purchases and maintenance capex.','Pay interest on the CDGL restructuring plan on time, so lenders sign the final documents.','Use money from asset sales only for discounted loan settlements.','Assess and record an expected credit loss on MACEL dues. It uses no cash and removes one reason for the audit disclaimer, but does not by itself lead to a clean opinion.','Open new cafes only after DSCR is above 1.2x for two years.']): put(w,f'A{26+i}',i+1); put(w,f'B{26+i}',t)
section(w,33,'DSCR bridge: what moves Base FY29 DSCR',8); header(w,34,['','Step','Cash available','Payments due','DSCR','Change'])
BD=[('Before turnaround actions','=C19','=C20'),('Lower materials cost','=C35+E5','=D35'),('Lower other expenses','=C36+E6','=D36'),('Lower lease payments','=C37+E7','=D37'),('Interest saved after loan settlement (before tax)','=C38','=D38-E8')]
for i,(l,a_,b_) in enumerate(BD):
    rr=35+i; put(w,f'B{rr}',l); put(w,f'C{rr}',a_,NUM); put(w,f'D{rr}',b_,NUM); put(w,f'E{rr}',f'=C{rr}/D{rr}',X)
    if i: put(w,f'F{rr}',f'=E{rr}-E{rr-1}',X)
total(w,39,6)
put(w,'B40','After tax on the savings',bold=True); put(w,'C40','=F19',NUM,bold=True); put(w,'D40','=F20',NUM,bold=True); put(w,'E40','=C40/D40',X,bold=True); put(w,'F40','=E40-E39',X)
section(w,41,'Funding bridge: CONDITIONAL one-time cash for the loan settlement (Rs crore)',8); header(w,42,['','Item','With land advance','Without land advance','Status','Depends on'])
FB=[('Cash needed to settle the Prudent ARC loans','=F8','=F8'),('Conditional: sale of investment property','=F11','=F11'),('Conditional: inventory and receivable release','=F9+F10','=F9+F10'),('Conditional: recovery of land advance','=F12',0),('Remaining funding shortfall','=SUM(C43:C46)','=SUM(D43:D46)')]
for i,(l,a_,b_) in enumerate(FB): put(w,f'B{43+i}',l); put(w,f'C{43+i}',a_,NUM); put(w,f'D{43+i}',b_,NUM)
for rr,t in ((43,'A new deal with the lender. These loans are now in the CDGL restructuring plan at 8.5%, with no discount.'),(44,'Finding a buyer at book value. Reported book value was Rs 23.60 cr at September 2026.'),(45,'Tighter stock and collections without supply problems.'),(46,'The result of the CIDCO land case. The auditors cannot confirm recovery.'),(47,'Missing even if every conditional item succeeds.')): put(w,f'F{rr}',t,size=10,color='595959'); put(w,f'E{rr}',{43:'Not agreed',47:'Not arranged'}.get(rr,'Conditional'),size=10)
total(w,47,4)
for c in 'BCD': w[f'{c}47'].fill=PatternFill('solid',fgColor='F8CBAD')
put(w,'B48','Confirmed funding so far'); put(w,'C48',0,NUM,color=BLUE); put(w,'D48',0,NUM,color=BLUE); put(w,'E48','None published',size=10)
put(w,'B49','="YEARLY savings are separate: Rs "&TEXT(E13,"0.0")&" cr a year before tax, if every target is met. They build up over time and cannot pay for the settlement on day one."',size=9,color='595959')
put(w,'B50',f'="LAND ADVANCE: "&TEXT(C12,"0%")&" x Rs "&TEXT({O('landadv',K)},"0")&" cr = Rs "&TEXT(F12,"0.00")&" cr. The "&TEXT(C12,"0%")&" is my what-if. No published figure supports it."',size=9,color='595959')
put(w,'B51','CIDCO acquired the land and offered other land. A court claim asks for money instead. The auditors cannot say if the advance will be recovered, so I also show the result without it.',size=9,color='595959')
# ---------- Checks
s='Checks'; w=ws_(s,'Model Checks','Arithmetic and link checks should say OK.',{'A':60,**{c:11 for c in 'BCDEGHIJKL'},'F':20})
header(w,4,['Historical checks (difference, Rs cr)']+Y+['Result'])
for i,(l,fn) in enumerate([('PAT calculated vs annual report',lambda c:f"={I('pat',c)}-{I('patrep',c)}"),('Total assets calculated vs annual report',lambda c:f"={B('ta',c)}-{B('tarep',c)}"),('Balance sheet balances',lambda c:f"={B('ta',c)}-{B('tel',c)}"),('Closing cash calculated vs annual report',lambda c:f"={C('clo',c)}-{C('clorep',c)}")]):
    rr=5+i; put(w,f'A{rr}',l)
    for j,c in enumerate(HC): put(w,f'{L(2+j)}{rr}',fn(c),'0.00;-0.00;0.00')
    put(w,f'K{rr}',f'=IF(SUMPRODUCT(--(ABS(B{rr}:J{rr})>0.05))=0,"OK","ERROR")',bold=True)
header(w,11,['Forecast checks','FY26','FY27','FY28','FY29','Result'])
rr=12
for m_ in MS:
    put(w,f'A{rr}',f'{m_}: balance sheet balances')
    for j,c in enumerate('CDEF'): put(w,f'{L(2+j)}{rr}',f'={m_}!{c}55','0.00;-0.00;0.00')
    put(w,f'F{rr}',f'=IF(SUMPRODUCT(--(ABS(B{rr}:E{rr})>0.05))=0,"OK","ERROR")',bold=True); rr+=1
for l,a_,b_ in (('FY27 revenue: H1 actual + H2 = model','rev','rev'),('FY27 EBITDA: H1 actual + H2 = model','ebitda','ebitda')):
    put(w,f'A{rr}',l)
    for c,hc,mm in zip('CDE','IJK',MS): put(w,f'{c}{rr}',f"={HB}!{hc}{R[HB][a_]}-{mm}!D{R[mm][b_]}",'0.00;-0.00;0.00')
    put(w,f'F{rr}',f'=IF(SUMPRODUCT(--(ABS(C{rr}:E{rr})>0.05))=0,"OK","ERROR")',bold=True); rr+=1
put(w,f'A{rr}','DSCR bridge ends at the after-turnaround DSCR'); put(w,f'C{rr}','=Turnaround!E39-Turnaround!D21','0.00;-0.00;0.00'); put(w,f'F{rr}',f'=IF(ABS(C{rr})<0.001,"OK","ERROR")',bold=True); rr+=1
put(w,f'A{rr}','Revenue bridge agrees with reported revenue')
for c,bc,ic_ in zip('CDE','CDE','EFG'): put(w,f'{c}{rr}',f"={OD}!{bc}{R[OD]['bend']}-{IN}!{ic_}5",'0.00;-0.00;0.00')
put(w,f'F{rr}',f'=IF(SUMPRODUCT(--(ABS(C{rr}:E{rr})>0.05))=0,"OK","ERROR")',bold=True); rr+=1
put(w,'A20','Test of items modelled separately (Base): H1 actual as % of full year',bold=True)
for i,(l,a_,k_) in enumerate([('Depreciation','h_da','da'),('Finance costs','h_fin','fin')]): put(w,f'A{21+i}',l); put(w,f'B{21+i}',f"={OD}!C{R[OD][a_]}/{MB}!D{R[MB][k_]}",PCT)
put(w,'A25','These checks test arithmetic (tolerance Rs 0.05 cr). They do not prove that the reported figures are right: auditors disclaimed FY20 to FY26.',size=10,color='C00000')
header(w,29,['FUNDING TEST: cash before additional funding, less minimum cash','','FY27','FY28','FY29','Result'])
for j_,m_ in enumerate(MS):
    r1=30+j_; put(w,f'A{r1}',m_)
    for c,mm in zip('CDE','DEF'): put(w,f'{c}{r1}',f'={m_}!{mm}78-{m_}!{mm}79',NUM)
    put(w,f'F{r1}',f'=IF(MIN(C{r1}:E{r1})>=0,"PASS","FUNDING REQUIRED")',bold=True)
header(w,34,['Cumulative external funding requirement (unarranged)','','FY27','FY28','FY29'])
for j_,m_ in enumerate(MS):
    put(w,f'A{35+j_}',m_)
    for c,mm in zip('CDE','DEF'): put(w,f'{c}{35+j_}',f'={m_}!{mm}48',NUM)
put(w,'A39','FUNDING REQUIRED is a finding, not a spreadsheet error. The funding is unarranged.',size=10,color='C00000')
w.conditional_formatting.add('F30:F32',CellIsRule(operator='equal',formula=['"FUNDING REQUIRED"'],fill=PatternFill('solid',bgColor='F8CBAD')))
w.conditional_formatting.add('F30:F32',CellIsRule(operator='equal',formula=['"PASS"'],fill=PatternFill('solid',bgColor='C6E0B4')))
put(w,'A27','OVERALL (arithmetic)',bold=True); put(w,'B27','=IF(COUNTIF(K5:K8,"ERROR")+COUNTIF(F12:F21,"ERROR")+COUNTIF(F42:F47,"ERROR")=0,"ALL OK","CHECK")',bold=True)
header(w,41,['LINK TESTS: do the three statements move together? (sum of FY27-FY29 differences)','Base','Downside','Recovery','','Result'])
def lk(m_,fn): return '='+'+'.join(f"ABS({fn(m_,c,p)})" for c,p in (('D','C'),('E','D'),('F','E')))
_=lambda m_,c,k_: f'{m_}!{c}{R[m_][k_]}'
for i,(l,fn) in enumerate([
('Cash: balance sheet change = operating + investing + financing + new funding',lambda m_,c,p:f"{_(m_,c,'cash')}-{_(m_,p,'cash')}-{_(m_,c,'cfo')}-{_(m_,c,'cfi')}-{_(m_,c,'cff')}-{_(m_,c,'ng')}"),
('Equity: change = profit after tax',lambda m_,c,p:f"{_(m_,c,'eq')}-{_(m_,p,'eq')}-{_(m_,c,'pat')}"),
('Borrowings: change = repayment, waiver, guarantee and new funding',lambda m_,c,p:f"{_(m_,c,'td')}-{_(m_,p,'td')}-{_(m_,c,'f1')}-{_(m_,c,'ng')}+{AS}!{c}{R[AS]['sp']}-{AS}!{c}{R[AS]['sg2']}"),
('Tax: fall in tax asset = tax expense less tax paid',lambda m_,c,p:f"{_(m_,p,'dta')}-{_(m_,c,'dta')}-{_(m_,c,'t9')}+{_(m_,c,'txp')}"),
('Working capital: balance sheet change = cash flow lines',lambda m_,c,p:f"({_(m_,p,'inv')}+{_(m_,p,'tr')}-{_(m_,p,'tp')})-({_(m_,c,'inv')}+{_(m_,c,'tr')}-{_(m_,c,'tp')})-{_(m_,c,'c5')}-{_(m_,c,'c6')}-{_(m_,c,'c7')}")]):
    put(w,f'A{42+i}',l)
    for c,m_ in zip('BCD',MS): put(w,f'{c}{42+i}',lk(m_,fn),'0.00;-0.00;0.00')
    put(w,f'F{42+i}',f'=IF(MAX(B{42+i}:D{42+i})<0.05,"OK","ERROR")',bold=True)
put(w,'A47','Tax: H1 reported + tax rate x forecast profit = tax expense')
for c,m_ in zip('BCD',MS): put(w,f'{c}47','='+'+'.join(f"ABS({_(m_,x,'t9')}{('-'+OD+'!C'+str(R[OD]['h_dt'])) if x=='D' else ''}-MAX(0,{_(m_,x,'t1')})*{AS}!{x}{R[AS]['tx']})" for x in 'DEF'),'0.00;-0.00;0.00')
put(w,'F47','=IF(MAX(ABS(B47),ABS(C47),ABS(D47))<0.05,"OK","ERROR")',bold=True)
w.freeze_panes='B4'
# ---------- Dashboard
s='Dashboard'; w=ws_(s,'Coffee Day Enterprises Limited - Financial Dashboard','Rs crore. Choose the forecast scenario in the yellow cell. In the charts, E = forecast (FY27E to FY29E).',{'A':30,**{L(i):11.5 for i in range(2,17)}})
put(w,'A4','Forecast scenario',bold=True); put(w,'B4','Base',bold=True,color=BLUE,fill=YEL,al='center')
dv=DataValidation(type='list',formula1='"Base,Downside,Recovery"',allow_blank=False); w.add_data_validation(dv); dv.add('B4')
put(w,'D4','Arithmetic:'); put(w,'E4','=Checks!B27',bold=True)
put(w,'G4','Funding test:'); put(w,'I4','=IF(INDEX(Checks!E35:E37,MATCH($B$4,{"Base","Downside","Recovery"},0))>0,"FUNDING REQUIRED: Rs "&TEXT(INDEX(Checks!E35:E37,MATCH($B$4,{"Base","Downside","Recovery"},0)),"#,##0")&" cr by FY29 (unarranged)","PASS")',bold=True,color='C00000')
kp=[('Revenue FY26',f"={I('rev',K)}",INT,'A','B','Business scale'),('EBITDA margin FY26',f"={I('ebitda',K)}/{I('rev',K)}",PCT,'D','E','Operating performance'),('PAT FY26',f"={I('pat',K)}",INT,'G','I','Reported profit'),('Borrowings FY26',f"={B('debt',K)}",INT,'K','M','Debt level'),('Operating cash flow FY26',f"={C('cfo',K)}",INT,'O','Q','Cash generation')]
for l,f,fm,a,b,sub in kp:
    for rr in (6,7,8): w.merge_cells(f'{a}{rr}:{b}{rr}')
    for c in w[f'{a}6':f'{b}8']:
        for x in c: x.fill=SUB
    put(w,f'{a}6',l,bold=True,fill=SUB,al='center',size=11); put(w,f'{a}7',f,fm,bold=True,al='center',size=18,fill=SUB); put(w,f'{a}8',sub,fill=SUB,al='center',size=9,color='595959')
w.row_dimensions[7].height=28
sel='MATCH($B$4,{"Base","Downside","Recovery"},0)'
_T=lambda x,f_='#,##0': f'TEXT({x},"{f_}")'
section(w,10,'FY29 forecast by scenario (before turnaround actions)',17)
for c,t in zip('BDFH',('Base','Downside','Recovery','Plan, pre-tax*')): put(w,f'{c}11',t,bold=True,al='right')
put(w,'I11','After tax*',bold=True,al='right'); put(w,'I14','=Turnaround!F21',X,bold=True,al='right',fill=SUB)
for i,(l,k_,fm,af) in enumerate([('EBITDA (Rs cr)','ebitda',INT,'=Turnaround!D17'),('EBITDA margin','em',PCT,'=Turnaround!D18'),('DSCR (below 1.0x = cannot repay)','ds',X,'=Turnaround!D21'),('Unarranged funding (Rs cr)','gap',INT,None)]):
    put(w,f'A{12+i}',l)
    for j,c in enumerate('BDF'): put(w,f'{c}{12+i}',f"=Scenarios!F{R['Scenarios'][k_]+j}",fm,bold=k_=='ds')
    if af: put(w,f'H{12+i}',af,fm,bold=k_=='ds',al='right')
put(w,'A16','="* Conditional on the loan settlement and every cost target. The after-tax "&TEXT(I14,"0.00")&"x is the main result. Part of the money is not arranged."',size=9,color='595959')
put(w,'A17',f'="Recovery DSCR is below Base because it repays Rs "&TEXT(-(Model_Recovery!F{R["Model_Recovery"]["f1"]}+Model_Recovery!F{R["Model_Recovery"]["f2"]}),"0")&" cr of debt in FY29, including a conditional Rs 50 cr, against Rs "&TEXT(-Model_Base!F{R["Model_Base"]["f1"]},"0")&" cr."',size=9,color='595959')
put(w,'K11','Biggest risk: MACEL',bold=True,color='C00000')
w.merge_cells('K12:Q13'); put(w,'K12',f'="MACEL, a promoter-linked company, owes Rs "&{_T(O("macel",K))}&" cr. This is more than total equity of Rs "&{_T(B("teq",K))}&" cr."',wrap=True)
w.merge_cells('K14:Q15'); put(w,'K14',f'="PAT is mostly one-off: before exceptional items there was a loss of Rs "&{_T("-"+I("pbe",K))}&" cr."',wrap=True)
w.conditional_formatting.add('I4',CellIsRule(operator='equal',formula=['"PASS"'],font=Font(color='007A33',bold=True)))
# chart data block
D0=110; put(w,f'A{D0-1}','Data used by the charts (linked)',bold=True)
AY=list(Y)+['FY27E','FY28E','FY29E']; CC=[L(i) for i in range(2,14)]
header(w,D0,['Rs crore']+AY)
def drow(k,l,hist,mk,fm=NUM):
    global dr; R.setdefault(s,{})[k]=dr; put(w,f'A{dr}',l)
    for c,h in zip(CC,HC): put(w,f'{c}{dr}',hist(h),fm)
    if mk:
        for c,mm in zip(CC[9:],'DEF'): put(w,f'{c}{dr}',f"=INDEX(Scenarios!{mm}{R['Scenarios'][mk]}:{mm}{R['Scenarios'][mk]+2},{sel})",fm)
    dr+=1
dr=D0+1
drow('rev','Revenue',lambda h:f"={I('rev',h)}",'rev'); drow('ebitda','EBITDA',lambda h:f"={I('ebitda',h)}",'ebitda'); drow('em','EBITDA margin',lambda h:f"={I('ebitda',h)}/{I('rev',h)}",'em',PCT)
drow('pbe','Profit before exceptional items',lambda h:f"={I('pbe',h)}",'pbe'); drow('pat','PAT',lambda h:f"={I('pat',h)}",'pat')
drow('debt','Borrowings',lambda h:f"={B('debt',h)}",'td')
drow('cfo','Operating cash flow',lambda h:f"={C('cfo',h)}",None); drow('fcfl','Free cash flow after leases',lambda h:f"={C('fcfl',h)}",None)
drow('eq','Reported equity',lambda h:f"={B('teq',h)}",'eq'); drow('aeq','Equity excluding MACEL',lambda h:None if h=='C' else f"={DI}!{h}26",'aeq')
sb=dr+1; header(w,sb,['Scenario comparison','FY26','FY27E','FY28E','FY29E'])
for g,(k,l) in enumerate([('ebitda','EBITDA')]):
    for j,n in enumerate(SN):
        rr=sb+1+g*3+j; put(w,f'A{rr}',f'{n}')
        for c,mm in zip('BCDE','CDEF'): put(w,f'{c}{rr}',f"=Scenarios!{mm}{R['Scenarios'][k]+j}",NUM)
BL,OR,GR,GY='4472C4','ED7D31','70AD47','A5A5A5'
def fin(ch,t,anc,yt=None,fmt='#,##0'):
    ch.title=t; ch.height=7.6; ch.width=14.3 if anc[0]=='A' else 13.2 if anc[0]=='F' else 12.4; ch.roundedCorners=False; ch.x_axis.delete=False; ch.y_axis.delete=False
    ch.y_axis.number_format=fmt; ch.y_axis.majorGridlines=ChartLines(spPr=GraphicalProperties(ln=LineProperties(solidFill='D9D9D9'))); ch.legend.position='b'; ch.legend.overlay=False; ch.title.overlay=False
    ch.x_axis.tickLblPos='low'
    if yt: ch.y_axis.title=yt; ch.y_axis.title.overlay=False
    ch.varyColors=False                      # one colour and one legend entry per series, not per year
    if len(ch.series)==1: ch.legend=None     # the title already names the only series
    tx=lambda sz,b=False,rot=None: RichText(bodyPr=RichTextProperties(rot=rot) if rot is not None else RichTextProperties(),p=[Paragraph(pPr=ParagraphProperties(defRPr=CharacterProperties(sz=sz,b=b,solidFill='404040')),endParaRPr=CharacterProperties(sz=sz))])
    ch.x_axis.txPr=tx(900,rot=0); ch.y_axis.txPr=tx(900)
    if ch.legend: ch.legend.txPr=tx(900)
    w.add_chart(ch,anc)
def bar(keys,cols,t,anc,colors,last=13,yt='Rs crore',fmt='#,##0',legend=True):
    ch=BarChart(); ch.type='col'
    for k in keys: ch.add_data(Reference(w,min_col=1,max_col=last,min_row=R[s][k]),from_rows=True,titles_from_data=True)
    ch.set_categories(Reference(w,min_col=2,max_col=last,min_row=D0)); ch.gapWidth=80
    for se,cl in zip(ch.series,colors): se.graphicalProperties.solidFill=cl; se.invertIfNegative=False
    fin(ch,t,anc,yt,fmt)
    return ch
def line(keys,t,anc,colors,last=13,yt=None,fmt='0%'):
    ch=LineChart()
    for k in keys: ch.add_data(Reference(w,min_col=1,max_col=last,min_row=R[s][k]),from_rows=True,titles_from_data=True)
    ch.set_categories(Reference(w,min_col=2,max_col=last,min_row=D0))
    for se,cl in zip(ch.series,colors): se.graphicalProperties.line.solidFill=cl; se.graphicalProperties.line.width=28000; se.smooth=False; se.marker.symbol='circle'; se.marker.size=6; se.marker.graphicalProperties.solidFill=cl; se.marker.graphicalProperties.line.solidFill=cl
    fin(ch,t,anc,yt,fmt); return ch
for rr,t in ((18,'Performance'),(35,'Debt, net worth and forecast')): section(w,rr,t,17)
bar(['rev','ebitda'],None,'Revenue and EBITDA','A19',[BL,OR]); bar(['pbe','pat'],None,'Profit before exceptional items vs PAT','F19',[OR,GY]); bar(['cfo','fcfl'],None,'Operating and free cash flow','L19',[BL,GR],10)
bar(['debt'],None,'Borrowings','A36',[BL]); bar(['eq','aeq'],None,'Equity with and without MACEL dues','F36',[BL,OR])
ch=LineChart()
for j,cl in enumerate((BL,OR,GR)):
    ch.add_data(Reference(w,min_col=1,max_col=5,min_row=sb+1+j),from_rows=True,titles_from_data=True)
    se=ch.series[-1]; se.graphicalProperties.line.solidFill=cl; se.graphicalProperties.line.width=28000; se.smooth=False; se.marker.symbol='circle'; se.marker.size=6; se.marker.graphicalProperties.solidFill=cl; se.marker.graphicalProperties.line.solidFill=cl
ch.set_categories(Reference(w,min_col=2,max_col=5,min_row=sb)); fin(ch,'EBITDA by scenario','L36','Rs crore')
w.freeze_panes='A5'; w.print_area='A1:Q52'
from openpyxl.worksheet.pagebreak import Break
# ---------- Sources
s='Sources'; w=ws_(s,'Source Register','Page = PDF page number. Links open the document at that page in most browsers. All sources accessed on 28 December 2026.',{'A':6,'B':44,'C':12,'D':11,'E':66,'F':16,'G':46})
header(w,4,['No.','Document','Period','PDF page','Data taken from it','Link','Related exchange filing']); w.freeze_panes='A5'
NSE='https://nsearchives.nseindia.com/corporate/'; FR='https://coffeeday.com/Stakeholders/Financial_Results/'
FY26F=NSE+'COFFEEDAY_27052026201609_CDEL-with_covering_letter.pdf'
def ar(y): return f'Annual Report 20{int(y)-1}-{y}'
SR_=[(ar('18'),'FY18','153, 218',153,'IPO and group structure; income tax search',URL['18'],''),(ar('19'),'FY18-FY19','136-139',136,'Income statement, balance sheet, cash flow',URL['19'],'FY19 audited results, 24 May 2019'),(ar('19'),'FY19','205',205,'Current maturities of long-term debt',URL['19'],''),(ar('19'),'FY19','219-220',219,'Advances to MACEL and other related parties',URL['19'],''),
(ar('20'),'FY20','175-178',175,'Consolidated statements; FY19 restated revenue',URL['20'],''),(ar('20'),'FY20','98-99',98,'First disclaimer of opinion; investigation finding of Rs 3,535 cr',URL['20'],''),(ar('20'),'FY20','222, 244',222,'Debt maturities, leases; segment revenue',URL['20'],''),(ar('21'),'FY21','110, 177, 193',110,'Income statement; segments; MACEL dues',URL['21'],''),(ar('22'),'FY21-FY22','111-113',111,'Consolidated statements (FY21 comparative used)',URL['22'],''),(ar('22'),'FY22','98',98,'Auditor on unrecorded interest',URL['22'],''),
(ar('23'),'FY23','100-104',100,'Consolidated statements; retained earnings',URL['23'],''),(ar('23'),'FY23','151, 185',151,'Advances written off; SEBI order of January 2023',URL['23'],''),(ar('24'),'FY24','118-120',118,'Consolidated statements',URL['24'],''),(ar('24'),'FY24','108, 193',108,'Exceptional items and goodwill impairment',URL['24'],''),(ar('25'),'FY25','105-107',105,'Consolidated statements',URL['25'],''),(ar('25'),'FY25','11, 145',11,'NCLT, NCLAT and Supreme Court proceedings',URL['25'],'NCLAT order disclosure, 28 Feb 2025 (No. 24)'),
(ar('26'),'FY26','109-111',109,'Consolidated statements',URL['26'],'FY26 audited results, 27 May 2026 (No. 23)'),(ar('26'),'FY26','95-96, 187',95,'Seventh disclaimer of opinion; MACEL dues of Rs 3,357.13 cr with no provision',URL['26'],'FY26 audited results, 27 May 2026 (No. 23)'),(ar('26'),'FY26','147-151',147,'Movement in borrowings; loan terms and settlements by lender',URL['26'],''),(ar('26'),'FY26','158-159',158,'Tax rate, deferred tax asset, unrecognised losses',URL['26'],''),
('Audited results, year ended 31 March 2019','FY19','',None,'Current loans of Rs 918.69 cr, public on 24 May 2019',FR+'2018-19/Q4/Q4_2018-19.pdf','Filed with BSE and NSE, 24 May 2019'),('Unaudited results, half year to 30 September 2026','H1 FY27','2, 17-22',2,'H1 results, company EBITDA, Kemfin settlement, land sale, SAT order',FR+'2026-27/Q2/30-09-2026_FS.pdf','Filed with BSE and NSE, 6 Nov 2026'),
('NSE filing: audited results FY26','FY26','',None,'Audited results and auditor report',FY26F,'This is the filing'),('NSE filing: NCLAT order','Feb 2025','',None,'Insolvency proceedings set aside on 27 February 2025',NSE+'COFFEEDAY_28022025105505_Regulation_30_28.pdf','This is the filing'),('NSE filing: debenture settlement','Mar 2025','',None,'Settlement of Rs 205 cr in three tranches, including Rs 55 cr from sale of pledged shares',NSE+'COFFEEDAY_17032025160257_Disclosure_30_Settlement.pdf','This is the filing'),
('SEBI adjudication order AK/RK/2025-26/32161-32170','FY21-FY24','',None,'Interest not recorded, by year; penalties of Rs 38 lakh (2 March 2026)','https://www.sebi.gov.in/sebi_data/attachdocs/mar-2026/ORDER_1772430501.pdf',''),('SAT order of 5 November 2026 (as disclosed by the company)','Nov 2026','21',21,'SEBI order of January 2023 set aside',FR+'2026-27/Q2/30-09-2026_FS.pdf','Note 5 of results filed 6 Nov 2026'),('Business Standard: forensic auditor appointed','Nov 2026','',None,'SEBI letter of 25 November 2026 appointing CLA Indus Value Consulting','https://www.business-standard.com/companies/news/sebi-appoints-auditor-to-probe-coffee-day-enterprises-fund-diversion-126112600553_1.html','Reports the Regulation 30 filing of 26 Nov 2026; filing itself not seen'),('Moneylife: appeal to the Supreme Court','Dec 2026','',None,'Appeal filed on 8 December 2026','https://www.moneylife.in/article/3535-crore-diversion-case-coffee-day-enterprises-moves-supreme-court-as-sebi-appoints-forensic-auditor/82413.html','Press report only'),('Business Standard: Global Village sale','Mar 2020','',None,'First tranche of Rs 2,000 cr; Rs 1,644 cr paid to lenders','https://www.business-standard.com/amp/article/news-ani/coffee-day-gets-first-tranche-of-rs-2-000-crore-after-disinvestment-in-gv-techparks-120033000408_1.html','Press report only')]
for i,(a_,b_,pg,p1,dt,u,rf_) in enumerate(SR_):
    rr=5+i
    for c,v in zip('ABCDEG',(i+1,a_,b_,pg,dt,rf_)): put(w,f'{c}{rr}',v or None,wrap=True)
    c_=put(w,f'F{rr}','Open source',color='0563C1'); c_.hyperlink=u+(f'#page={p1}' if p1 else ''); c_.font=Font(name=F,size=11,color='0563C1',underline='single'); w.row_dimensions[rr].height=32
# ---------- Cover
w=wb['Sheet']; w.title='Cover'; w.sheet_view.showGridLines=False; w.column_dimensions['A'].width=26; w.column_dimensions['B'].width=100
put(w,'A1','Beyond the Balance Sheet',bold=True,size=20,color='1F4E78'); put(w,'A2','Integrated Three-Statement Financial Modelling and Financial Performance Analysis: Coffee Day Enterprises Limited',size=13)
put(w,'A3','Prepared by: Roshani S  |  Tool: Microsoft Excel  |  Historical FY2018-FY2026, forecast FY2027-FY2029  |  Rs crore',color='595959')
SECT=[('1. MAIN FINANCIAL MODEL',[('Dashboard','Key numbers, main messages, charts and scenario selector'),('Income_Statement','Consolidated income statement, 9 years'),('Balance_Sheet','Consolidated balance sheet, 9 years'),('Cash_Flow','Consolidated cash flow, 9 years'),('Assumptions','All forecast inputs with the reason for each'),('Model_Base','Linked three-statement model, FY27 to FY29'),('Scenarios','Base, Downside and Recovery compared, with sensitivity tables'),('Checks','Arithmetic checks, link tests and the funding test')]),
('2. SUPPORTING SCHEDULES',[('Ratios','12 main ratios, plus supporting ratios'),('Half_Year_Build','FY27 = H1 actual + H2 forecast'),('Other_Data','Notes, KPIs, H1 FY27 results and revenue bridge'),('Model_Downside','Same model, Downside inputs'),('Model_Recovery','Same model, Recovery inputs'),('Sources','Source register with links and page numbers')]),
('3. ADDITIONAL CASE STUDY',[('Timeline','Company background and events'),('Distress','Net worth without MACEL, Z-score, how debt was reduced'),('Red_Flags','12 red flags with sources'),('Turnaround','Four actions with their effect in rupees')])]
r=5
for t,items in SECT:
    header(w,r,[t,'What it contains']); w[f'B{r}'].alignment=Alignment(horizontal='left'); r+=1
    for a,b in items:
        c_=put(w,f'A{r}',a,color='0563C1'); c_.hyperlink=f"#'{a}'!A1"; c_.font=Font(name=F,size=11,color='0563C1',underline='single'); put(w,f'B{r}',b); r+=1
    r+=1
put(w,f'A{r}','Start here',bold=True); put(w,f'B{r}','Dashboard, then Assumptions, then Model_Base. Section 3 is extra analysis and is not needed to follow the model.'); r+=2
put(w,f'A{r}','Colour code',bold=True)
put(w,f'B{r}','Blue text = typed from an annual report, or an assumption',color=BLUE); put(w,f'B{r+1}','Black text = formula'); put(w,f'B{r+2}','Green text = link to another sheet',color=GREEN); put(w,f'B{r+3}','Yellow cell = input you can change',fill=YEL); put(w,f'B{r+4}','Blue underlined = link',color='0563C1')
r+=6; put(w,f'A{r}','Notes',bold=True)
for i,t in enumerate(['MACEL = Mysore Amalgamated Coffee Estates Ltd, a promoter-linked company.','Auditors gave a disclaimer of opinion for FY20 to FY26, so these figures are not assured.','FY21 figures are from the comparative column of the 2021-22 report. The FY20 MACEL split is derived.','Forecasts and targets are my assumptions, not management targets. The Basis columns show where each one comes from.','Forecast tax is simplified: 25.17% of profit before tax. Tax losses are not modelled.','Additional funding is assumed, not secured.','Student project for learning. Not investment advice.']): put(w,f'B{r+i}',t)
order=['Cover']+[a for t,items in SECT for a,b in items]
assert len(order)==len(wb.sheetnames)
for (t,items),col in zip(SECT,('1F4E78','70AD47','ED7D31')):
    for a,b in items: wb[a].sheet_properties.tabColor=col
wb._sheets=[wb[n] for n in order]; wb.active=0
for w in wb:
    w.page_setup.orientation='landscape'; w.page_setup.fitToWidth=1; w.page_setup.fitToHeight=0; w.sheet_properties.pageSetUpPr.fitToPage=True
    if w.title=='Cover': w.page_setup.fitToHeight=1
    if w.title=='Dashboard': w.page_setup.fitToHeight=1; w.page_margins.left=w.page_margins.right=w.page_margins.top=w.page_margins.bottom=0.3; w.print_options.horizontalCentered=True
    w.sheet_view.tabSelected=(w.title=='Cover')
    if w.title not in('Cover','Dashboard','Checks','Scenarios'): w.print_title_rows='1:5' if w.title=='Timeline' else '1:4'
for n_,cells in (('Assumptions',[f'G{r}' for r in range(5,75)]),('Turnaround',[f'G{r}' for r in range(5,15)]+[f'{c}{r}' for c in 'EF' for r in range(43,49)]),('Half_Year_Build',[f'L{r}' for r in range(6,10)])):
    for a_ in cells: c_=wb[n_][a_]; c_.alignment=Alignment(indent=1,vertical=c_.alignment.vertical,wrap_text=False)
for a_ in [f'K{r}' for r in range(5,9)]+[f'F{r}' for r in (*range(12,19),*range(30,33),*range(42,48))]: wb['Checks'][a_].alignment=Alignment(horizontal='center')
# ---------- Close up blank rows in the model sheets (one blank row before each section only)
import re
SEC=('INCOME STATEMENT','BALANCE SHEET','CASH FLOW STATEMENT','KEY RATIOS','TAX')
used=[r for r in range(1,wb[MB].max_row+1) if wb[MB].cell(r,1).value]
rm={}; k=0
for r in used:
    k+=1+(wb[MB].cell(r,1).value in SEC[1:]); rm[r]=k
REF=re.compile(r"([A-Za-z_]+!)?(\$?[A-Z]{1,2}\$?)(\d+)(?::(\$?[A-Z]{1,2}\$?)(\d+))?(?![A-Za-z(])")
near=lambda n:rm.get(n) or rm[min(x for x in used if x>n)]
def fix(f,inside):
    def g(m):
        if (m[1] is None and not inside) or (m[1] and not m[1].startswith('Model_')): return m[0]
        return (m[1] or '')+m[2]+str(near(int(m[3])))+(f':{m[4]}{near(int(m[5]))}' if m[4] else '')
    return REF.sub(g,f)
from copy import copy
for w in wb:
    ins=w.title.startswith('Model_')
    for row in w.iter_rows():
        for c in row:
            if isinstance(c.value,str) and c.value.startswith('='): c.value=fix(c.value,ins)
    if ins:
        for r in used:
            n=rm[r]
            if n==r: continue
            for c in range(1,7):
                x,y=w.cell(r,c),w.cell(n,c); y.value=x.value; y._style=copy(x._style); x.value=None; x._style=copy(w['H1']._style)
        w.delete_rows(max(rm.values())+1,60)
        R[w.title]={k_:rm[v] for k_,v in R[w.title].items()}
out=sys.argv[1] if len(sys.argv)>1 else 'Coffee_Day_Financial_Model.xlsx'; wb.save(out)
import json; json.dump(R,open('data/rowmap.json','w'))
