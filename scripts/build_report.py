"""Builds the analyst report (Word). Every model figure is read from the workbook, so report and model always agree."""
import os,sys
sys.path.insert(0,os.path.dirname(os.path.abspath(__file__)))
from values import *
import matplotlib; matplotlib.use('Agg'); import matplotlib.pyplot as plt
from docx import Document
from docx.shared import Pt,Cm,RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH,WD_TAB_ALIGNMENT,WD_TAB_LEADER
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.section import WD_ORIENT,WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
IS,BS,CF,OD='Income_Statement','Balance_Sheet','Cash_Flow','Other_Data'
CH,GR,ST,OL='#2B2320','#75695F','#EDE4D8','#C4843F'          # near-black text, warm grey, cream line, caramel
DK,AC2,CREAM='#4A2C1D','#96501A','F7F0E6'                     # coffee brown headings, dark caramel sub-headings, cream panels
rgb=lambda x:RGBColor.from_string(x.strip('#'))
def n(x,d=0):
    if not isinstance(x,(int,float)): return str(x)
    s=f'{abs(x):,.{d}f}'; return f'({s})' if x<0 and float(s.replace(',',''))!=0 else s
def p(x,d=1): return str(x) if not isinstance(x,(int,float)) else (f'({abs(x)*100:.{d}f}%)' if x<0 else f'{x*100:.{d}f}%')
def t(x): return str(x) if not isinstance(x,(int,float)) else (f'({abs(x):.2f}x)' if x<0 else f'{x:.2f}x')
rev,eb,pbe,pat,fin=h(IS,'rev'),h(IS,'ebitda'),h(IS,'pbe'),h(IS,'pat'),h(IS,'fin')
debt,teq=h(BS,'debt'),h(BS,'teq'); mac=h(OD,'macel'); aeq=h('Distress','n3'); z,az=h('Distress','z'),h('Distress','az'); cfo=h(CF,'cfo')
RT=lambda k:h('Ratios',k); em,ic,cr=RT('em'),RT('ic'),RT('cr')
bf,df,rf=f('Base','ebitda'),f('Downside','ebitda'),f('Recovery','ebitda')
TA=lambda c,r:cell('Turnaround',f'{c}{r}'); HY=lambda c,k:cell('Half_Year_Build',f'{c}{R["Half_Year_Build"][k]}'); SW=lambda c,k,o:cell('Scenarios',f'{c}{R["Scenarios"][k]+o}')
gap={x:f(x,'gap')[3] for x in('Base','Downside','Recovery')}; ds={x:f(x,'ds') for x in gap}; OC=lambda k:cell(OD,f'C{R[OD][k]}'); AT=TA('F',21)
mn=lambda x,d=0:f'negative ₹{n(abs(x),d)}'; NB=chr(8209)
# ---------- page and type sizes
MARGIN,W=2.3,21-2*2.3
BODY,TABLE,NOTE=12.5,11.5,10
# ---------- charts (drawn at their printed size, so chart text is really 10 pt)
os.makedirs(f'{ROOT}/assets',exist_ok=True)
from matplotlib import font_manager as fm
have={x.name for x in fm.fontManager.ttflist}
plt.rcParams.update({'font.family':[x for x in('Times New Roman','Liberation Serif','Gelasio','DejaVu Serif') if x in have],'font.size':11,'axes.edgecolor':GR,'axes.labelcolor':CH,'text.color':CH,'xtick.color':CH,'ytick.color':CH,'axes.spines.top':False,'axes.spines.right':False,'axes.linewidth':.8,'axes.axisbelow':True})
def style(ax,yl='₹ crore',xl='Financial year'):
    ax.grid(axis='y',color=ST,lw=.8); ax.set_ylabel(yl); ax.set_xlabel(xl); ax.tick_params(length=3,width=.7)
    ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda v,_:f'{v:,.0f}' if v>=0 else f'({-v:,.0f})'))
def save(name): plt.savefig(f'{ROOT}/assets/{name}.png',dpi=200); plt.close()
def bars(a,b,la,lb,name,labels,ca,cb,h_=2.6):
    f_,ax=plt.subplots(figsize=(W/2.54,h_)); x=range(len(labels)); w=.38
    ax.bar([i-w/2 for i in x],a,w,color=ca,label=la); ax.bar([i+w/2 for i in x],b,w,color=cb,label=lb); ax.set_xticks(list(x),labels); style(ax); ax.axhline(0,color=CH,lw=.8)
    ax.legend(frameon=False,ncol=2,loc='lower left',bbox_to_anchor=(0,1),borderaxespad=0.2,handlelength=1.2); plt.tight_layout(); save(name)
bars(rev,eb,'Revenue','EBITDA','revenue_ebitda',Y,DK,OL)
bars(pbe,pat,'Profit before exceptional items','Profit after tax (PAT)','profit_quality',Y,DK,OL,2.3)
bars(teq[1:],aeq[1:],'Reported equity','Equity excluding MACEL dues','equity_macel',Y[1:],DK,OL,2.45)
f_,ax=plt.subplots(figsize=(W/2.54,2.25)); b=ax.bar(Y,debt,color=DK,width=.6); ax.bar_label(b,[n(v) for v in debt],padding=2); style(ax); ax.set_ylim(0,max(debt)*1.12); plt.tight_layout(); save('borrowings')
f_,axs=plt.subplots(1,2,figsize=(W/2.54,3.1)); FL=['FY26','FY27E','FY28E','FY29E']
for ax,k,tt in zip(axs,('ebitda','td'),('EBITDA','Borrowings with assumed new debt')):
    for sc,c,ls,mk in (('Base',DK,'-','o'),('Downside','#8C857E','--','s'),('Recovery',OL,'-','^')): ax.plot(FL,f(sc,k),marker=mk,ms=5.5,color=c,ls=ls,label=sc,lw=2)
    style(ax); ax.set_ylim(0); ax.set_title(tt,fontsize=10,fontweight='bold',loc='left'); ax.margins(x=.07)
hd_,lb_=axs[0].get_legend_handles_labels(); plt.tight_layout(rect=(0,0,1,.91)); f_.legend(hd_,lb_,frameon=False,ncol=3,loc='upper left',bbox_to_anchor=(.01,1),handlelength=2.6); save('scenarios')
f_,ax=plt.subplots(figsize=(W/2.54,2.7)); v=[TA('E',r) for r in range(35,41)]
b=ax.bar(['Before\nplan','Materials\ncost','Other\nexpenses','Lease\npayments','Loan\nsettlement','After\ntax'],v,color=['#8C857E']+['#E3CDB0']*4+[DK],width=.62); ax.bar_label(b,[f'{x:.2f}x' for x in v],padding=2,fontweight='bold',bbox=dict(fc='white',ec='none',pad=.6))
style(ax,'DSCR',''); ax.yaxis.set_major_formatter(matplotlib.ticker.FuncFormatter(lambda x,_:f'{x:.1f}x')); ax.set_ylim(0,1.4); ax.set_yticks([0,.5,1]); ax.axhline(1,color=CH,lw=1.2,ls='--',zorder=0,label='1.0x: cash just covers loan payments'); ax.legend(frameon=False,loc='lower left',bbox_to_anchor=(0,1),borderaxespad=.2); plt.tight_layout(); save('dscr_bridge')
import json
SE=json.load(open(f'{ROOT}/data/sensitivity.json')); base_=SE['none']['dsr']
rows_=[('Materials cost: 1 point of revenue','mat+1','mat-1'),('Other expenses: 1 point of revenue','oth+1','oth-1'),('Capital spending: ₹10 crore a year','capex+10','capex-10'),('Lease payments: 10%','lease+10%','lease-10%'),('FY29 loan repayment: ₹10 crore','rep+10','rep-10'),('Interest rate: 1 point','rate+1','rate-1'),('Revenue growth: 1 point a year','growth-1','growth+1')]
f_,ax=plt.subplots(figsize=(W/2.54,2.9))
for i,(l,bad,good) in enumerate(rows_[::-1]):
    lo,hi=SE[bad]['dsr'],SE[good]['dsr']; ax.barh(i,lo-base_,left=base_,color=DK,height=.58,label='Adverse' if i==0 else None); ax.barh(i,hi-base_,left=base_,color=OL,height=.58,label='Favourable' if i==0 else None)
    ax.text(lo-.004,i,f'{lo:.2f}x',ha='right',va='center'); ax.text(hi+.004,i,f'{hi:.2f}x',ha='left',va='center')
ax.set_yticks(range(len(rows_)),[x[0] for x in rows_[::-1]]); ax.axvline(base_,color=CH,lw=1); ax.set_xlim(.53,.80); ax.set_xticks([]); ax.spines['bottom'].set_visible(False); ax.set_xlabel(f'FY29 DSCR (Base case = {base_:.2f}x)'); ax.tick_params(length=0)
ax.legend(frameon=False,ncol=2,loc='lower left',bbox_to_anchor=(0,1),borderaxespad=.1,handlelength=1.2); plt.tight_layout(); save('sensitivity')
# ---------- document set-up
d=Document(); s=d.sections[0]; s.page_width,s.page_height=Cm(21),Cm(29.7); s.left_margin=s.right_margin=Cm(MARGIN); s.top_margin,s.bottom_margin=Cm(2.5),Cm(2.2); s.header_distance=Cm(1.2); s.footer_distance=Cm(1.1)
st=d.styles
def sty(name,size,bold=False,col=CH,before=0,after=0,ls=1.0,it=False,base=None,keep=False):
    q=st[name] if name in [x.name for x in st] else st.add_style(name,WD_STYLE_TYPE.PARAGRAPH)
    if base: q.base_style=st[base]
    q.font.name='Times New Roman'; q.font.size=Pt(size); q.font.bold=bold; q.font.italic=it; q.font.color.rgb=rgb(col)
    rf_=q.element.get_or_add_rPr().get_or_add_rFonts()
    for a in('asciiTheme','hAnsiTheme','eastAsiaTheme','cstheme'): rf_.attrib.pop(qn('w:'+a),None)
    for a in('ascii','hAnsi','cs','eastAsia'): rf_.set(qn('w:'+a),'Times New Roman')
    pf=q.paragraph_format; pf.space_before,pf.space_after,pf.line_spacing,pf.keep_with_next=Pt(before),Pt(after),ls,keep; return q
def border(el,edges):
    b_=OxmlElement(el)
    for e,(v,sz,c) in edges.items():
        x=OxmlElement('w:'+e); x.set(qn('w:val'),v); x.set(qn('w:sz'),str(sz)); x.set(qn('w:space'),'1' if el=='w:pBdr' else '0'); x.set(qn('w:color'),c); b_.append(x)
    return b_
sty('Normal',BODY,after=8,ls=1.15); st['Normal'].paragraph_format.widow_control=True
sty('Title',34,True,after=10); sty('Subtitle',15,col=GR,after=26,ls=1.2)
sty('Heading 1',20,True,col=DK,after=14,keep=True).paragraph_format.page_break_before=True      # every main section starts on a fresh page
sty('Heading 2',14,True,col=AC2,before=16,after=6,keep=True); sty('Sub Heading',14,True,col=AC2,before=16,after=6,keep=True,base='Normal'); sty('Front Heading',20,True,col=DK,after=14,keep=True,base='Normal').paragraph_format.page_break_before=True
sty('Caption',11.5,True,col=DK,before=10,after=1,keep=True); sty('Units',NOTE+.5,col=GR,after=4,keep=True,base='Normal'); sty('Source Note',NOTE,col=GR,before=4,after=10,ls=1.1,base='Normal'); sty('Table Text',TABLE,base='Normal')
sty('Key Message',BODY+.5,True,col=DK,before=2,after=12,ls=1.2,base='Normal',keep=True); sty('Reference',11,after=3,ls=1.1,base='Normal'); sty('List Bullet',BODY,after=5,ls=1.15); sty('List Number',BODY,after=6,ls=1.25); sty('Header',9,col=GR); sty('Footer',9,col=GR)
sty('toc 1',BODY,True,col=DK,before=9,after=2,base='Normal'); sty('toc 2',BODY-.5,after=1,ls=1.15,base='Normal').paragraph_format.left_indent=Cm(.8)
e=st['List Bullet'].element.pPr.find(qn('w:contextualSpacing'))      # keep the gap between bullets
if e is not None: st['List Bullet'].element.pPr.remove(e)
e=st['Title'].element.pPr.find(qn('w:pBdr'))
if e is not None: st['Title'].element.pPr.remove(e)
for x in('Title','Subtitle'):                      # drop template letter-spacing
    for e in st[x].element.rPr.findall(qn('w:spacing'))+st[x].element.rPr.findall(qn('w:kern')): st[x].element.rPr.remove(e)
for x in('Header','Footer'):                       # drop template centre and right tabs
    e=st[x].element.pPr.find(qn('w:tabs'))
    if e is not None: st[x].element.pPr.remove(e)
def runs(q,x):
    for i,part in enumerate(x.split('**')):
        if part: q.add_run(part).bold=True if i%2 else None
    return q
P=lambda x,style=None: runs(d.add_paragraph(style=style),x)
def BL(items,style='List Bullet'): [P(x,style) for x in items]
def KEY(x):
    q=P('Key message: '+x,'Key Message'); x_=OxmlElement('w:shd'); x_.set(qn('w:val'),'clear'); x_.set(qn('w:fill'),CREAM); q._p.get_or_add_pPr().append(x_); return q
SRC=lambda x:P('Source: '+x,'Source Note')
def mark(q,name,i):
    a=OxmlElement('w:bookmarkStart'); a.set(qn('w:id'),str(i)); a.set(qn('w:name'),name); z_=OxmlElement('w:bookmarkEnd'); z_.set(qn('w:id'),str(i)); q._p.insert(1,a); q._p.append(z_)
HEADS=[]
def H(x,l=1): q=d.add_heading(x,l); HEADS.append((l,x)); mark(q,f'_Toc{1000+len(HEADS)}',len(HEADS)); return q
TN,FN=[0],[0]
def T(title,unit,hd,rows,widths,src,left=(),size=TABLE,total=False,width=None,pad=3.2):
    TN[0]+=1; P(f'Table {TN[0]}. {title}','Caption')
    if unit: P(unit,'Units')
    k=(width or W)/sum(widths); ws=[x*k for x in widths]
    tb=d.add_table(rows=0,cols=len(hd)); tb.alignment=WD_TABLE_ALIGNMENT.CENTER; tb.autofit=False
    tb._tbl.tblPr.append(border('w:tblBorders',{'top':('single',6,DK[1:]),'left':('nil',0,'auto'),'bottom':('single',6,DK[1:]),'right':('nil',0,'auto'),'insideH':('single',4,'EDE4D8'),'insideV':('nil',0,'auto')}))
    for ri,vals in enumerate([hd]+rows):
        rw=tb.add_row(); rw._tr.get_or_add_trPr().append(OxmlElement('w:cantSplit'))
        if ri==0: rw._tr.get_or_add_trPr().append(OxmlElement('w:tblHeader'))
        last=total and ri==len(rows)
        for i,(c,v) in enumerate(zip(rw.cells,vals)):
            c.width=Cm(ws[i]); q=c.paragraphs[0]; q.style=st['Table Text']; q.paragraph_format.space_before=q.paragraph_format.space_after=Pt(pad); q.paragraph_format.keep_with_next=True; runs(q,str(v))
            for r in q.runs:
                if size!=TABLE: r.font.size=Pt(size)
                if ri==0 or last: r.bold=True
                if ri==0: r.font.color.rgb=RGBColor(255,255,255)
            if i and i not in left: q.alignment=WD_ALIGN_PARAGRAPH.RIGHT
            fill=DK[1:] if ri==0 else CREAM if last else None
            if fill: x=OxmlElement('w:shd'); x.set(qn('w:val'),'clear'); x.set(qn('w:fill'),fill); c._tc.get_or_add_tcPr().append(x)
    for c,wd in zip(tb.columns,ws): c.width=Cm(wd)
    SRC(src)
def FIG(title,name,src,alt):
    FN[0]+=1; P(f'Figure {FN[0]}. {title}','Caption'); q=d.add_paragraph(); q.paragraph_format.keep_with_next=True; q.paragraph_format.space_before=Pt(4); q.paragraph_format.space_after=Pt(0); q.paragraph_format.line_spacing=1
    q.add_run().add_picture(f'{ROOT}/assets/{name}.png',width=Cm(W))._inline.docPr.set('descr',alt); SRC(src)
def LINK(q,text,url):
    rid=d.part.relate_to(url,'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',is_external=True)
    h_=OxmlElement('w:hyperlink'); h_.set(qn('r:id'),rid); r_=q.add_run(text); r_.font.underline=True; h_.append(r_._r); q._p.append(h_)
def fld(q,kind,text=None):
    r=q.add_run(); x=OxmlElement('w:fldChar' if text is None else 'w:instrText')
    if text is None: x.set(qn('w:fldCharType'),kind)
    else: x.text=text; x.set(qn('xml:space'),'preserve')
    r._r.append(x); return r
def head_foot(sec,width):
    q=sec.header.paragraphs[0]; q.text='COFFEE DAY ENTERPRISES LIMITED | FINANCIAL ANALYSIS'; q._p.get_or_add_pPr().append(border('w:pBdr',{'bottom':('single',6,OL[1:])}))
    q=sec.footer.paragraphs[0]; q.paragraph_format.tab_stops.add_tab_stop(Cm(width),WD_TAB_ALIGNMENT.RIGHT); q.add_run('Independent Financial Analysis | December 2026\t'); fld(q,'begin'); fld(q,None,'PAGE'); fld(q,'end')
s.different_first_page_header_footer=True; head_foot(s,W)
AR='Coffee Day Enterprises Limited Annual Reports'; AC="author's calculations"
# ---------- cover with contents
q=d.add_paragraph(); q.paragraph_format.space_after=Pt(20)
tb=d.add_table(rows=1,cols=1); tb.alignment=WD_TABLE_ALIGNMENT.CENTER; tb.autofit=False; c=tb.rows[0].cells[0]; c.width=Cm(W); x=OxmlElement('w:shd'); x.set(qn('w:val'),'clear'); x.set(qn('w:fill'),DK[1:]); c._tc.get_or_add_tcPr().append(x)
def cov(q,before,after,col='#FFFFFF'):
    q.paragraph_format.left_indent=q.paragraph_format.right_indent=Cm(.7); q.paragraph_format.space_before,q.paragraph_format.space_after=Pt(before),Pt(after)
    for r in q.runs: r.font.color.rgb=rgb(col)
q=c.paragraphs[0]; q.style=st['Caption']; q.add_run('COFFEE DAY ENTERPRISES LIMITED  |  NSE: COFFEEDAY  |  BSE: 539436'); cov(q,34,10,'#E8C79B')
q=c.add_paragraph('Beyond the Balance Sheet',style='Title'); cov(q,0,8)
q=c.add_paragraph('Lower debt, unproven recovery: financial distress and turnaround analysis',style='Subtitle'); cov(q,0,36,'#F7F0E6')
q=P('**Roshani S**  |  December 2026  |  History FY18 to FY26, forecast FY27 to FY29'); q.paragraph_format.space_before=Pt(18); q.paragraph_format.space_after=Pt(34)
P('Contents','Sub Heading'); TOC=d.add_paragraph()
q=P('Independent academic and portfolio research. Not investment advice. No rating or price target is given; section 8 explains why.','Units'); q.paragraph_format.space_before=Pt(26)
# ---------- executive summary
SG=lambda a:wb['Other_Data'][a].value; DI=lambda a:wb['Distress'][a].value; own=h(BS,'teq')[8]-wb['Balance_Sheet']['K31'].value
avail=DI('C38'); tax_,acc=wb['Balance_Sheet']['K41'].value,SG('K9')
H('Executive summary')
P(f'Coffee Day Enterprises reported a profit after tax of ₹{n(pat[8])} crore in FY26 and reduced its borrowings from ₹{n(debt[1])} crore in FY19 to ₹{n(debt[8])} crore in FY26, a reduction of approximately {p(1-debt[8]/debt[1],0)}. However, the reduction in debt does not necessarily indicate a complete financial recovery.')
P('**Coffee Day has less debt, but it has not yet earned its way out of distress.** Lenders accepted settlements, assets were sold and the cafes returned to positive operating profit. None of this has fixed the two problems that matter most: cash that does not cover loan payments, and equity that depends on one doubtful receivable.')
def KPI(items):
    tb=d.add_table(rows=1,cols=len(items)); tb.alignment=WD_TABLE_ALIGNMENT.CENTER; tb.autofit=False
    tb._tbl.tblPr.append(border('w:tblBorders',{k:('single',24,'FFFFFF') if k=='insideV' else ('nil',0,'auto') for k in('top','left','bottom','right','insideH','insideV')}))
    for c,(big,lab) in zip(tb.rows[0].cells,items):
        c.width=Cm(W/len(items)); x=OxmlElement('w:shd'); x.set(qn('w:val'),'clear'); x.set(qn('w:fill'),CREAM); c._tc.get_or_add_tcPr().append(x)
        q=c.paragraphs[0]; q.style=st['Table Text']; q.paragraph_format.space_before=Pt(9); q.paragraph_format.space_after=Pt(3); r_=q.add_run(big); r_.bold=True; r_.font.size=Pt(20); r_.font.color.rgb=rgb(AC2)
        q=c.add_paragraph(lab,style='Table Text'); q.paragraph_format.space_after=Pt(9)
    for c in tb.columns: c.width=Cm(W/len(items))
KPI([(f'₹{n(eb[8])} cr',f'FY26 EBITDA, a margin of {p(em[8])}'),(f'(₹{n(-pbe[8])} cr)','FY26 result before exceptional items'),(f'₹{n(mac[8])} cr','MACEL dues on the balance sheet, above total equity'),(t(ds['Base'][3]),'FY29 DSCR, Base case; 1.0x is needed')])
SRC(f'FY26 Annual Report [9]; {AC}. cr = crore. Terms are defined in section 10.')
P('Main conclusions','Sub Heading')
BL([f'**Earnings are not yet recurring.** Exceptional gains of ₹{n(h(IS,"exc")[8])} crore were larger than the whole FY26 profit after tax (PAT) of ₹{n(pat[8])} crore.',
f'**Equity is only as good as MACEL.** Without the ₹{n(mac[8])} crore owed by this promoter-linked company, equity is {mn(aeq[8])} crore.',
f'**Operations did not repay the debt.** After leases, interest and capital spending, FY26 operations left ₹{n(avail)} crore, against ₹{n(DI("C42"))} crore repaid.',
f'**Forecast cash falls short.** In all three FY29 scenarios modelled, operating cash is insufficient to cover the assumed debt service (DSCR below 1.0x). Costs matter far more than sales growth.',
f'**A turnaround is feasible but fragile.** Four actions could lift DSCR to about {t(AT)} after tax, but the loan settlement behind it is not fully funded.'])
P('Overall view','Sub Heading')
P('Coffee Day is a financially fragile company in a conditional recovery. The case would strengthen with a recorded provision or real cash recovery on MACEL, a signed lender plan and a year of profit before exceptional items.')
# ---------- 1
H('1. The business is stable, but much smaller')
P('Coffee Day Enterprises Limited (CDEL) is a listed holding company in Bengaluru [1]. Its value rests on one subsidiary, Coffee Day Global Limited (CDGL), which runs the Cafe Coffee Day outlets and coffee vending machines. Hospitality, including resorts, is small.')
T('Revenue by segment','₹ crore',['Segment','FY26','Share','H1 FY26','H1 FY27','Growth'],[['Coffee and related','1,093.9',p(1093.93/1116.64),'537.6','576.6',p(576.55/537.56-1)],['Hospitality','22.6',p(22.59/1116.64),'11.6','12.0',p(12.04/11.61-1)],['Other','0.1',p(.12/1116.64),'0.1','0.1','0.0%']],[5.4,2.2,2.2,2.2,2.2,2.2],f'H1 FY27 results [11]; {AC}. Segment figures are before inter-segment eliminations.')
P('**The network has shrunk, but vending has held.** Cafes fell 76% from FY19 to FY26, while vending machines are back near their earlier number. Vending sells mainly to businesses and carries no store rent.')
jx=(1,3,5,6,7,8)
T('Operating scale and performance','₹ crore, unless otherwise stated',['Metric']+[Y[i] for i in jx],[[l]+[n(SG(f'{c}{r_}')) for c in 'DFHIJK'] for l,r_ in(('Cafes (number)',18),('Vending machines (number)',21))]+[[l]+[fm_(v[i]) for i in jx] for l,v,fm_ in(('Group revenue',rev,n),('EBITDA',eb,n),('EBITDA margin',em,p),('Gross margin',RT('gm'),p))],[5.2]+[1.87]*6,f'{AR} [2-9]; {AC}. All nine years are in Appendix A.')
P(f'**Margin, not demand, is the operating problem.** Revenue grew {p(RT("g")[8])} in FY26 and 7.1% in the first half of FY27. But materials cost rose from 43% of revenue in FY24 to 50% in FY26, which took the EBITDA margin from {p(em[6])} to {p(em[8])}. The first half of FY27 is better, at {p(OC("h_m"))}, because materials eased to 47% of revenue [11].')
lp=[wb['Cash_Flow'][f'{c}22'].value for c in 'CDEFGHIJK']; mi=wb['Balance_Sheet']['K31'].value
P(f'**EBITDA leaves out most of the rent.** Since FY20, the lease accounting standard (Ind AS 116) has moved most rent into depreciation and interest, so EBITDA before and after FY20 is not directly comparable. EBITDA less lease payments, a measure used here and not a standard one, was about ₹{n(eb[8]+lp[8])} crore in FY26, against EBITDA of ₹{n(eb[8])} crore.')
P('**The fall since FY19 is only partly operational.** Group revenue is 74% lower, but about half of the drop to FY21 came from businesses that left the group. FY19 revenue was later restated to ₹3,569 crore for this reason [3]. Coffee revenue is 46% below FY19.')
# ---------- 2
H('2. Reported profit overstates the recovery')
FIG('Profit before exceptional items and PAT, FY18 to FY26','profit_quality',f'{AR}; {AC}.','Bar chart comparing profit before exceptional items with profit after tax')
P(f'**In both FY20 and FY26, the headline profit came from outside the business.** In FY20, the sale of Mindtree and the Global Village technology park turned a ₹{n(-pbe[2])} crore loss into PAT of ₹{n(pat[2])} crore. In FY26, loan settlements turned a ₹{n(-pbe[8])} crore loss into PAT of ₹{n(pat[8])} crore.')
P('**Several one-off items distort the years in between.** Three adjustments change how the record should be read:')
u=DI('I52'); w23=398.54
T('Reported and adjusted figures','₹ crore',['Item','Reported','Adjusted','Reading'],[['FY23 EBITDA, before ₹399 crore of advances written off',n(eb[5]),n(eb[5]+w23),'Operations were already positive'],['FY24 profit before exceptionals, after unrecorded interest',n(pbe[6]),n(u),'The apparent profit disappears'],['FY26 PAT, without exceptional items',n(pat[8]),n(pat[8]-h(IS,'exc')[8]),'A small loss, before any tax effect']],[6.6,2.1,2.1,5.6],f'FY23 Annual Report [6]; SEBI order [15]; {AC}.',left=(3,))
P('**The interest finding is the most serious.** SEBI found that ₹489 crore of loan interest was not recorded from FY21 to FY24. The company said that it had disclosed this and expected lenders to waive it; SEBI did not accept the explanation [15]. Losses in those years were therefore understated.')
P(f'**Cash flow is more encouraging than profit.** Operating cash flow has stayed between ₹172 crore and ₹196 crore since FY23. But leases took almost half of it in FY26, so far less reaches lenders. Even so, first-half FY27 brought a small profit of ₹{n(SG("C49"),2)} crore before exceptional items, against a loss of ₹{n(-SG("D49"))} crore a year earlier. This is an early sign of real improvement, and it needs to be repeated.')
# ---------- 3
H('3. Equity depends on one doubtful receivable')
FIG('Reported equity and equity excluding MACEL dues, FY19 to FY26','equity_macel',f'{AR}; {AC}. Total equity includes minority interests (₹{n(mi)} crore in FY26).','Bar chart of reported equity and equity excluding MACEL dues')
P(f'**Very large sums were advanced to a promoter-linked company.** The group advanced ₹2,227 crore to Mysore Amalgamated Coffee Estates Limited (MACEL) in FY19 [2]. An investigation reported in 2020 put total dues at ₹3,535 crore, most of it advanced after March 2019 [3]. ₹{n(mac[8])} crore is still on the consolidated balance sheet with no provision. Total dues, including those owed to a joint venture, are ₹{n(SG("K7"))} crore. Only about ₹16 crore was recovered in FY26 [9]. Arbitration is in progress [11].')
P('**This affects the going-concern case.** The company supports its going-concern basis with group net worth of ₹3,197 crore at September 2026 [11]. The MACEL dues are larger than that. The table shows how much must be recovered for equity to be real.')
T('FY26 equity at different levels of MACEL recovery','₹ crore',['Share of dues recovered','0%','3%','10%','25%','50%','100%'],[['Total equity']+[n(aeq[8]+k*mac[8]) for k in(0,.03,.1,.25,.5,1)],['Also without the ₹275 crore land advance']+[n(aeq[8]-275+k*mac[8]) for k in(0,.03,.1,.25,.5,1)]],[5.6]+[1.8]*6,f'{AC}. Tax effects are ignored.')
P(f'**Equity breaks even at a recovery of only about {p(-aeq[8]/mac[8],0)}, but no evidence supports any particular level.** The auditors cannot say how much is recoverable [9]. Any provision would come straight out of equity, although it would use no cash.')
P(f"**Liquidity and distress scores carry the same flaw.** The FY26 current ratio of {t(cr[8])} falls to {t(RT('qr')[8])} on an adjusted quick basis. The Altman Z''-score is {z[8]:.1f} as reported, which looks safe, and {f'{az[8]:.1f}'.replace('-',NB)} without MACEL, which signals severe distress. A score that swings this far on one asset is not a reliable guide, so it is used only as supporting evidence.")
# ---------- 4
H('4. Debt is lower, but operations did not repay it')
FIG('Total borrowings, FY18 to FY26','borrowings',f'{AR}. Excludes lease liabilities.','Bar chart of total borrowings from FY18 to FY26')
P(f'**Borrowings are {p(1-debt[8]/debt[1],0)} below their FY19 peak.** The first wave came from asset sales in FY20. The latest, in FY26, came from fixed deposits released to lenders and from settlements in which they accepted less than they were owed.')
T('How FY26 borrowings fell','₹ crore',['Component','Amount','Source'],[[l,n(cell('Distress',f'C{r}'),1),src] for r,l,src in((42,'Paid in cash','[9] p111'),(43,'Pledged shares sold by lenders','[9] p149, p183'),(44,'Lender waivers in named settlements','[9] p149-150; [11] p21-22'),(45,'CDGL settlement and other non-cash items','Rest of non-cash gain, [9] p147'),(46,'Unallocated reconciliation adjustment (analyst-derived)','Residual'),(47,'Fall in borrowings (₹1,125.3 to ₹578.7 crore)','[9] p109'))],[8.6,2.2,5.6],f'as listed; {AC}. The ₹43.8 crore residual is not a separately disclosed transaction.',left=(2,),total=True)
P(f'**Even the cash part was not earned.** The group released ₹{n(DI("C37"))} crore of fixed deposits, equal to {p(DI("C39"),0)} of the cash paid to lenders. That source is now used up: cash and bank balances were only ₹{n(wb["Balance_Sheet"]["K20"].value+wb["Balance_Sheet"]["K21"].value)} crore at March 2026.')
T('Solvency ratios','',['Ratio']+[Y[i] for i in jx],[[l]+[fm_(RT(k)[i]) for i in jx] for l,k,fm_ in(('Debt / equity','de',t),('Debt / EBITDA','dx',t),('Interest coverage (EBIT)','ic',t),('Operating cash flow / debt','cd',p))],[5.2]+[1.87]*6,f'{AC} from {AR}. n.m. = not meaningful (negative EBITDA). FY21 to FY24 coverage is flattered by unrecorded interest.')
P(f'**Leverage looks moderate at {t(RT("dx")[8])} EBITDA, but EBIT covers only {t(ic[8])} of interest.** At the last review I found, in October 2025, CARE kept CDGL and ICRA kept CDEL at D, the default grade. Both agencies said that the companies had not cooperated, so the ratings rest on the best information available [19, 20].')
P(f'**Some claims sit outside the headline debt.** They include ₹{n(tax_,1)} crore of tax liabilities, ₹{n(acc,1)} crore of accrued interest and a ₹{n(cell("Assumptions","E68"),1)} crore guarantee for Sical that lenders have invoked but the company has not booked [9, 11]. The tax and interest alone total ₹{n(tax_+acc)} crore, more than three times the Base-case cash available for lenders in FY29.')
# ---------- 5
H('5. Governance and audit concerns remain open')
P('**No year since FY19 has assured accounts.** Auditors gave a disclaimer of opinion for FY20 to FY26, meaning that they could not obtain enough evidence to give an opinion [3-9, 12]. This is not the same as unaudited accounts: the auditors reported on them, but gave no assurance. The reviewers did the same for the first half of FY27, citing MACEL, loan defaults, an unconfirmed lender balance of ₹47.9 crore, the ₹275 crore land advance and going concern [11].')
T('Key events','',['Date','Event','Significance'],[
['May 2019','Current loans rise from ₹137 crore to ₹919 crore in one year [10]','Earliest public warning, two months before the crisis'],
['July 2019','Founder V.G. Siddhartha dies [3]','Triggers the crisis and an investigation'],
['Jan 2023','SEBI imposes a ₹26 crore penalty over the alleged diversion of funds to MACEL [6, 18]','Later set aside'],
['Feb 2025','Tribunal sets aside an insolvency case admitted in August 2024 [8, 13]','Immediate threat of insolvency removed'],
['Mar 2026','SEBI finds interest of ₹489 crore not recorded [15]','Past losses understated'],
['Nov 2026','Securities Appellate Tribunal sets aside the 2023 order and asks SEBI to investigate again within six months [16]','No final finding either way'],
['Nov 2026','SEBI appoints a forensic auditor on 25 November [17]','New investigation begins'],
['Dec 2026','CDEL appeals to the Supreme Court on 8 December [18]','Outcome pending']],[2.4,8.4,5.6],'filings, orders and news reports as numbered.',left=(1,2))
P('**The control weakness is clear; responsibility for it is not settled.** Approval and monitoring did not prevent very large advances to MACEL, most of them after March 2019. Whether this was a diversion of funds is still before the regulator and the courts, so this report does not draw a conclusion on it.')
P('**The practical cost is uncertainty.** Without assured accounts, lenders price in more risk, new equity is hard to raise and any valuation rests on numbers that may change. Resolving MACEL is the first step towards a cleaner audit opinion, although it would not be enough by itself.')
# ---------- 6
A_=lambda c,r:cell('Assumptions',f'{c}{r}'); la=float(A_('F',58))*275
H('6. Outlook: cash does not cover loan payments')
P('The forecast links the income statement, balance sheet and cash flow. FY27 combines published first-half results with a forecast second half. The three scenarios are analyst estimates, not company guidance, and none includes the turnaround plan. The MACEL write-off and the land advance recovery are hypothetical tests.')
FIG('EBITDA and borrowings by scenario, FY26 to FY29','scenarios',f'{AC}. Borrowings include assumed new debt, which is unarranged. E = forecast.','Two line charts of EBITDA and borrowings for three scenarios')
T('FY29 assumptions and results','₹ crore, unless otherwise stated',['','FY26 actual','Base','Downside','Recovery'],[[l,a_]+[fm_(float(A_('F',r+i))) for i in range(3)] for l,a_,r,fm_ in(('Revenue growth',p(RT('g')[8]),5,p),('Materials, % of revenue',p(float(A_('C',8))),8,p),('Loan repayment',n(float(A_('C',29))),29,n))]+[[l,fm_(f('Base',k)[0])]+[fm_(f(sc,k)[3]) for sc in('Base','Downside','Recovery')] for l,k,fm_ in(('EBITDA','ebitda',n),('EBITDA margin','em',p),('PAT','pat',n),('DSCR','ds',t),('External funding needed (unarranged)','gap',n))],[6.4,2.5,2.5,2.5,2.5],f'FY26 Annual Report [9]; {AC}. Recovery also pays ₹50 crore to former debenture holders.')
BL([f'**Base:** EBITDA reaches ₹{n(bf[3])} crore, but repayments rise to ₹60 crore. Cash would turn {mn(cell("Scenarios","F57"))} crore without ₹{n(gap["Base"])} crore of new funding that no lender has agreed.',
f'**Downside:** sales that stall and then fall, with higher coffee costs, cut EBITDA to ₹{n(df[3])} crore and raise the funding need to ₹{n(gap["Downside"])} crore. A full MACEL write-off, tested here as a what-if, would take equity to {mn(SW("D","d0",8))} crore without using cash.',
f'**Recovery:** DSCR is lower than in Base because debt is repaid faster, including ₹50 crore that is due only if share price or EBITDA targets are met [14]. The case avoids new funding only because it assumes ₹{n(la,2)} crore is recovered from a disputed land advance. Without that, it would need about ₹{n(15-(cell("Scenarios","F59")-la))} crore.'])
FIG('What moves FY29 DSCR most, Base case','sensitivity',f'{AC}. One input is changed at a time in FY28 and FY29, and the workbook is recalculated.','Bar chart of DSCR sensitivity to seven assumptions')
P('**Point for point, costs matter about five times as much as growth.** One point of materials cost moves DSCR by about 0.10x, while one point of yearly revenue growth moves it by about 0.02x. No single change brings DSCR to 1.0x. Management attention belongs on coffee costs, overheads and leases before new cafes.')
# ---------- 7
H('7. The turnaround is feasible, but fragile')
P('Four proposed actions were tested on the Base case for FY29. The targets are analyst estimates.')
T('Proposed actions','₹ crore a year in FY29, before tax',['Action','EBITDA','Cash','What it needs','Main risk'],[[l,n(TA('D',r_),1),n(TA('E',r_),1),w_,k_] for r_,l,w_,k_ in((5,'1. Materials cost down 1.5 points of revenue','Better contracts, menu mix, less waste','Coffee prices rise'),(6,'2. Other expenses down 1.0 point of revenue','Lower transport, sub-contracting, power','Slow delivery'),(7,'3. Lease payments down 10%','New terms or exit from weak cafes','Lost sales'),(8,'4. Prudent ARC loans settled at 25% discount','New lender agreement and funds','Not agreed'))]+[['Total',n(TA('D',13),1),n(TA('E',13),1),'','']],[5.1,2.1,1.4,4.7,3.1],f'{AC}, Turnaround sheet of the workbook. Action 4 shows interest saved.',left=(3,4),total=True)
FIG('FY29 DSCR after each action, Base case','dscr_bridge',f'{AC}. Each bar adds one action. The last bar takes off tax on the savings.','Bar chart of DSCR after each turnaround action')
P(f'**The plan works only as a package.** DSCR rises from {t(TA("C",21))} to {t(AT)} after tax, but no single action is enough. Actions 1 and 2 are largely within management control. Action 3 needs landlords to agree. Action 4 needs a lender to agree, and money that is not in place.')
T('Funding the loan settlement','₹ crore',['Item','Amount','Status'],[['Cash needed',n(TA('C',43),1),'No agreement with the lender'],['Sale of investment property',n(TA('C',44),1),'Needs a buyer at book value'],['Lower inventory and receivables',n(TA('C',45),1),'Needs tighter operations'],['25% of the ₹275 crore land advance',n(TA('C',46),1),'Depends on a court case; 25% is a what-if'],['Shortfall',n(TA('C',47),1),'No source identified']],[6.6,2.4,7.4],f'{AC}, Turnaround sheet of the workbook.',left=(2,),total=True)
P(f'**Funding is the weakest link.** Even if every source succeeds, ₹{n(-TA("C",47),1)} crore is missing. Without the land advance, the gap is ₹{n(-TA("D",47),1)} crore. The first three actions should therefore start now, and the settlement should be treated as an upside until it is funded.')
# ---------- 8
q=H('8. A valuation is not yet meaningful'); q.paragraph_format.page_break_before=False; q.paragraph_format.space_before=Pt(30)
MC,PX=539.11,25.52; nd=wb['Balance_Sheet']['K49'].value; ls_=wb['Balance_Sheet']['K48'].value; nci=wb['Balance_Sheet']['K31'].value; ev=MC+nd+ls_+nci; pato=wb['Income_Statement']['K25'].value
P('Common multiples can be calculated, but each one fails for a different reason. No rating or price target is given.')
T('Market multiples and why they mislead',f'Share price of ₹{PX:.2f} and market value of ₹{n(MC)} crore on 28 December 2026',['Multiple','Value','Why it is not reliable'],[['Price / earnings',f'{MC/pato:.1f}x','FY26 earnings are exceptional gains from loan settlements'],['Price / book',f'{MC/own:.2f}x','Book value depends on MACEL; without it, equity is negative'],['EV / EBITDA',f'{ev/eb[8]:.1f}x','Leaves out tax, accrued interest and guarantee claims']],[3.6,2.2,10.6],f'Trendlyne [21]; FY26 Annual Report [9]; {AC}. Enterprise value (EV) = market value + net debt + leases + minority interests at book value.',left=(2,))
P(f'**The market is already sceptical.** Shareholders pay about {MC/own*100:.0f} paise for each rupee of reported book value. That discount is consistent with doubt about the MACEL dues, although it does not prove what investors expect.')
P('**A valuation could be attempted** once three things are known: the recoverable value of MACEL, the final CDGL repayment plan and the result of the new SEBI investigation. Until then, the shares behave more like an option on those events than a claim on coffee earnings.')
# ---------- 9
H('9. Key risks')
T('Risk matrix','',['Risk','Evidence','Possible effect','Rating'],[
['MACEL recovery',f'₹{n(mac[8])} crore, no provision','Equity turns negative','High'],
['Liquidity',f'₹{n(wb["Balance_Sheet"]["K20"].value+wb["Balance_Sheet"]["K21"].value)} crore of cash and bank balances','Missed payments if results slip','High'],
['Refinancing','CDGL plan approved in principle only','Terms change or recall of loans','High'],
['Audit and accounts','Seven years of disclaimers','Restatement; limited access to capital','High'],
['Regulation and litigation','New SEBI investigation; Supreme Court appeal','Penalties, or orders to recover funds','High'],
['Coffee cost','Materials at 50% of FY26 revenue','One point costs about 0.10x of DSCR','High'],
['Plan delivery','No source for part of the settlement','DSCR stays below 1.0x','High'],
['Concentration','98% of revenue from coffee','No second source of cash','Medium'],
['Land advance','₹275 crore in dispute','Settlement gap widens; asset impaired','Medium']],[3.4,5.2,5.6,1.8],f'filings as cited in sections 1 to 7; {AC}. Ratings are analyst judgements.',left=(1,2,3))
P('What would change this view','Sub Heading')
BL(['**Positive:** two consecutive half-years of profit before exceptional items; a signed CDGL plan; cash recovered from MACEL or a realistic provision; a qualified opinion instead of a disclaimer.','**Negative:** materials cost back above 50% of revenue; a missed payment under the new plan; an adverse regulatory or court order.'])
# ---------- 10
H('10. Conclusion, method and limitations')
P('**Coffee Day is not a completed turnaround. It is a fragile company in a conditional recovery.** The operating business deserves credit: it has survived, it earns positive EBITDA, and the first half of FY27 is better. But most of the FY26 improvement came from lenders and released deposits, not from customers. A durable recovery needs lower costs, a funded lender settlement and a realistic value for the MACEL dues.')
H('Method',2)
P('The analysis uses consolidated accounts from nine annual reports and an Excel model. The model recalculates PAT, total assets, the balance sheet and cash for each year, and all 36 checks agree with the annual reports within ₹0.05 crore. This shows consistency, not that the reported figures are right.')
H('Limitations',2)
BL(['FY20 to FY26 accounts are audited statements with a disclaimer of opinion. First-half FY27 results are unaudited.','Business disposals, and the lease accounting change in FY20, limit comparison across years.',f'Forecast tax is simplified to {p(cell("Assumptions","D%d"%R["Assumptions"]["tx"]),2)} of profit, and past tax losses are not modelled.','Loan repayments after FY27 are estimates, because no full CDGL schedule is public. DSCR excludes the tax and accrued interest described in section 4.','Cafe-level results are not public, and competitors are not compared.'])
H('Terms',2)
P('**EBITDA:** operating profit before depreciation, interest and tax, excluding other income and exceptional items. **DSCR:** cash after leases and capital spending, divided by interest and loan repayments due. **Adjusted quick ratio:** cash, bank balances, investments and trade receivables, divided by current liabilities. **FY26:** the year to 31 March 2026. **H1:** April to September.')
# ---------- references
H('References')
P('All sources were accessed on 28 December 2026. Underlined titles link to the document. Page numbers are PDF pages.','Units')
BU='https://coffeeday.com/Stakeholders/Annual_Report/'; NS='https://nsearchives.nseindia.com/corporate/COFFEEDAY_'; FS='https://coffeeday.com/Stakeholders/Financial_Results/'; CD='Coffee Day Enterprises Limited. '
PG=['153, 218','136-139, 205, 219-220','98-99, 175-178, 222, 244','110, 177, 193','98, 111-113','100-104, 151, 185','108, 118-120, 193','11, 105-107, 145','95-96, 109-111, 147-151, 158-159, 183-184, 187']
G=[('Annual reports (coffeeday.com)',[(CD,f'Annual Report 20{a}-{a+1}',f' (FY{a+1}), p{PG[a-17]}.',BU+(f'AnnualReport_20{a+1}CDEL.pdf' if a<23 else f'CDEL_Annual_Report_20{a+1}.pdf')) for a in range(17,26)]),
('Company results and stock exchange filings (coffeeday.com, nseindia.com)',[(CD,'Audited results, year ended 31 March 2019',', filed 24 May 2019.',FS+'2018-19/Q4/Q4_2018-19.pdf'),(CD,'Unaudited results, half year ended 30 September 2026',', filed 6 November 2026, p2, 17-22.',FS+'2026-27/Q2/30-09-2026_FS.pdf'),(CD,'Audited results, year ended 31 March 2026',', filed 27 May 2026.',NS+'27052026201609_CDEL-with_covering_letter.pdf'),(CD,'NCLAT order setting aside insolvency proceedings',', filed 28 February 2025.',NS+'28022025105505_Regulation_30_28.pdf'),(CD,'Settlement with debenture holders',', filed 17 March 2025.',NS+'17032025160257_Disclosure_30_Settlement.pdf')]),
('Regulatory and legal documents',[('Securities and Exchange Board of India. ','Adjudication order AK/RK/2025-26/32161-32170',', 2 March 2026 (sebi.gov.in).','https://www.sebi.gov.in/sebi_data/attachdocs/mar-2026/ORDER_1772430501.pdf'),('Securities Appellate Tribunal. ','Order of 5 November 2026',', as disclosed in note 5 of [11]. The order itself was not reviewed.',None)]),
('News reports (secondary sources)',[('Business Standard. ','SEBI appoints auditor to probe Coffee Day Enterprises fund diversion',', 26 November 2026.','https://www.business-standard.com/companies/news/sebi-appoints-auditor-to-probe-coffee-day-enterprises-fund-diversion-126112600553_1.html'),('Moneylife. ','Coffee Day Enterprises moves Supreme Court',', December 2026. The court filing itself was not reviewed.','https://www.moneylife.in/article/3535-crore-diversion-case-coffee-day-enterprises-moves-supreme-court-as-sebi-appoints-forensic-auditor/82413.html')])]
G.append(('Credit ratings and market data',[('CARE Ratings. ','Coffee Day Global Limited: CARE D, issuer not cooperating',', 20 October 2025.','https://www.careratings.com/upload/CompanyFiles/PR/202510121004_Coffee_Day_Global_Limited.pdf'),('ICRA. ','Coffee Day Enterprises Limited: [ICRA]D, issuer not cooperating',', 20 October 2025.','https://www.icra.in/Rating/GetRationalReportFilePdf?id=138430'),('Trendlyne. ','Coffee Day Enterprises share price',', NSE, 28 December 2026, 9:43 a.m.','https://trendlyne.com/equity/1785/COFFEEDAY/coffee-day-enterprises-ltd/')]))
k_=0
for hd_,items in G:
    q=P(f'**{hd_}**','Reference'); q.paragraph_format.space_before=Pt(10); q.paragraph_format.keep_with_next=True
    for who,x,rest_,u in items:
        k_+=1; q=d.add_paragraph(style='Reference'); q.paragraph_format.left_indent=Cm(1.1); q.paragraph_format.first_line_indent=Cm(-1.1); q.paragraph_format.tab_stops.add_tab_stop(Cm(1.1)); q.paragraph_format.keep_together=True; q.add_run(f'[{k_}]\t{who}')
        LINK(q,x,u) if u else q.add_run(x)
        r=q.add_run(rest_); q._p.append(r._r)
# ---------- appendix, landscape so that nine years fit at a readable size
z_=d.add_section(WD_SECTION.NEW_PAGE); z_.orientation=WD_ORIENT.LANDSCAPE; z_.page_width,z_.page_height=Cm(29.7),Cm(21); z_.different_first_page_header_footer=False; z_.top_margin,z_.bottom_margin=Cm(2.2),Cm(1.8)
z_.header.is_linked_to_previous=z_.footer.is_linked_to_previous=False; LW=29.7-2*MARGIN; head_foot(z_,LW)
H('Appendix A. Full nine-year figures').paragraph_format.page_break_before=False
T('Financial performance, FY18 to FY26','₹ crore',['Metric']+Y,[[l]+[n(x) for x in v] for l,v in(('Revenue',rev),('EBITDA',eb),('Finance costs',fin),('Profit before exceptional items',pbe),('PAT',pat),('Borrowings',debt),('Total equity',teq),('Operating cash flow',cfo))],[6.4]+[2]*9,f'{AR} [2-9]; EBITDA is based on {AC}.',width=LW)
q=P(''); q.paragraph_format.page_break_before=True; q.paragraph_format.space_after=Pt(0); q.paragraph_format.line_spacing=.1
T('Financial ratios, FY18 to FY26','',['Ratio']+Y,[[l]+[fm_(v) if v is not None else 'n.a.' for v in RT(k)] for l,k,fm_ in(('Revenue growth','g',p),('Gross margin','gm',p),('EBITDA margin','em',p),('Net profit margin','nm',p),('Return on equity','roe',p),('ROCE','roce',p),('Current ratio','cr',t),('Adjusted quick ratio','qr',t),('Debt / equity','de',t),('Debt / EBITDA','dx',t),('Interest coverage','ic',t),('Operating cash flow / debt','cd',p))],[6.4]+[2]*9,f'{AC} from {AR}. n.m. = not meaningful, because EBITDA was negative. n/a = not available.',width=LW)
# ---------- fill in the contents page: a real Word contents field, with page numbers from data/report_pages.json
import json,copy
pf_=f'{ROOT}/data/report_pages.json'; PG_=json.load(open(pf_)) if os.path.exists(pf_) else {}
json.dump([x for _,x in HEADS],open(f'{ROOT}/data/report_headings.json','w'),ensure_ascii=False,indent=0)
at=TOC._p
HEADS=[(l,x,k) for k,(l,x) in enumerate(HEADS) if l==1]
for i,(l,x,k) in enumerate(HEADS):
    q=d.add_paragraph(style=f'toc {l}'); q.paragraph_format.tab_stops.add_tab_stop(Cm(W),WD_TAB_ALIGNMENT.RIGHT,WD_TAB_LEADER.DOTS)
    if i==0: fld(q,'begin'); fld(q,None,'TOC \\o "1-1" \\h \\z \\u'); fld(q,'separate')
    h_=OxmlElement('w:hyperlink'); h_.set(qn('w:anchor'),f'_Toc{1001+k}'); r=q.add_run(f'{x}\t{PG_.get(x,"")}'); h_.append(r._r); q._p.append(h_)
    if i==len(HEADS)-1: fld(q,'end')
    at.addnext(q._p); at=q._p
TOC._p.getparent().remove(TOC._p)
e=d.settings.element; c_=e.find(qn('w:compat'))       # current Word format, not Compatibility Mode
if c_ is None:
    c_=OxmlElement('w:compat'); nx=[x for x in e if x.tag in (qn('w:rsids'),qn('w:themeFontLang'),qn('w:clrSchemeMapping'),qn('w:shapeDefaults'),qn('w:decimalSymbol'),qn('w:listSeparator')) or x.tag.endswith('}mathPr')]; nx[0].addprevious(c_) if nx else e.append(c_)
for x in c_.findall(qn('w:compatSetting')):
    if x.get(qn('w:name'))=='compatibilityMode': c_.remove(x)
x=OxmlElement('w:compatSetting'); x.set(qn('w:name'),'compatibilityMode'); x.set(qn('w:uri'),'http://schemas.microsoft.com/office/word'); x.set(qn('w:val'),'15'); c_.append(x)
for x in d.settings.element.findall(qn('w:zoom')): x.set(qn('w:percent'),'100')
# put formatting tags in the order the Word schema expects
ORD={'w:tblPr':'tblStyle tblpPr tblOverlap bidiVisual tblStyleRowBandSize tblStyleColBandSize tblW jc tblCellSpacing tblInd tblBorders shd tblLayout tblCellMar tblLook',
'w:pPr':'pStyle keepNext keepLines pageBreakBefore framePr widowControl numPr suppressLineNumbers pBdr shd tabs suppressAutoHyphens kinsoku wordWrap overflowPunct topLinePunct autoSpaceDE autoSpaceDN bidi adjustRightInd snapToGrid spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange'}
for root in [d.element]+[x._element for z_ in d.sections for x in (z_.header,z_.footer)]:
    for tag,o in ORD.items():
        o=['{%s}'%d.element.nsmap['w']+k for k in o.split()]
        for e in root.iter(qn(tag)): e[:]=sorted(e,key=lambda k:o.index(k.tag))
d.core_properties.title='Beyond the Balance Sheet: Coffee Day Enterprises Limited'; d.core_properties.author='Roshani S'; d.core_properties.subject='Independent financial analysis'
d.save(f'{ROOT}/Coffee_Day_Analyst_Report.docx')
