"""Reads every figure used in the presentation straight from the workbook. Nothing is typed into the slides."""
import json,os,openpyxl
ROOT=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
w=openpyxl.load_workbook(f'{ROOT}/Coffee_Day_Financial_Model.xlsx',data_only=True)
C9='CDEFGHIJK'; row=lambda s,r,c=C9:[w[s][f'{x}{r}'].value for x in c]; v=lambda s,a:w[s][a].value
I,B,F,O,D,R,T,S,A,H='Income_Statement','Balance_Sheet','Cash_Flow','Other_Data','Distress','Ratios','Turnaround','Scenarios','Assumptions','Half_Year_Build'
sc=['Base','Downside','Recovery']; m=lambda k,r:row('Model_'+k,r,'CDEF')
d=dict(Y=['FY18','FY19','FY20','FY21','FY22','FY23','FY24','FY25','FY26'],rev=row(I,5),ebitda=row(I,12),pbe=row(I,17),exc=row(I,18),assoc=row(I,19),pat=row(I,24),tax=[a+b for a,b in zip(row(I,21),row(I,22))],
 fin=row(I,16),debt=row(B,47),eq=row(B,32),nci=row(B,31),cash=[a+b for a,b in zip(row(B,20),row(B,21))],taxl=row(B,41),leaseL=row(B,48),
 cfo=row(F,9),capex=row(F,10),rep=row(F,20),intp=row(F,21),lease=row(F,22),fd=row(F,15),macel=row(O,6),macelT=O['K7'].value if not isinstance(O,str) else v(O,'K7'),accr=row(O,9),cafes=row(O,18),vend=row(O,21),cdgl=row(O,24),aeq=row(D,26),z=row(D,10),az=row(D,20),
 em=row(R,8),gm=row(R,7),cr=row(R,14),qr=row(R,15),dx=row(R,17),ic=row(R,18),g=row(R,6),roce=row(R,11),nm=row(R,9),cd=row(R,19),land=v(O,'K8'),recov=v(O,'K14'),unrec=row(O,10),pbeAdj=row(D,52),
 h1=dict(rev=v(O,'C42'),revP=v(O,'D42'),em=v(O,'C56'),emP=v(O,'D56'),eb=v(O,'C55'),ebP=v(O,'D55'),mat=v(H,'E18'),pbe=v(O,'C49'),pbeP=v(O,'D49')),matFY26=v(H,'D18'),
 debtFall=[[v(D,f'A{r}'),v(D,f'C{r}')] for r in range(42,48)],fdShare=v(D,'C39'),
 sc={k:dict(rev=m(k,6),eb=m(k,10),em=m(k,78),pat=m(k,25),ds=m(k,81),td=m(k,84),avail=m(k,83),rep=[a+b for a,b in zip(*[[x or 0 for x in m(k,r)] for r in(65,66)])],intp=m(k,67),gap=sum(x or 0 for x in row('Model_'+k,73,'DEF')),cashNo=m(k,75)) for k in sc},
 asm={n:{k:[w[A][f'{c}{r+i}'].value for c in 'DEF'] for i,k in enumerate(sc)} for n,r in(('growth',5),('mat',8),('emp',11),('oth',14),('rate',23),('rep',29),('lease',38),('land',56))},taxr=v(A,'D60'),minc=v(A,'D69'),guar=v(A,'E68'),
 plan=[[v(T,f'{c}{r}') for c in 'BCDE'] for r in(5,6,7,8,13)],br=[[v(T,f'{c}{r}') for c in 'BCDE'] for r in range(35,41)],fund=[[v(T,f'B{r}'),v(T,f'C{r}'),v(T,f'D{r}')] for r in range(43,48)],prud=v(T,'C14'),
 same=v(S,'D94'),formulas=sum(isinstance(c.value,str) and c.value.startswith('=') for x in openpyxl.load_workbook(f'{ROOT}/Coffee_Day_Financial_Model.xlsx') for r in x.iter_rows() for c in r),sens={k:x['dsr'] for k,x in json.load(open(f'{ROOT}/data/sensitivity.json')).items()})
json.dump(d,open(f'{ROOT}/data/deck.json','w'),indent=0); print('exported',len(d),'items')
