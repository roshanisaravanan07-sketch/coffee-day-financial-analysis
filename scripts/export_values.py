import os,sys,json
sys.path.insert(0,os.path.dirname(os.path.abspath(__file__)))
from values import *
json.dump(dict(Y=Y,rev=h('Income_Statement','rev'),ebitda=h('Income_Statement','ebitda'),pbe=h('Income_Statement','pbe'),pat=h('Income_Statement','pat'),debt=h('Balance_Sheet','debt'),teq=h('Balance_Sheet','teq'),aeq=h('Distress','n3'),z=h('Distress','z'),az=h('Distress','az'),
 sc={s:{k:f(s,k) for k in('rev','ebitda','em','td','gap','ds','aeq','f1','f2','f3')} for s in('Base','Downside','Recovery')},ta=[[cell('Turnaround',f'{c}{r}') for c in 'BDEF'] for r in range(5,14)],br=[[cell('Turnaround',f'{c}{r}') for c in 'BCDE'] for r in range(35,41)],ur=[h('Distress','u3')[i] for i in range(3,7)],dn=[[cell('Scenarios',f'{c}{R["Scenarios"]["d0"]+o}') for c in 'ACDE'] for o in (0,2,3,5,6)],b={k:cell('Turnaround',k) for k in('C17','D17','C18','D18','C21','D21','F21','C23','D23','C43','C44','C45','C46','C47','D43','D44','D45','D46','D47')}),open(f'{ROOT}/data/values.json','w'))
