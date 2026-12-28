"""Changes one Base-case input at a time (FY28 and FY29), recalculates the workbook and saves the results for the report."""
import openpyxl,subprocess,os,shutil,json
SRC='Coffee_Day_Financial_Model.xlsx'  # run from the repository folder; R=json.load(open('data/rowmap.json'))['Model_Base']
# (label, [(cell,delta or mult)])
S={'none':[], 'growth-1':[('E5',-.01),('F5',-.01)],'growth+1':[('E5',.01),('F5',.01)],
'mat+1':[('E8',.01),('F8',.01)],'mat-1':[('E8',-.01),('F8',-.01)],
'oth+1':[('E14',.01),('F14',.01)],'oth-1':[('E14',-.01),('F14',-.01)],
'rate+1':[('E23',.01),('F23',.01)],'rate-1':[('E23',-.01),('F23',-.01)],
'rep+10':[('F29',10)],'rep-10':[('F29',-10)],'lease+10%':[('E38','*1.1'),('F38','*1.1')],'lease-10%':[('E38','*0.9'),('F38','*0.9')],
'capex+10':[('E32',10),('F32',10)],'capex-10':[('E32',-10),('F32',-10)]}
os.makedirs('/tmp/sens',exist_ok=True)
for k,ch in S.items():
    w=openpyxl.load_workbook(SRC); a=w['Assumptions']
    for c,d in ch:
        v=a[c].value; assert not isinstance(v,str),(c,v); a[c].value = v*float(d[1:]) if isinstance(d,str) else v+d
    w.save(f"/tmp/sens/{k.replace('%','p')}.xlsx")
subprocess.run('cd /tmp/sens && rm -rf out && python3 /mnt/skills/public/xlsx/scripts/office/soffice.py --headless --convert-to xlsx --outdir out *.xlsx >/dev/null 2>&1',shell=True)
out={}
for k in S:
    w=openpyxl.load_workbook(f"/tmp/sens/out/{k.replace('%','p')}.xlsx",data_only=True); m=w['Model_Base']
    out[k]=dict(ebitda=m['F10'].value,dsr=m['F81'].value,gap=m['F73'].value,chk=w['Checks']['B27'].value)
    if k=='none':
        o=openpyxl.load_workbook(SRC,data_only=True); n=b=0
        for s in o.sheetnames:
            for r in o[s].iter_rows():
                for c in r:
                    if isinstance(c.value,(int,float)) and not isinstance(c.value,bool):
                        n+=1; v=w[s][c.coordinate].value
                        if not isinstance(v,(int,float)) or abs(v-c.value)>1e-6: b+=1
        print('independent recalculation: numbers compared',n,'different',b)
for k,v in out.items(): print(k,{a:(round(x,3) if isinstance(x,float) else x) for a,x in v.items()})
json.dump(out,open('data/sensitivity.json','w'),indent=1)
