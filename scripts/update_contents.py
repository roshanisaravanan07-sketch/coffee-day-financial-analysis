"""Reads the page number of each heading from the PDF and saves it for the contents page. Run between two builds of the report."""
import json,re,subprocess,sys,os
ROOT=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
pages=subprocess.run(['pdftotext','-layout',sys.argv[1],'-'],capture_output=True,text=True).stdout.split('\f')
norm=lambda x:re.sub(r'\s+',' ',x).strip(); out={}
for hd in json.load(open(f'{ROOT}/data/report_headings.json')):
    out[hd]=next((i+1 for i,pg in enumerate(pages) if i>0 and any(norm(l)==hd for l in pg.split('\n'))),'')
json.dump(out,open(f'{ROOT}/data/report_pages.json','w'),ensure_ascii=False,indent=0); print([k for k,v in out.items() if v==''] or 'all headings found')
