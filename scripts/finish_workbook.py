"""Turns off Excel's green 'inconsistent formula' hints, which appear because the model uses INDEX lookups."""
import sys,zipfile,re,shutil
f=sys.argv[1]; t=f+'.tmp'
with zipfile.ZipFile(f) as a, zipfile.ZipFile(t,'w',zipfile.ZIP_DEFLATED) as b:
    for i in a.infolist():
        d=a.read(i.filename)
        if re.match(r'xl/worksheets/sheet\d+\.xml$',i.filename) and b'<ignoredErrors' not in d:
            tag=b'<ignoredErrors><ignoredError sqref="A1:Z200" formula="1" formulaRange="1"/></ignoredErrors>'
            m=re.search(rb'<drawing |<legacyDrawing |<tableParts|</worksheet>',d); d=d[:m.start()]+tag+d[m.start():]
        b.writestr(i,d)
shutil.move(t,f)
