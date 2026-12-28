"""Finishes the presentation: embeds the fonts, adds transitions and animations. Run after build_presentation.js."""
import zipfile,re,os,shutil
from lxml import etree
ROOT=os.path.dirname(os.path.dirname(os.path.abspath(__file__))); F=f'{ROOT}/Coffee_Day_Presentation.pptx'
P='http://schemas.openxmlformats.org/presentationml/2006/main'; A='http://schemas.openxmlformats.org/drawingml/2006/main'; q=lambda t:'{%s}%s'%(P,t)
FX={'fade':(10,0,'fade'),'left':(22,8,'wipe(left)'),'up':(22,4,'wipe(down)'),'zoom':(53,16,'fade'),'rise':(42,0,'fade')}
def rows(k,n_): return [z for i in range(1,n_+1) for z in((f'Num{i}{k}','rise','after',.35),(f'Row{i}{k}','rise','with',.35))+(((f'Line{i}{k}','fade','with',.35),) if i>1 else ())]
cards=lambda n_:[(f'Card{i}','rise','after',.45) for i in range(1,n_+1)]
# (shape, effect, start, seconds, chart build). Everything runs by itself: one key press per slide
PLAN={1:[('Eyebrow','fade','after',.4),('Company','fade','with',.4),('title','left','after',.8),('Quote','fade','after',.7),('Peak','zoom','after',.4),('End','zoom','after',.4),('Author','fade','after',.4),('Built','fade','with',.4)],
2:rows('L',3)+[('EyebrowR','fade','after',.3),('TitleR','zoom','with',.5)]+rows('R',3),
3:cards(3)+[('Quote','left','after',.8)],
4:[('Chart','up','after',.22,'category')]+cards(2),
5:[('Chart','up','after',.6,'series'),('Big','zoom','after',.5),('Body','fade','after',.4),('Quote','left','after',.7)],
6:[('Chart','up','after',.6,'series')]+rows('',3),
7:[('Eyebrow','fade','after',.3),('title','zoom','after',.7),('Body','fade','after',.5),('Quote','left','after',.8)],
8:[('Chart','up','after',.6,'series'),('Head','fade','after',.3)]+rows('',4),
9:[('Chart','up','after',.4,'category'),('Head','fade','after',.3)]+rows('',3),
10:[('Track','left','after',.8)]+[z for i in range(1,6) for z in((f'Dot{i}','zoom','after',.25),(f'Event{i}','rise','with',.4))]+[('Quote','left','after',.8)],
11:cards(3)+[('Quote','left','after',.8),('Star','fade','after',.3)],
12:[('Chart','fade','after',.6,'series'),('Big','zoom','after',.6),('Body','fade','after',.4),('Quote','left','after',.7)],
13:[('Chart','up','after',.45,'category')]+rows('',4)+[('Gap','zoom','after',.5)],
14:[z for i in range(1,4) for z in((f'Bar{i}','left','after',.35),(f'Col{i}','rise','with',.45))]+[('Quote','left','after',.8)],
15:[('title','zoom','after',.7),('Quote','fade','after',.7),('Author','rise','after',.4),('Skills','rise','with',.4),('Disclaimer','fade','after',.4)]}
WATERFALL=9
def slide(xml,no):
    root=etree.fromstring(xml); items=[]
    for k_,e in enumerate(root.iter(q('cNvPr')),1): e.set('id',str(k_))          # give every object its own number
    for e in root.iter(q('cNvPr')): items.append((e.get('name'),e.get('id'),e.getparent().getparent()))
    def find(nm):
        for n_,i,el in items:
            if el.tag==q('spTree'): continue          # that is the whole slide, not a shape
            ph=el.find('.//'+q('ph'))
            if (nm=='title' and ph is not None and ph.get('type')=='title') or n_==nm: return i,el
        raise SystemExit(f'slide {no}: no shape called {nm}: {[x[0] for x in items]}')
    cid=[2]; nid=lambda:(cid.__setitem__(0,cid[0]+1),cid[0])[1]; clicks=[]; bld=[]
    def eff(sp,fx,node,dur,tgt,grp):
        t=f'<p:tgtEl><p:spTgt spid="{sp}">{tgt}</p:spTgt></p:tgtEl>' if tgt else f'<p:tgtEl><p:spTgt spid="{sp}"/></p:tgtEl>'; ms=int(dur*1000); pid,sub,flt=FX[fx]; g=' grpId="0"' if grp else ''
        x=f'<p:par><p:cTn id="{nid()}" presetID="{pid}" presetClass="entr" presetSubtype="{sub}" fill="hold"{g} nodeType="{node}"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="{nid()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>{t}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>'
        mv={'zoom':[('ppt_w','<p:fltVal val="0"/>','#ppt_w'),('ppt_h','<p:fltVal val="0"/>','#ppt_h')],'rise':[('ppt_x','<p:strVal val="#ppt_x"/>','#ppt_x'),('ppt_y','<p:strVal val="#ppt_y+.06"/>','#ppt_y')]}.get(fx,[])
        an=''.join(f'<p:anim calcmode="lin" valueType="num"><p:cBhvr><p:cTn id="{nid()}" dur="{ms}" fill="hold"/>{t}<p:attrNameLst><p:attrName>{at}</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val>{f0}</p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="{f1}"/></p:val></p:tav></p:tavLst></p:anim>' for at,f0,f1 in mv)
        fd=f'<p:animEffect transition="in" filter="{flt}"><p:cBhvr><p:cTn id="{nid()}" dur="{ms}"/>{t}</p:cBhvr></p:animEffect>'
        return x+(fd+an if fx=='rise' else an+fd)+'</p:childTnLst></p:cTn></p:par>'
    def add(sp,fx,start,dur,tgt='',grp=True):
        if start=='click' or not clicks: clicks.append({'auto':start!='click','t':0,'g':[]})
        c=clicks[-1]; e=(sp,fx,{'click':'clickEffect','after':'afterEffect','with':'withEffect'}[start],dur,tgt,grp); ms=int(dur*1000)
        if start=='with' and c['g']: c['g'][-1][1].append(e); c['t']=max(c['t'],c['g'][-1][0]+ms)
        else: c['g'].append([c['t'],[e]]); c['t']+=ms
    for it in PLAN[no]:
        nm,fx,start,dur=it[:4]; mode=it[4] if len(it)>4 else ''; sp,el=find(nm)
        if mode:
            x_=CH[no]; ns=len(re.findall('<c:ser>',x_)); nc=int(re.search(r'<c:cat>.*?<c:ptCount val="(\d+)"',x_,re.S)[1]); g=lambda s_,c_,b:f'<p:graphicEl><a:chart seriesIdx="{s_}" categoryIdx="{c_}" bldStep="{b}"/></p:graphicEl>'
            add(sp,'fade',start,.3,g(-3,-3,'gridLegend'))
            for k in range(ns if mode=='series' else nc): add(sp,fx,'after',dur,g(k,-4,'series') if mode=='series' else g(-4,k,'category'))
            bld.append(f'<p:bldGraphic spid="{sp}" grpId="0"><p:bldSub><a:bldChart bld="{mode}"/></p:bldSub></p:bldGraphic>')
        else:
            sh=el.tag==q('sp'); add(sp,fx,start,dur,'',sh)
            if sh: bld.append(f'<p:bldP spid="{sp}" grpId="0"'+(' animBg="1"' if el.find(q('spPr')+'/{%s}solidFill'%A) is not None else '')+'/>')
    body=''
    for c in clicks:
        o=nid(); cond='<p:cond delay="indefinite"/>'+('<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond>' if c['auto'] else ''); inner=''
        for t0,es in c['g']: inner+=f'<p:par><p:cTn id="{nid()}" fill="hold"><p:stCondLst><p:cond delay="{t0}"/></p:stCondLst><p:childTnLst>'+''.join(eff(*e) for e in es)+'</p:childTnLst></p:cTn></p:par>'
        body+=f'<p:par><p:cTn id="{o}" fill="hold"><p:stCondLst>{cond}</p:stCondLst><p:childTnLst>{inner}</p:childTnLst></p:cTn></p:par>'
    tim=f'<p:timing xmlns:p="{P}" xmlns:a="{A}"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>{body}</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst><p:bldLst>{"".join(bld)}</p:bldLst></p:timing>'
    for t in('transition','timing'):
        for e in root.findall(q(t)): root.remove(e)
    tr=etree.fromstring(f'<p:transition xmlns:p="{P}" spd="med">'+('<p:push dir="l"/>' if no in(2,4,9,11) else '<p:fade/>')+'</p:transition>')
    k=max(list(root).index(e) for e in root if e.tag in(q('cSld'),q('clrMapOvr'))); root.insert(k+1,tr); root.insert(k+2,etree.fromstring(tim))
    return etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True)
def waterfall(x):
    parts=re.split(r'(<c:ser>.*?</c:ser>)',x,flags=re.S); k=0                    # hide the invisible base bars; white labels on dark bars
    for i,t in enumerate(parts):
        if t.startswith('<c:ser>'):
            if k==0: t=re.sub(r'<c:dLbls>.*?</c:dLbls>','<c:dLbls><c:delete val="1"/></c:dLbls>',t,flags=re.S); t=re.sub(r'<c:spPr>.*?</c:spPr>','<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>',t,count=1,flags=re.S)
            if k==1: t=re.sub(r'(<c:dLbls>.*?<a:schemeClr val=")\w+(")',r'\1bg1\2',t,count=1,flags=re.S)
            if k==1: t=t.replace('<c:dLbls>','<c:dLbls><c:dLbl><c:idx val="4"/><c:delete val="1"/></c:dLbl>',1)   # shown in the axis label instead
            parts[i]=t; k+=1
    return ''.join(parts)
FONTS=[('DM Sans',[('regular','DMSans-Regular'),('bold','DMSans-Bold')]),('Oswald',[('regular','Oswald-Regular'),('bold','Oswald-Bold')]),('Cormorant Garamond',[('italic','CormorantGaramond-Italic'),('boldItalic','CormorantGaramond-BoldItalic')])]
z=zipfile.ZipFile(F); CH={}
for no in PLAN:
    m=re.findall(r'charts/(chart\d+\.xml)',z.read(f'ppt/slides/_rels/slide{no}.xml.rels').decode())
    if m: CH[no]=z.read('ppt/charts/'+m[0]).decode()
    if no==WATERFALL: WF='ppt/charts/'+m[0]
with zipfile.ZipFile(F+'.tmp','w',zipfile.ZIP_DEFLATED) as o:
    for i in z.infolist():
        if i.filename.endswith('/') or 'ppt/fonts/' in i.filename: continue
        b=z.read(i.filename); m=re.fullmatch(r'ppt/slides/slide(\d+)\.xml',i.filename)
        if m: b=slide(b,int(m[1]))
        elif i.filename==WF: b=waterfall(b.decode()).encode()
        elif i.filename=='[Content_Types].xml' and b'fntdata' not in b: b=re.sub(rb'(<Types[^>]*>)',rb'\1<Default Extension="fntdata" ContentType="application/x-fontdata"/>',b,count=1)
        elif i.filename=='ppt/_rels/presentation.xml.rels': b=b.replace(b'</Relationships>',''.join(f'<Relationship Id="rIdF{n_}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/font" Target="fonts/font{n_}.fntdata"/>' for n_ in range(1,7)).encode()+b'</Relationships>')
        elif i.filename=='ppt/presentation.xml':
            k=0; x=''
            for fam,fs in FONTS:
                x+=f'<p:embeddedFont><p:font typeface="{fam}"/>'
                for tag,_ in fs: k+=1; x+=f'<p:{tag} r:id="rIdF{k}"/>'
                x+='</p:embeddedFont>'
            t=b.decode(); t=re.sub(r'(<p:notesSz[^>]*/>)',r'\1<p:embeddedFontLst>'+x+'</p:embeddedFontLst>',t,count=1); assert 'embeddedFontLst' in t; b=re.sub(r'<p:presentation ','<p:presentation embedTrueTypeFonts="1" ',t,count=1).encode()
        o.writestr(i.filename,b)
    k=0
    for fam,fs in FONTS:
        for _,fn in fs: k+=1; o.write(f'{ROOT}/assets/fonts/{fn}.fntdata',f'ppt/fonts/font{k}.fntdata')
z.close(); shutil.move(F+'.tmp',F); print('animations added to',len(PLAN),'slides; 6 fonts embedded')
