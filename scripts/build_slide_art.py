"""Draws the slide backgrounds. The figures in the texture and the falling line are real values from the workbook."""
import os,openpyxl,numpy as np
from PIL import Image,ImageDraw,ImageFont,ImageFilter
ROOT=os.path.dirname(os.path.dirname(os.path.abspath(__file__))); W,H=2400,1350; FT=f'{ROOT}/assets/fonts/'
wb=openpyxl.load_workbook(f'{ROOT}/Coffee_Day_Financial_Model.xlsx',data_only=True)
rows=[[wb[s].cell(r,c).value for c in range(3,12)] for s in('Balance_Sheet','Income_Statement','Cash_Flow') for r in range(5,45)]
rows=[[f'{abs(x):,.2f}' if x>=0 else f'({abs(x):,.2f})' for x in r] for r in rows if all(isinstance(x,(int,float)) for x in r) and sum(map(abs,r))>300]
debt=[wb['Balance_Sheet'].cell(47,c).value for c in range(3,12)]
def base(c1,c2,cx,cy,rad):
    y,x=np.mgrid[0:H,0:W]; d=np.clip(1-np.hypot((x/W-cx)*1.5,y/H-cy)/rad,0,1)[...,None]**1.4
    return Image.fromarray((np.array(c1)*(1-d)+np.array(c2)*d).astype('uint8'))
def numbers(size,ang,seed,op):
    L=Image.new('L',(3600,2700),0); D=ImageDraw.Draw(L); f=ImageFont.truetype(FT+'Oswald-Regular.ttf',size); k=seed
    for yy in range(0,2700,int(size*1.75)):
        r=rows[k%len(rows)]; k+=1
        for j in range(12): D.text((j*size*6.6+size*6,yy),r[j%9],font=f,fill=op,anchor='ra')
    L=L.rotate(ang,resample=Image.BICUBIC); return L.crop((600,675,600+W,675+H))
def hblur(im,n):
    a=np.asarray(im,dtype='float32'); c=np.cumsum(np.pad(a,((0,0),(n,n)),mode='edge'),axis=1); return Image.fromarray(np.clip((c[:,2*n:]-c[:,:-2*n])/(2*n),0,255)[:,:W].astype('uint8'))
def put(im,mask,col): im.paste(Image.new('RGB',(W,H),col),(0,0),mask); return im
def mul(m,arr): return Image.fromarray((np.asarray(m)*arr).astype('uint8'))
gx=np.linspace(0,1,W)[None,:]; gy=np.linspace(0,1,H)[:,None]
# cover: sharp figures on the left turn into motion on the right, with the fall in borrowings on top
im=base((6,14,34),(20,62,160),.86,.42,1.05); t=numbers(40,8,0,255); sharp=np.clip(1-(gx-.42)*2.6,0,1); fade=np.clip((gx-.02)*1.1,.10,1)
im=put(im,mul(t,sharp*fade*.20),(130,175,255)); b=hblur(hblur(t,46),46); im=put(im,mul(b,np.clip((gx-.38)*2,0,1)*.95),(120,175,255))
xs=np.linspace(1290,2290,9); mx=max(debt); ys=[1130-820*v/mx for v in debt]
from bisect import bisect
def pchip(x):
    i=min(max(bisect(list(xs),x)-1,0),7); h=xs[i+1]-xs[i]; d=[(ys[k+1]-ys[k])/h for k in range(8)]
    m=lambda k:0 if k in(0,8) and False else (d[0] if k==0 else d[7] if k==8 else 0 if d[k-1]*d[k]<=0 else 2*d[k-1]*d[k]/(d[k-1]+d[k])); s=(x-xs[i])/h
    return (1+2*s)*(1-s)**2*ys[i]+s*(1-s)**2*h*m(i)+s*s*(3-2*s)*ys[i+1]+s*s*(s-1)*h*m(i+1)
pts=[(x,pchip(x)) for x in np.linspace(xs[0],xs[-1],600)]
A=Image.new('L',(W,H),0); ImageDraw.Draw(A).polygon(pts+[(xs[-1],1130),(xs[0],1130)],fill=255); im=put(im,mul(A,np.clip(1.15-gy*1.15,0,1)*.42),(90,160,255))
for w_,bl,op in((34,34,.9),(16,12,.9),(7,0,1)):
    g=Image.new('L',(W,H),0); ImageDraw.Draw(g).line(pts,fill=255,width=w_,joint='curve'); g=g.filter(ImageFilter.GaussianBlur(bl)) if bl else g; im=put(im,mul(g,op),(120,185,255) if bl else (240,248,255))
D=ImageDraw.Draw(im)
for i in(1,8): D.ellipse((xs[i]-15,ys[i]-15,xs[i]+15,ys[i]+15),fill=(255,255,255))
im.save(f'{ROOT}/assets/slide_cover.jpg',quality=90); print('label positions (inches): peak',round(xs[1]/180,2),round(ys[1]/180,2),'end',round(xs[8]/180,2),round(ys[8]/180,2))
def field(name,c1,c2,cx,cy,size,ang,seed,op):
    i=base(c1,c2,cx,cy,1.0); t=numbers(size,ang,seed,255); r=np.clip(np.hypot((gx-.5)*1.25,(gy-.5)*1.1)*1.7-.18,0,1)
    i=put(i,mul(hblur(t,26),r*op),(120,170,255)); i=put(i,mul(t,r*op*.55),(150,190,255)); i.save(f'{ROOT}/assets/{name}.jpg',quality=90)
field('slide_hero',(5,12,30),(27,79,216),.5,.5,64,-8,20,.42); field('slide_close',(5,12,30),(18,52,140),.5,.55,46,8,40,.34)
