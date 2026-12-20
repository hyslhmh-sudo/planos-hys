from PIL import Image, ImageDraw, ImageFont
import glob
fonts=['/home/claude/anx/sec/pjs700.ttf']
F=lambda s: ImageFont.truetype(fonts[0],s)
S={'pb':[('Sector A',(2333,1475,2692,3292),'#E53935'),('Sector B',(1092,1475,2321,1831),'#1E88E5'),('Sector B1',(1093,2011,2321,2332),'#8E24AA'),('Sector C',(1094,2870,2326,3291),'#43A047'),('Sector D',(718,1475,1083,3290),'#FB8C00'),('Sector E',(96,730,586,2686),'#00897B')],
'pa':[('Sector A',(2313,1477,2646,3315),'#E53935'),('Sector B',(1074,1477,2306,1836),'#1E88E5'),('Sector B1',(1075,2014,2301,2335),'#8E24AA'),('Sector C',(1074,2889,2307,3304),'#43A047'),('Sector D',(700,1477,1063,3280),'#FB8C00')]}
T={'pb':'Sectores de incendio · Planta baja','pa':'Sectores de incendio · Planta alta'}
for k,rs in S.items():
  im=Image.open('/home/claude/circuitos/pub/planos/fp-hmh-%s.jpg'%k).convert('RGB')
  ov=Image.new('RGBA',im.size,(0,0,0,0));d=ImageDraw.Draw(ov)
  for n,(a,b,c,e),col in rs:
    rgb=tuple(int(col[i:i+2],16) for i in (1,3,5))
    d.rectangle((a,b,c,e),fill=rgb+(70,),outline=rgb+(255,),width=10)
  im=Image.alpha_composite(im.convert('RGBA'),ov);d=ImageDraw.Draw(im)
  for n,(a,b,c,e),col in rs:
    f=F(70);w=d.textlength(n,font=f);cx,cy=(a+c)/2,(b+e)/2
    d.rounded_rectangle((cx-w/2-20,cy-50,cx+w/2+20,cy+50),18,fill=col)
    d.text((cx-w/2,cy-40),n,font=f,fill='white')
  xs=[r[1][0] for r in rs]+[r[1][2] for r in rs];ys=[r[1][1] for r in rs]+[r[1][3] for r in rs]
  box=(max(min(xs)-80,0),max(min(ys)-80,0),min(max(xs)+80,im.width),min(max(ys)+80,im.height))
  im=im.crop(box).convert('RGB')
  hdr=Image.new('RGB',(im.width,140),'white');dh=ImageDraw.Draw(hdr);dh.text((20,30),T[k],font=F(80),fill='#0D313F')
  o=Image.new('RGB',(im.width,im.height+140),'white');o.paste(hdr,(0,0));o.paste(im,(0,140))
  o.thumbnail((1600,1600));o.save('sectores-%s.jpg'%k,quality=80)
  print(k,o.size)
