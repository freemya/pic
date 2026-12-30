from PIL import Image, ImageDraw, ImageFont, ImageFilter, ImageChops
import numpy as np, random, math
from pathlib import Path

W,H=1600,1100
random.seed(73)
Y,X=np.mgrid[0:H,0:W]
rad=np.sqrt(((X-820)/1320)**2+((Y-540)/960)**2)
base=np.zeros((H,W,3),np.float32)
base[:,:,0]=3+8*np.exp(-rad*3)
base[:,:,1]=6+13*np.exp(-rad*2.3)
base[:,:,2]=18+38*np.exp(-rad*2)
# Layered procedural nebula: correlated noise at several scales.
noise=np.zeros((H,W),np.float32)
for scale,amp in [(24,.42),(55,.27),(115,.17),(230,.09)]:
    rng=np.random.default_rng(scale)
    small=(rng.random((max(2,H//scale),max(2,W//scale)))*255).astype('uint8')
    field=Image.fromarray(small).resize((W,H),Image.Resampling.BICUBIC).filter(ImageFilter.GaussianBlur(scale*.48))
    noise+=(np.asarray(field).astype(np.float32)/255-.47)*amp
neb=np.zeros_like(base)
for cx,cy,sx,sy,col in [
 (330,350,420,260,(25,65,180)),(1190,345,430,310,(100,25,165)),
 (810,800,490,245,(10,105,175)),(260,850,330,190,(70,25,135)),
 (1390,820,290,210,(25,50,135))]:
    d=((X-cx)/sx)**2+((Y-cy)/sy)**2
    cloud=np.exp(-d*1.55)*np.clip(.55+noise*3,0,1.2)
    m=np.clip((cloud-.04)*1.8,0,1)
    for k in range(3): neb[:,:,k]+=m*col[k]
arr=np.clip(base+neb,0,255).astype('uint8')
im=Image.fromarray(arr,'RGB').convert('RGBA')
def glow(box,color,blur):
    z=Image.new('RGBA',(W,H)); ImageDraw.Draw(z).ellipse(box,fill=color)
    return z.filter(ImageFilter.GaussianBlur(blur))
im=Image.alpha_composite(im,glow((430,170,1240,980),(25,95,255,48),125))
im=Image.alpha_composite(im,glow((660,320,980,760),(0,210,255,35),75))
# Fine star field and a few diffraction stars.
stars=Image.new('RGBA',(W,H)); sd=ImageDraw.Draw(stars)
for _ in range(1450):
    x=random.randrange(W); y=random.randrange(H)
    r=random.choices([.6,1,1.5,2,2.8],[.48,.30,.15,.06,.01])[0]
    c=random.choice([(175,205,255,190),(225,235,255,220),(105,160,255,165),(255,220,175,160)])
    sd.ellipse((x-r,y-r,x+r,y+r),fill=c)
    if r>2:
        sd.line((x-6,y,x+6,y),fill=(150,195,255,75),width=1)
        sd.line((x,y-6,x,y+6),fill=(150,195,255,75),width=1)
im=Image.alpha_composite(im,stars)
# Orbital mechanics, luminous arcs and nodes.
orb=Image.new('RGBA',(W,H)); od=ImageDraw.Draw(orb)
for box,a,b,w,c in [
 ((385,210,1225,945),195,345,3,(80,185,255,175)),
 ((440,160,1170,1000),15,165,2,(165,115,255,145)),
 ((515,255,1105,885),205,335,2,(255,202,120,135)),
 ((320,345,1290,790),205,335,1,(75,220,255,95))]:
    od.arc(box,a,b,fill=c,width=w)
for x,y in [(505,285),(1165,390),(475,760),(1110,815),(800,205)]:
    od.ellipse((x-5,y-5,x+5,y+5),fill=(195,230,255,240))
    od.ellipse((x-13,y-13,x+13,y+13),outline=(80,180,255,125),width=2)
im=Image.alpha_composite(im,orb.filter(ImageFilter.GaussianBlur(1)))
# Central faceted cosmic cube with three illuminated planes.
A=(800,245); B=(1045,385); C=(800,525); D=(555,385); E=(555,665); F=(800,810); G=(1045,665)
halo=Image.new('RGBA',(W,H)); ImageDraw.Draw(halo).ellipse((465,220,1135,930),fill=(0,145,255,95))
im=Image.alpha_composite(im,halo.filter(ImageFilter.GaussianBlur(100)))
def plane(poly,top,bottom,seed):
    mask=Image.new('L',(W,H)); ImageDraw.Draw(mask).polygon(poly,fill=255)
    yy,xx=np.mgrid[0:H,0:W]; t=np.clip((yy-220)/680,0,1)
    n=np.random.default_rng(seed).random((H,W))
    a=np.zeros((H,W,4),dtype=np.uint8)
    for k in range(3): a[:,:,k]=np.clip(top[k]*(1-t)+bottom[k]*t+(n-.5)*19,0,255)
    a[:,:,3]=255
    z=Image.fromarray(a,'RGBA'); z.putalpha(ImageChops.multiply(z.getchannel('A'),mask))
    return z
left=[A,D,E,F]; right=[A,B,G,F]; top=[A,B,C,D]
im=Image.alpha_composite(im,plane(left,(30,100,190),(4,15,55),11))
im=Image.alpha_composite(im,plane(right,(35,160,210),(5,25,80),12))
im=Image.alpha_composite(im,plane(top,(125,205,250),(25,65,155),13))
d=ImageDraw.Draw(im)
d.polygon([(800,245),(800,525),(690,465),(690,315)],fill=(80,165,230,55))
d.polygon([(800,245),(910,315),(910,465),(800,525)],fill=(205,235,255,40))
d.polygon([(555,385),(800,525),(690,665),(555,585)],fill=(0,8,40,80))
d.polygon([(1045,385),(800,525),(920,665),(1045,585)],fill=(0,15,55,75))
# Inlaid star maps, crystalline micro-facets and etched lines.
for poly,bounds,seed in [(left,(585,410,765,650),21),(right,(835,410,1015,650),22),(top,(645,285,955,485),23)]:
    lay=Image.new('RGBA',(W,H)); q=ImageDraw.Draw(lay)
    rng=random.Random(seed)
    x0,y0,x1,y1=bounds
    for _ in range(125):
        x=rng.randint(x0,x1); y=rng.randint(y0,y1); r=rng.choice([1,1,2,3])
        q.ellipse((x-r,y-r,x+r,y+r),fill=(195,230,255,rng.randint(65,190)))
    for _ in range(16):
        x=rng.randint(x0,x1); y=rng.randint(y0,y1)
        q.line((x,y,x+rng.randint(-55,55),y+rng.randint(-35,35)),fill=(105,215,255,75),width=1)
    mask=Image.new('L',(W,H)); ImageDraw.Draw(mask).polygon(poly,fill=255)
    lay.putalpha(ImageChops.multiply(lay.getchannel('A'),mask))
    im=Image.alpha_composite(im,lay)
# Beveled cyan edges, gold energy seams.
edge=Image.new('RGBA',(W,H)); e=ImageDraw.Draw(edge)
for p,q in [(A,B),(B,G),(G,F),(F,E),(E,D),(D,A),(A,C),(C,B),(D,F),(F,B)]:
    e.line((p,q),fill=(120,225,255,245),width=5)
im=Image.alpha_composite(im,edge.filter(ImageFilter.GaussianBlur(17)))
im=Image.alpha_composite(im,edge)
d=ImageDraw.Draw(im)
for p,q in [(A,C),(C,B),(D,F),(F,B)]: d.line((p,q),fill=(255,207,125,190),width=2)
# Core prism and internal bloom.
core=Image.new('RGBA',(W,H)); ImageDraw.Draw(core).ellipse((720,420,880,600),fill=(80,220,255,115))
im=Image.alpha_composite(im,core.filter(ImageFilter.GaussianBlur(45)))
prism=Image.new('RGBA',(W,H)); p=ImageDraw.Draw(prism)
p.polygon([(800,385),(850,500),(800,620),(750,500)],fill=(165,240,255,125),outline=(230,250,255,245),width=3)
p.polygon([(800,385),(800,620),(750,500)],fill=(25,145,235,155))
p.polygon([(800,385),(850,500),(800,620)],fill=(220,248,255,135))
im=Image.alpha_composite(im,prism.filter(ImageFilter.GaussianBlur(2)))
im=Image.alpha_composite(im,prism)
# Orbiting energy particles.
pts=Image.new('RGBA',(W,H)); pd=ImageDraw.Draw(pts)
for _ in range(220):
    t=random.random()*math.tau; rr=random.uniform(245,425)
    x=800+math.cos(t)*rr*.78; y=525+math.sin(t)*rr*.58
    r=random.choice([1,1.5,2,3])
    pd.ellipse((x-r,y-r,x+r,y+r),fill=random.choice([(70,210,255,190),(155,115,255,185),(255,205,120,180)]))
im=Image.alpha_composite(im,pts.filter(ImageFilter.GaussianBlur(.5)))
# Editorial title system and six capability callouts.
font='/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf'
bold='/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf'
serif='/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf'
def F(path,size): return ImageFont.truetype(path,size)
txt=Image.new('RGBA',(W,H)); t=ImageDraw.Draw(txt)
t.text((88,62),'A COSMIC ARTIFACT  /  CLASSIFIED: OMEGA',font=F(font,20),fill=(145,200,245,235))
t.line((88,104,1512,104),fill=(100,165,225,95),width=1)
t.text((82,122),'THE COSMIC CUBE',font=F(serif,59),fill=(240,247,255,255),stroke_width=1,stroke_fill=(105,170,255,110))
t.text((94,202),'COSMIC CUBE  /  THE ARCHITECT OF REALITY',font=F(font,18),fill=(135,205,245,240))
for x,w in [(90,265),(1245,265)]: t.line((x,310,x+w,310),fill=(120,190,245,155),width=2)
t.text((92,330),'SIX DOMAINS',font=F(bold,15),fill=(255,205,125,255))
items=[('01  SPACE','Fold distance. Cross worlds.'),('02  TIME','Rewind. Accelerate. Suspend.'),('03  ENERGY','Harvest the infinite.'),('04  REALITY','Rewrite the laws of nature.')]
y=370
for a,b in items:
    t.text((92,y),a,font=F(bold,15),fill=(220,235,255,250))
    t.text((92,y+25),b,font=F(font,14),fill=(145,185,220,240)); y+=75
t.text((1245,330),'BEYOND LIMITS',font=F(bold,15),fill=(255,205,125,255))
items=[('05  MULTIVERSE','Open doors to parallel realms.'),('06  RESONANCE','Unite mind and artifact.'),('OMEGA STATE','Consciousness becomes one.'),('APPLICATION','Explore. Create. Transcend.')]
y=370
for a,b in items:
    t.text((1245,y),a,font=F(bold,15),fill=(220,235,255,250))
    t.text((1245,y+25),b,font=F(font,14),fill=(145,185,220,240)); y+=75
t.line((88,975,1512,975),fill=(100,165,225,95),width=1)
t.text((92,997),'SPACE  •  TIME  •  ENERGY  •  REALITY  •  MULTIVERSE  •  CONSCIOUSNESS',font=F(font,15),fill=(165,200,230,240))
t.text((1290,997),'UNIVERSE // 001',font=F(bold,14),fill=(255,210,130,235))
im=Image.alpha_composite(im,txt)
# Vignette, cinematic contrast and final sharpening.
rgb=np.asarray(im.convert('RGB')).astype(np.float32)
v=np.clip(1-.29*np.clip(rad-.25,0,1)**1.4,.68,1)
rgb*=v[:,:,None]; rgb[:,:,0]*=1.035; rgb[:,:,1]*=1.01
out=Image.fromarray(np.clip(rgb,0,255).astype('uint8'),'RGB').filter(ImageFilter.UnsharpMask(1.5,125,3))
target=Path('presentation/branches/images/cosmic-cube-premium.png')
target.parent.mkdir(parents=True,exist_ok=True)
out.save(target,format='PNG',optimize=True,dpi=(300,300))
print(f'Generated {target}: {target.stat().st_size} bytes, {W}x{H}')
