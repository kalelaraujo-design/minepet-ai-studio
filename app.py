"""Minepet AI Studio 15.0 — renderização procedural cinematográfica.
Execute com: streamlit run app.py
Teste local: python app.py --demo teste.mp4 --quality 720
"""
import roteiros as rt
import cinema as cine
from PIL import ImageOps
import argparse
import functools
import math
import os
import random
import re
import shutil
import subprocess
import tempfile
import unicodedata
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont, ImageFilter

PROFILES = {
    "540": (540, 960, 24, 21),
    "720": (720, 1280, 30, 19),
    "1080": (1080, 1920, 30, 18),
}
TAU = math.tau
PALETTES = {
    "forest": {
        "sky": ((19, 65, 93), (247, 199, 119)), "fog": (124, 172, 153),
        "ground": (60, 102, 75), "path": (136, 113, 80),
        "light": (1.04, 1.00, .88), "glow": (255, 211, 128),
        "name": "Floresta ancestral",
    },
    "ruins": {
        "sky": ((15, 21, 51), (117, 125, 181)), "fog": (96, 111, 156),
        "ground": (55, 65, 86), "path": (112, 123, 141),
        "light": (.86, .91, 1.12), "glow": (104, 212, 255),
        "name": "Ruínas esquecidas",
    },
    "cave": {
        "sky": ((13, 11, 33), (53, 39, 89)), "fog": (77, 58, 120),
        "ground": (52, 46, 80), "path": (96, 78, 131),
        "light": (.91, .88, 1.17), "glow": (104, 232, 255),
        "name": "Caverna de cristais",
    },
    "mountain": {
        "sky": ((46, 63, 118), (255, 182, 139)), "fog": (158, 163, 192),
        "ground": (94, 109, 130), "path": (149, 155, 167),
        "light": (1.13, .99, .92), "glow": (255, 199, 126),
        "name": "Montanhas do amanhecer",
    },
}
KEYWORDS = {
    "forest": ("florest", "bosque", "selva", "arvore", "mata"),
    "ruins": ("ruina", "portal", "castelo", "templo", "torre", "cidade", "reino"),
    "cave": ("caverna", "gruta", "cristal", "mina", "subterr"),
    "mountain": ("montanha", "pico", "neve", "montes", "penhasco"),
}


def clamp(x, lo=0, hi=1):
    return max(lo, min(hi, x))


def mix(a, b, t):
    return tuple(int(clamp(x + (y-x)*t, 0, 255)) for x, y in zip(a, b))


def smooth(t):
    t = clamp(t)
    return t*t*(3-2*t)


def normalize_text(s):
    return "".join(c for c in unicodedata.normalize("NFKD", s.lower())
                   if not unicodedata.combining(c))


@functools.lru_cache(maxsize=24)
def font(size, bold=True):
    for path in ("DejaVuSans-Bold.ttf" if bold else "DejaVuSans.ttf",
                 "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf" if bold else "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"):
        try: return ImageFont.truetype(path,size)
        except OSError: pass
    return ImageFont.load_default(size=size)


def wrap(draw, value, f, width):
    lines, line = [], ""
    for word in value.split():
        while draw.textlength(word,font=f)>width and len(word)>1:
            cut=len(word)-1
            while cut>1 and draw.textlength(word[:cut],font=f)>width:
                cut-=1
            if line: lines.append(line); line=""
            lines.append(word[:cut]); word=word[cut:]
        trial=(line+" "+word).strip()
        if line and draw.textlength(trial,font=f)>width:
            lines.append(line);line=word
        else: line=trial
    if line: lines.append(line)
    return lines


@functools.lru_cache(maxsize=3)
def vignette(w,h):
    # Máscara suave, calculada uma única vez na escala reduzida.
    sw,sh=96,170
    mask=Image.new("L",(sw,sh))
    px=mask.load()
    for y in range(sh):
        for x in range(sw):
            r=math.sqrt(((x/(sw-1)-.5)*1.8)**2+((y/(sh-1)-.48)*1.55)**2)
            px[x,y]=int(105*clamp((r-.40)/.80)**1.6)
    return mask.resize((w,h),Image.Resampling.BILINEAR)


def ffmpeg_binary():
    try:
        import imageio_ffmpeg
        return imageio_ffmpeg.get_ffmpeg_exe()
    except (ImportError,RuntimeError):
        exe=shutil.which("ffmpeg")
        if exe: return exe
        raise RuntimeError("Instale imageio-ffmpeg no requirements.txt.")


# ---------- Motor cinematográfico 6.0: ilustração original em camadas ----------
import array
import wave
import json
import hashlib
from dataclasses import dataclass, asdict
from PIL import ImageEnhance, ImageChops

PROFILES.update({"540":(540,960,24,21),"720":(720,1280,30,18),"1080":(1080,1920,30,17)})
WORLD5={
 "forest":((11,35,55),(76,145,117),(119,205,157),(39,76,65)),
 "ruins":((12,19,53),(94,94,154),(103,205,255),(59,66,99)),
 "cave":((16,13,42),(75,49,112),(157,132,255),(53,43,81)),
 "mountain":((34,37,83),(226,142,103),(255,210,137),(91,100,133)),
 "sky":((12,17,53),(109,63,140),(255,197,99),(66,64,106)),
}
KEYWORDS["sky"]=("cidade flutuante","ilha flutuante","ilhas flutuantes","academia","cidade","escola","reino celestial")
PALETTES["sky"]={"name":"Cidadela nas nuvens"}

class Canvas:
    """Coordenadas artísticas 720 × 1280, rasterizadas em resolução nativa."""
    def __init__(self,img):
        self.img=img; self.d=ImageDraw.Draw(img);self.s=img.width/720
    def p(self,xy): return (round(xy[0]*self.s),round(xy[1]*self.s))
    def poly(self,pts,fill,outline=None,width=1):
        pts=[self.p(p) for p in pts];self.d.polygon(pts,fill=fill)
        if outline: self.d.line(pts+[pts[0]],fill=outline,width=max(1,round(width*self.s)),joint="curve")
    def line(self,pts,fill,width=1):
        self.d.line([self.p(p) for p in pts],fill=fill,width=max(1,round(width*self.s)),joint="curve")
    def rect(self,xy,fill,outline=None,width=1,r=0):
        box=(*self.p(xy[:2]),*self.p(xy[2:]))
        if r:self.d.rounded_rectangle(box,radius=max(1,round(r*self.s)),fill=fill,outline=outline,width=max(1,round(width*self.s)))
        else:self.d.rectangle(box,fill=fill,outline=outline,width=max(1,round(width*self.s)))
    def ellipse(self,xy,fill=None,outline=None,width=1):
        self.d.ellipse((*self.p(xy[:2]),*self.p(xy[2:])),fill=fill,outline=outline,width=max(1,round(width*self.s)))
    def text(self,xy,txt,size,fill="white",stroke=0,anchor="mm",bold=True):
        self.d.text(self.p(xy),txt,font=font(max(1,round(size*self.s)),bold),
            anchor=anchor,fill=fill,stroke_width=round(stroke*self.s),stroke_fill=(12,13,27))

def gradient_glow(img,cx,cy,r,col,alpha=160):
    # Máscara radial de transparência calculada numa camada pequena.
    sw,sh=max(1,img.width//6),max(1,img.height//6)
    lay=Image.new("RGBA",(sw,sh));d=ImageDraw.Draw(lay)
    k=sw/720
    for j in range(60,0,-1):
        f=j/60; rr=r*f*k
        op=round(alpha*(1-f*f)**1.8)
        d.ellipse((cx*k-rr,cy*k-rr,cx*k+rr,cy*k+rr),fill=(*col,op))
    return Image.alpha_composite(img.convert("RGBA"),lay.filter(ImageFilter.GaussianBlur(1.1)).resize(img.size,Image.Resampling.BILINEAR)).convert("RGB")

def block(c,x,y,w,h,depth,col,outline=(27,27,45)):
    c.poly([(x,y),(x+depth,y-depth),(x+w+depth,y-depth),(x+w,y)],mix(col,(245,244,229),.22),outline,1.4)
    c.poly([(x+w,y),(x+w+depth,y-depth),(x+w+depth,y+h-depth),(x+w,y+h)],mix(col,(12,15,31),.29),outline,1.4)
    c.rect((x,y,x+w,y+h),col,outline,1.4)

def tower(c,x,y,w,h,col,roof,windows=True):
    block(c,x,y-h,w,h,w*.19,col)
    c.poly([(x-5,y-h),(x+w*.53,y-h-w*.70),(x+w+8,y-h),(x+w*.85,y-h+7)],roof,(33,32,57),1.4)
    if windows:
        for yy in range(round(y-h+19),round(y-15),max(16,round(w*.68))):
            c.rect((x+w*.31,yy,x+w*.71,yy+w*.37),(244,201,119),r=2)
            c.line([(x+w*.50,yy),(x+w*.50,yy+w*.37)],mix(col,(12,12,30),.4),1)

def island(c,x,y,w,seed,dim=.0):
    rng=random.Random(seed)
    cols=[(53,139,171),(98,108,160),(50,133,117),(169,107,132),(179,141,74)]
    rock=mix((95,83,112),(22,28,56),dim)
    c.poly([(x,y),(x+w,y),(x+w*.91,y+w*.13),(x+w*.66,y+w*.34),
            (x+w*.49,y+w*.44),(x+w*.22,y+w*.27),(x+w*.07,y+w*.11)],rock,(30,32,57),2)
    c.poly([(x+w*.49,y+w*.44),(x+w*.56,y+w*.07),(x+w,y),(x+w*.91,y+w*.13),(x+w*.66,y+w*.34)],mix(rock,(22,29,49),.37))
    c.rect((x-5,y-18,x+w+5,y+1),mix((69,158,126),(24,28,55),dim),r=3)
    for j in range(4):
        bw=w*.16;bh=rng.uniform(.26,.55)*w
        tx=x+w*.075+j*w*.22
        tower(c,tx,y-18,bw,bh,mix(rng.choice(cols),(27,29,56),dim),mix((134,69,104),(27,29,56),dim))
    for j in range(3):
        xx=x+w*(.18+j*.24)
        c.line([(xx,y+6),(xx+w*.025,y+25),(xx-w*.018,y+46)],mix((91,127,134),(23,28,53),dim),2)

@functools.lru_cache(maxsize=5)
def illustrated_background(world,w,h):
    top,bottom,accent,floor=WORLD5[world]
    img=Image.new("RGB",(w,h));d=ImageDraw.Draw(img)
    for y in range(h):
        f=smooth(y/(h*.81))
        d.line((0,y,w,y),fill=mix(top,bottom,f))
    img=gradient_glow(img,405,530,460,accent,100)
    c=Canvas(img);rng=random.Random(241+list(WORLD5).index(world))
    # Céu estrelado + partículas de profundidade.
    if world!="forest":
        for _ in range(105):
            x,y=rng.uniform(8,712),rng.uniform(15,740);r=rng.choice((.6,1,1.5,2.15))
            c.ellipse((x-r,y-r,x+r,y+r),mix(top,(213,231,255),rng.uniform(.35,.82)))
    if world=="sky":
        island(c,-94,430,340,25,.34);island(c,322,260,270,15,.26)
        island(c,475,545,335,32,.10);island(c,55,720,255,13,.43)
        for x,y in [(30,305),(520,365),(168,202),(620,675)]:
            c.poly([(x,y),(x+70,y),(x+70,y+9),(x+110,y+9),(x+110,y+23),(x+25,y+23),(x+25,y+13),(x,y+13)],
                   mix(top,(189,190,216),.40))
    elif world in ("mountain","forest"):
        for level in range(3):
            col=mix(bottom,floor,.27+level*.19)
            pts=[(-80,930)]
            for j in range(9):
                pts.append((-80+j*112,630+rng.uniform(-200,80)+level*30))
            pts.extend([(800,930)])
            c.poly(pts,col)
        if world=="mountain":
            for x,y,bw in [(-90,420,370),(160,335,420),(485,450,350)]:
                c.poly([(x,880),(x+bw*.58,y),(x+bw,880)],mix(floor,(149,163,190),.35))
                c.poly([(x+bw*.58,y),(x+bw*.39,y+(880-y)*.36),(x+bw*.53,y+(880-y)*.27),(x+bw*.65,y+(880-y)*.41),(x+bw*.72,y+(880-y)*.36)],(211,225,237))
        else:
            for side in (0,1):
                for j in range(6):
                    x=(-55+j*70) if side==0 else (445+j*63)
                    ht=rng.uniform(210,440);base=820+rng.uniform(-120,35)
                    block(c,x,base-ht*.62,27,ht*.62,12,(99,73,62))
                    for off in (-25,24):
                        block(c,x+off,base-ht,76,ht*.42,18,rng.choice([(47,126,94),(46,113,98),(68,146,104)]))
    elif world=="ruins":
        for side in (-1,1):
            x=70 if side==-1 else 552
            for j in range(7):
                block(c,x,790-j*52,81,48,26,mix((103,120,165),top,j*.025))
            block(c,x-5,400,91,24,32,(143,149,187))
        block(c,155,395,407,42,35,(116,132,170))
        c.rect((177,442,550,827),mix(top,(75,111,178),.38),accent,3,r=15)
        for y in range(470,810,50): c.line([(195,y),(531,y)],mix(top,accent,.35),2)
    else:
        for side in (-1,1):
            x=-50 if side==-1 else 620
            for j in range(5):
                y=120+j*155
                c.poly([(x,y),(x+135,y-70),(x+190,y+48),(x+146,y+152),(x,y+170)],rng.choice([(46,34,79),(61,48,98),(74,50,107)]))
        for x,y,r in [(83,760,110),(620,790,145),(35,860,82),(680,860,65)]:
            c.poly([(x,y-r),(x+r*.30,y),(x,y+r*.28),(x-r*.26,y)],(82,177,224),(144,204,250),2)
            c.poly([(x,y-r),(x+r*.30,y),(x,y+r*.28)],(159,213,250))
    # Piso de mosaico com linhas de fuga e luz nos rejuntes.
    c.poly([(0,803),(720,803),(720,1280),(0,1280)],floor)
    for j in range(13):
        x=-1100+j*250
        c.line([(360+(x-360)*.12,803),(x,1280)],mix(floor,top,.30),1.6)
    for j in range(10):
        y=803+(j/9)**1.8*477
        c.line([(0,y),(720,y)],mix(floor,top,.36),2)
    for j in range(62):
        x=rng.uniform(0,720);y=rng.uniform(825,1280);r=(y-800)/65+2
        c.ellipse((x-r,y-r*.26,x+r,y+r*.26),mix(floor,(182,177,212),.19))
    return img

class Figure:
    def __init__(self,c,x,y,scale,tilt=0):
        self.c=c; self.x=x;self.y=y;self.scale=scale;self.tilt=tilt
    def point(self,p,angle=0,pivot=(0,0)):
        x,y=p;px,py=pivot
        if angle:
            dx,dy=x-px,y-py;co,si=math.cos(angle),math.sin(angle);x=px+dx*co-dy*si;y=py+dx*si+dy*co
        co,si=math.cos(self.tilt),math.sin(self.tilt)
        return (self.x+(x*co-y*si)*self.scale,self.y+(x*si+y*co)*self.scale)
    def poly(self,pts,col,edge=None,angle=0,pivot=(0,0),width=1.5):
        self.c.poly([self.point(p,angle,pivot) for p in pts],col,edge,width*self.scale)
    def rect(self,x,y,w,h,col,edge=None,angle=0,pivot=(0,0)):
        self.poly([(x,y),(x+w,y),(x+w,y+h),(x,y+h)],col,edge,angle,pivot)
    def line(self,pts,col,width=2,angle=0,pivot=(0,0)):
        self.c.line([self.point(p,angle,pivot) for p in pts],col,width*self.scale)
    def oval(self,x,y,rx,ry,col,edge=None):
        self.poly([(x+math.cos(i*TAU/28)*rx,y+math.sin(i*TAU/28)*ry) for i in range(28)],col,edge)
    def cuboid(self,x,y,w,h,depth,col,angle=0,pivot=(0,0)):
        edge=mix(col,(18,21,39),.64)
        self.poly([(x,y),(x+depth,y-depth),(x+w+depth,y-depth),(x+w,y)],mix(col,(255,248,220),.27),edge,angle,pivot)
        self.poly([(x+w,y),(x+w+depth,y-depth),(x+w+depth,y+h-depth),(x+w,y+h)],mix(col,(16,18,36),.31),edge,angle,pivot)
        self.rect(x,y,w,h,col,edge,angle,pivot)

def actor(c,x,y,scale,t,pose="idle",role="hero",expr="calm",tilt=0, costume=None):
    # Trajes e rostos originais, cada personagem tem sua própria silhueta.
    skins={"hero":(247,182,126),"guard":(209,155,125),"watch":(231,177,135)}
    clothes={"hero":(26,126,169),"guard":(119,78,169),"watch":(177,112,53)}
    hairs={"hero":(65,40,37),"guard":(55,47,89),"watch":(98,58,36)}
    skin=skins[role];coat=clothes[role];hair=hairs[role]
    if costume:
        skin=costume.skin; coat=costume.coat; hair=costume.hair
    bob=math.sin(t*3)*2.4
    if pose in ("walk","run"): bob-=7*abs(math.sin(t*(13 if pose=="run" else 8)))
    f=Figure(c,x,y+bob,scale,tilt)
    shadow=(15,17,35,100)
    swing=(.52*math.sin(t*13) if pose=="run" else .31*math.sin(t*8)) if pose in ("walk","run") else .02*math.sin(t*3)
    # Articulações com pivôs individuais nos quadris e ombros.
    for side in (-1,1):
        px=side*38
        angle=side*swing
        f.cuboid(px-33,-151,62,128,12,(53,68,102),angle,(px,-150))
        f.cuboid(px-35,-31,68,32,12,(35,42,61),angle,(px,-150))
        f.rect(px-35,-9,68,9,(137,164,174),None,angle,(px,-150))
    f.cuboid(-79,-317,158,173,18,coat)
    f.rect(-78,-163,156,18,(42,47,74),None)
    f.rect(-19,-163,38,20,(232,169,78),(60,48,47))
    f.rect(-6,-296,12,127,mix(coat,(196,233,237),.54))
    for side in (-1,1):
        f.poly([(side*15,-313),(side*64,-308),(side*48,-267),(side*16,-286)],mix(coat,(228,225,242),.19))
        ax=side*91;py=-296
        angle=-side*(.14+swing)
        if pose=="power":angle=-side*(.82+.14*math.sin(t*4))
        elif pose=="point":angle=side*(1.18 if side==1 else .15)
        elif pose=="jump":angle=-side*(.65+.20*math.sin(t*4))
        elif pose=="fight":angle=side*(.60+.38*math.sin(t*7+side))
        elif pose=="sit":angle=side*.43
        elif pose=="shock":angle=-side*1.20
        elif pose=="victory":angle=-side*(.30+.32*smooth(t))
        f.cuboid(ax-27,py,50,112,11,coat,angle,(ax,py))
        f.rect(ax-27,py+64,50,14,mix(coat,(229,232,235),.66),None,angle,(ax,py))
        f.cuboid(ax-27,py+112,50,42,10,skin,angle,(ax,py))
    # Pescoço, gola e um cachecol animado.
    f.cuboid(-48,-336,96,42,10,(213,120,64) if role=="hero" else (198,174,100))
    if role=="hero":
        wave1=12*math.sin(t*4);wave2=17*math.sin(t*4+.8)
        f.poly([(57,-329),(103,-325+wave1),(145,-338+wave2),(181,-320+wave1),
                (171,-290+wave1),(136,-308+wave2),(102,-297+wave1),(49,-303)],(224,117,58),(112,53,42),width=2)
        f.line([(65,-318),(103,-313+wave1),(145,-328+wave2),(173,-309+wave1)],(255,184,98),3)
    f.cuboid(-79,-475,158,154,19,skin)
    f.rect(-79,-344,158,23,mix(skin,(131,74,59),.26))
    # Orelhas e cabelo modelado em blocos.
    f.cuboid(-92,-413,17,38,6,skin)
    f.cuboid(76,-413,17,38,6,skin)
    f.cuboid(-83,-491,168,41,18,hair)
    if role=="hero":
        f.poly([(-84,-477),(-83,-512),(-49,-503),(-22,-520),(7,-505),(40,-517),(68,-500),(87,-505),(85,-470)],hair,(36,24,35))
        f.poly([(-83,-477),(-52,-470),(-32,-455),(-4,-475),(24,-460),(50,-478),(84,-462),(85,-484),(-83,-490)],mix(hair,(154,107,75),.15))
    elif role=="guard":
        f.rect(-86,-473,25,134,hair)
        f.rect(60,-473,25,134,hair)
        f.poly([(-114,-480),(-44,-498),(9,-572),(69,-499),(109,-480)],(100,82,152),(47,37,88),width=2.5)
        f.rect(-114,-485,227,19,(148,115,199),(50,42,90))
        f.poly([(7,-528),(16,-516),(7,-504),(-2,-516)],(251,208,117))
    else:
        f.rect(-80,-480,160,26,(138,86,44))
        f.poly([(-82,-481),(-55,-510),(40,-502),(80,-481)],hair,(65,43,35))
    # Animação de sobrancelha, piscar, olhos expressivos e boca.
    blink=(t%3.8)>3.65
    eye_h=2.5 if blink else (19 if expr=="surprise" else 15)
    for side in (-1,1):
        ex=side*34
        f.oval(ex,-408,17,eye_h,(255,250,233),(94,73,63))
        if not blink:
            f.oval(ex+2,-405,7.4,10.8,(201,159,53) if expr=="power" else (35,42,55))
            f.oval(ex+4,-411,3.1,3.1,(255,255,255))
        if expr in ("determined","power"):
            f.line([(ex-19,-436+side*7),(ex+19,-436-side*7)],hair,7.5)
        elif expr=="surprise":
            f.line([(ex-19,-441),(ex+17,-445)],hair,6)
        else:
            f.line([(ex-18,-433),(ex+17,-434)],hair,6)
    f.rect(-5,-392,12,19,mix(skin,(219,125,84),.32))
    if expr=="surprise": f.oval(0,-365,18,21,(99,48,53))
    elif expr in ("happy","determined","power"):
        f.line([(-21,-366),(-7,-359),(11,-358),(23,-371)],(106,56,53),6)
    else:
        speaking=max(0,math.sin(t*8.7))
        if speaking>.35:f.oval(0,-365,13,4+6*speaking,(111,62,49))
        else:f.line([(-13,-365),(14,-365)],(111,62,49),5)
    # Brilho da fivela/emblema.
    if role=="hero":
        f.poly([(0,-286),(15,-272),(0,-258),(-15,-272)],(244,194,88),(119,86,50),width=1.8)

def light_rings(img,x,y,t,level=1,burst=False,beam=False):
    accent=(102,234,247);amber=(255,206,109)
    img=gradient_glow(img,x,y,235+30*level,accent,135)
    if burst: img=gradient_glow(img,x,y,520,(170,137,255),175)
    over=Image.new("RGBA",img.size);c=Canvas(over)
    if burst:
        for k in range(15):
            a=k*TAU/15+t*.18
            rr=1000
            c.poly([(x,y),(x+math.cos(a-.026)*rr,y+math.sin(a-.026)*rr),
                    (x+math.cos(a+.035)*rr,y+math.sin(a+.035)*rr)],
                   (174,154,255,65))
    if beam:
        c.poly([(x-38,-10),(x+43,-10),(x+78,y+130),(x-65,y+130)],(104,226,255,110))
        c.poly([(x-13,-10),(x+13,-10),(x+19,y+130),(x-16,y+130)],(247,255,242,210))
    # Arcos helicoidais em torno do corpo; largura e opacidade variam com profundidade.
    for k,col in enumerate(((96,234,251,225),(255,206,112,235),(216,251,255,240))):
        points=[]
        for i in range(145):
            u=i/144
            a=u*TAU*2.65+t*(2.8+k*.16)+k*2.1
            r=(104+80*math.sin(u*math.pi))*level
            points.append((x+math.sin(a)*r,y-245+u*486*level+math.cos(a)*20))
        c.line(points,(col[0],col[1],col[2],47),17)
        c.line(points,col,6.0 if k!=1 else 3.3)
    for k in range(3):
        r=(70+((t*88+k*71)%220))*level
        c.ellipse((x-r,y+205-r*.22,x+r,y+205+r*.22),None,(118,226,248,100),3)
    rng=random.Random(31)
    for i in range(80):
        a=rng.random()*TAU+t*.65; r=(60+rng.random()*270)*level
        xx=x+math.cos(a)*r; yy=y+math.sin(a)*r*1.2+math.sin(t*2+i)*19
        s=rng.uniform(1.5,6.2)*(1+.35*math.sin(t*3+i))
        col=(255,226,139,220) if i%3==0 else (147,239,255,210)
        c.poly([(xx,yy-s),(xx+s,yy),(xx,yy+s),(xx-s,yy)],col)
    return Image.alpha_composite(img.convert("RGBA"),over).convert("RGB")

def shadow5(img,positions):
    lay=Image.new("RGBA",img.size);c=Canvas(lay)
    for x,y,sc in positions:
        c.ellipse((x-sc*105,y-sc*22,x+sc*105,y+sc*19),(10,13,29,130))
    lay=lay.filter(ImageFilter.GaussianBlur(max(3,img.width/130)))
    return Image.alpha_composite(img.convert("RGBA"),lay).convert("RGB")


# ================================================================
# 01. MODELAGEM DO PROJETO
# ================================================================
# Os dados que representam um filme são independentes do Streamlit.
# Dessa forma, é possível editar cenas, pré-visualizar ou exportar um
# roteiro sem renderizá-lo. Nenhuma API externa é necessária.

WORLD6 = {
    **WORLD5,
    "desert": ((46, 35, 76), (240, 148, 82), (255, 214, 106), (161, 109, 88)),
    "neon": ((10, 18, 45), (75, 36, 99), (91, 248, 233), (41, 50, 79)),
    "ocean": ((12, 51, 89), (81, 170, 193), (255, 219, 145), (94, 122, 151)),
    "space": ((7, 10, 31), (46, 34, 101), (156, 140, 255), (51, 53, 82)),
    "snow": ((28, 48, 86), (135, 183, 219), (219, 246, 255), (133, 160, 186)),
}
WORLD_LABELS = {
    "forest": "Floresta ancestral",
    "ruins": "Templo e ruínas",
    "cave": "Caverna de cristais",
    "mountain": "Montanhas",
    "sky": "Cidadela flutuante",
    "desert": "Deserto e pirâmides",
    "neon": "Metrópole futurista",
    "ocean": "Porto no oceano",
    "space": "Estação espacial",
    "snow": "Vale congelado",
}
# Termos mais específicos são consultados antes dos gerais.
WORLD_TERMS = {
    "neon": ("futurista", "cyberpunk", "neon", "metropole", "robo"),
    "sky": ("cidadela flutuante", "cidade flutuante", "ilha flutuante", "ilhas flutuantes", "academia", "escola de poderes"),
    "space": ("espaco", "planeta", "estacao espacial", "nave", "galaxia"),
    "snow": ("neve", "gelo", "congelad", "inverno"),
    "desert": ("deserto", "piramide", "areia", "duna"),
    "ocean": ("oceano", "mar", "praia", "porto", "navio", "ilha"),
    "forest": ("florest", "bosque", "selva", "arvore", "mata"),
    "ruins": ("ruina", "portal", "castelo", "templo", "torre", "reino"),
    "cave": ("caverna", "gruta", "cristal", "mina", "subterr"),
    "mountain": ("montanha", "pico", "monte", "penhasco"),
}
ACTION_LABELS = {
    "arrival": "Chegada / caminhada",
    "run": "Corrida",
    "encounter": "Encontro e diálogo",
    "search": "Busca / investigação",
    "jump": "Salto",
    "reveal": "Despertar de poder",
    "portal": "Portal dimensional",
    "duel": "Confronto fantástico",
    "reaction": "Reação e impacto",
    "challenge": "Desafio / avaliação",
    "escape": "Fuga",
    "finale": "Vitória / conclusão",
}
EFFECT_LABELS = {
    "none": "Sem efeito especial",
    "aura": "Aura mágica",
    "rings": "Espirais de energia",
    "lightning": "Eletricidade",
    "portal": "Portal brilhante",
    "shield": "Escudo de proteção",
    "burst": "Explosão de luz",
    "beam": "Feixe de energia",
    "speed": "Linhas de velocidade",
    "snow": "Neve em movimento",
    "rain": "Chuva cinematográfica",
    "stars": "Partículas estelares",
    "confetti": "Partículas de celebração",
}
SHOT_LABELS = {
    "wide": "Plano geral",
    "medium": "Plano médio",
    "close": "Primeiro plano",
    "low": "Ângulo heroico",
    "pan": "Câmera lateral",
    "dynamic": "Câmera dinâmica",
}
MOOD_LABELS = {
    "adventure": "Aventura",
    "mystery": "Mistério",
    "epic": "Épico",
    "warm": "Acolhedor",
    "dark": "Sombrio",
}
COSTUME_LABELS = {
    "explorer": "Explorador azul",
    "ember": "Guardião da chama",
    "lunar": "Viajante lunar",
    "emerald": "Protetor esmeralda",
    "gold": "Herói dourado",
    "shadow": "Sentinela noturna",
}
ACTION_TERMS = {
    "escape": ("fug", "escap", "persegu", "correndo para longe"),
    "run": ("corre", "corrida", "correr", "velocidade"),
    "jump": ("salta", "pula", "salto", "voa"),
    "duel": ("duelo", "confront", "batalh", "desafia", "lut"),
    "portal": ("atravessa", "portal", "dimensao", "teletransport"),
    "reveal": ("despert", "poder", "energia", "transforma", "magia"),
    "encounter": ("encontra um amigo", "conversa", "dialogo", "fala", "mestre", "guardia"),
    "search": ("investig", "procura", "busca", "pista", "descobr"),
    "reaction": ("explosao", "impacto", "recu", "espanto"),
    "challenge": ("teste", "desafio", "medir", "avali", "prova"),
    "finale": ("vence", "vitoria", "conquista", "final", "salva"),
}
DEFAULT_EFFECT = {
    "arrival": "stars",
    "run": "speed",
    "encounter": "none",
    "search": "stars",
    "jump": "speed",
    "reveal": "rings",
    "portal": "portal",
    "duel": "lightning",
    "reaction": "burst",
    "challenge": "aura",
    "escape": "speed",
    "finale": "beam",
}
DEFAULT_SHOT = {
    "arrival": "wide",
    "run": "pan",
    "encounter": "medium",
    "search": "close",
    "jump": "wide",
    "reveal": "close",
    "portal": "wide",
    "duel": "dynamic",
    "reaction": "dynamic",
    "challenge": "medium",
    "escape": "pan",
    "finale": "low",
}


@dataclass(frozen=True)
class Costume:
    skin: tuple
    coat: tuple
    hair: tuple
    accent: tuple


COSTUMES = {
    "explorer": Costume((247, 182, 126), (26, 126, 169), (65, 40, 37), (109, 237, 251)),
    "ember": Costume((222, 156, 112), (176, 74, 54), (69, 47, 44), (255, 153, 88)),
    "lunar": Costume((206, 166, 139), (111, 87, 175), (47, 46, 70), (183, 168, 255)),
    "emerald": Costume((164, 113, 81), (32, 141, 104), (44, 36, 37), (139, 255, 184)),
    "gold": Costume((242, 182, 135), (166, 126, 51), (85, 57, 40), (255, 219, 119)),
    "shadow": Costume((186, 132, 101), (64, 74, 114), (41, 40, 49), (154, 188, 250)),
}


@dataclass(frozen=True)
class Scene:
    world: str
    action: str
    shot: str
    effect: str
    caption: str
    speaker: str
    dialogue: str
    weight: float = 1.0
    mood: str = "adventure"
    supporting: bool = True


@dataclass(frozen=True)
class Project:
    title: str
    hero: str
    costume: str
    idea: str
    scenes: tuple
    seed: int


@dataclass(frozen=True)
class Settings:
    quality: str = "720"
    duration: int = 24
    subtitles: bool = True
    dialogue: bool = True
    effects: bool = True
    music: bool = True
    sfx: bool = True
    antialias: bool = True
    grain: bool = True
    transition: str = "dissolve"
    audio_volume: float = .8
    cubes: bool = False
    stars: bool = False
    words: bool = False
    environments: tuple = ()
    themes: tuple = ()
    school_shots: tuple = ()
    wide: bool = False

    @property
    def output(self):
        return (self.height,self.width) if self.wide else (self.width,self.height)

    @property
    def width(self):
        return PROFILES[self.quality][0]

    @property
    def height(self):
        return PROFILES[self.quality][1]

    @property
    def fps(self):
        return PROFILES[self.quality][2]

    @property
    def total(self):
        return round(self.duration * self.fps)


@dataclass(frozen=True)
class Moment:
    index: int
    frame: int
    start: int
    end: int
    local: float
    u: float


def stable_seed(value):
    data = value.encode("utf-8", errors="replace")
    return int.from_bytes(hashlib.blake2b(data, digest_size=4).digest(), "big")


def safe_text(value, limit=1000):
    value = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(value))
    return re.sub(r"\s+", " ", value).strip()[:limit]


def short_caption(value, limit=138):
    value = safe_text(value, 1000)
    if len(value) <= limit:
        return value
    return value[:limit-1].rsplit(" ", 1)[0] + "…"


def detect_world(text, fallback="sky"):
    normal = normalize_text(text)
    matches = []
    for world, words in WORLD_TERMS.items():
        for term in words:
            if term == "mar":
                match = re.search(r"\bmar\b", normal)
                if match:
                    matches.append((match.start(), -len(term), world))
            else:
                match = re.search(r"\b"+re.escape(term), normal)
                if match and term != "portal":
                    matches.append((match.start(), -len(term), world))
    # Cidade/ilha flutuante ganha prioridade sobre ocorrências curtas.
    if matches:
        return sorted(matches)[0][2]
    return fallback


def find_worlds(text):
    normal = normalize_text(text)
    hits = []
    for world, terms in WORLD_TERMS.items():
        for term in terms:
            match = re.search(r"\bmar\b", normal) if term == "mar" else None
            if term == "mar":
                pos = match.start() if match else -1
            else:
                match = re.search(r"\b"+re.escape(term), normal)
                pos = match.start() if match else -1
            if pos >= 0:
                # "ilha flutuante" não é o mar, e "portal" sozinho não
                # precisa deslocar a cena para ruínas.
                if world == "ocean" and term == "ilha" and "flutuante" in normal[pos:pos+25]:
                    continue
                if world == "ruins" and term == "portal":
                    continue
                hits.append((pos, -len(term), world))
    result = []
    for _, _, world in sorted(hits):
        if world not in result:
            result.append(world)
    return result


def detect_action(text, fallback):
    normal = normalize_text(text)
    found = []
    for action, terms in ACTION_TERMS.items():
        for term in terms:
            match = re.search(r"\b"+re.escape(term), normal)
            if match:
                found.append((match.start(), -len(term), action))
    return sorted(found)[0][2] if found else fallback


def split_story(idea):
    # Aceita roteiro livre, parágrafos ou linhas que começam por "Cena 1".
    text = str(idea).strip()
    chunks = re.split(r"(?im)^\s*cena\s*\d+\s*[:.\-–]\s*", text)
    explicit = [safe_text(s) for s in chunks if safe_text(s)]
    if len(explicit) >= 2:
        return explicit
    lines = [safe_text(x) for x in text.splitlines() if safe_text(x)]
    if len(lines) >= 2:
        return lines
    sentences = re.split(r"(?<=[.!?;])\s+", text)
    sentences = [safe_text(s) for s in sentences if safe_text(s)]
    if len(sentences) >= 2:
        return sentences
    return [safe_text(text)]


def detect_mood(idea):
    text = normalize_text(idea)
    themes = {
        "mystery": ("segredo", "mister", "enigma", "estranh", "investig"),
        "dark": ("sombr", "noite", "assombr", "medo"),
        "epic": ("poder", "batalh", "guerre", "magia", "destino"),
        "warm": ("amizade", "carinho", "familia", "feliz", "esperanca"),
    }
    for mood, terms in themes.items():
        if any(term in text for term in terms):
            return mood
    return "adventure"


def has_magic(idea):
    return any(x in normalize_text(idea) for x in
               ("magia", "magico", "poder", "cristal", "energia", "portal", "feitic", "raio", "dimensao"))


def default_narrative(hero, action, magical=True):
    lines = {
        "arrival": (f"{hero} começa uma jornada rumo ao desconhecido.", hero, "Vamos descobrir o que existe além daqui."),
        "run": (f"{hero} corre para alcançar seu objetivo.", hero, "Preciso chegar a tempo!"),
        "encounter": ("Um encontro inesperado muda os planos.", "GUARDIÃ", "Você também percebeu o que aconteceu?"),
        "search": (f"{hero} observa as pistas com atenção.", hero, "Deve haver uma explicação."),
        "jump": (f"{hero} supera um obstáculo.", hero, "Agora!"),
        "reveal": ("Uma força extraordinária começa a despertar." if magical else "Uma descoberta muda tudo.", hero, "O que está acontecendo?"),
        "portal": ("O caminho para outro mundo se abre.", hero, "Existe algo do outro lado."),
        "duel": (f"{hero} enfrenta um desafio importante.", "VIGIA", "Mostre do que você é capaz!"),
        "reaction": ("Ninguém esperava por essa reviravolta.", "VIGIA", "Isso mudou tudo!"),
        "challenge": (f"{hero} encontra forças para continuar.", "GUARDIÃ", "Concentre-se. Você consegue!"),
        "escape": (f"{hero} encontra uma saída.", hero, "Só mais um pouco!"),
        "finale": (f"{hero} está pronto para o próximo capítulo.", hero, "Minha jornada está apenas começando."),
    }
    return lines[action]


def plan_project(idea, hero, title, costume, count, mood_override="auto"):
    hero = safe_text(hero, 40) or "Kael"
    title = safe_text(title, 80) or "Uma nova aventura"
    idea = str(idea).strip()[:4000]
    chunks = split_story(idea)
    magic = has_magic(idea)
    mood = detect_mood(idea) if mood_override == "auto" else mood_override
    locations = find_worlds(idea)
    if not locations:
        locations = ["sky", "ruins", "mountain"] if magic else ["forest", "mountain"]
    if count == 6:
        actions = ["arrival", "encounter", "reveal" if magic else "search",
                   "reaction", "challenge", "finale"]
    else:
        actions = ["arrival", "encounter", "run", "reveal" if magic else "search",
                   "portal" if magic else "jump", "reaction", "challenge", "finale"]
    result = []
    current_world = locations[0]
    for index in range(count):
        narrative_index = min(len(chunks)-1, index*len(chunks)//count)
        segment = chunks[narrative_index]
        natural_action = actions[index]
        # Com um roteiro explicitamente separado em várias cenas, use o
        # conteúdo de cada trecho; com uma única ideia, mantenha o arco.
        if len(chunks) > 1 and (index == 0 or narrative_index != ((index-1)*len(chunks)//count)):
            current_world = detect_world(segment, current_world)
            action = detect_action(segment, natural_action)
        else:
            action = natural_action
            if len(chunks) == 1:
                current_world = locations[min(len(locations)-1, index*len(locations)//count)]
        if index == count-1 and len(chunks) == 1:
            action = "finale"
        caption, speaker, dialogue = default_narrative(hero, action, magic)
        if index == 0:
            caption = short_caption(segment)
        elif len(chunks) > 1 and narrative_index != ((index-1)*len(chunks)//count):
            caption = short_caption(segment)
        effect = DEFAULT_EFFECT[action]
        if not magic and effect in ("beam", "rings", "lightning", "portal", "aura", "burst"):
            effect = "confetti" if action == "finale" else "stars"
        if index == 0 and current_world == "snow":
            effect = "snow"
        if action == "challenge" and not magic:
            effect = "none"
        result.append(Scene(
            world=current_world,
            action=action,
            shot=DEFAULT_SHOT[action],
            effect=effect,
            caption=caption,
            speaker=speaker,
            dialogue=dialogue,
            mood=mood,
            supporting=action in ("encounter", "duel", "reaction", "challenge"),
        ))
    return Project(title, hero, costume, idea, tuple(result), stable_seed(title+idea))


def timeline(scenes, total):
    if not scenes:
        raise ValueError("O roteiro precisa ter pelo menos uma cena.")
    if total < len(scenes):
        raise ValueError("Há menos quadros do que cenas.")
    weights = [max(.3, float(scene.weight)) for scene in scenes]
    sum_weights = sum(weights)
    boundaries = [0]
    accumulated = 0
    for index, weight in enumerate(weights):
        accumulated += weight
        end = round(total*accumulated/sum_weights)
        end = max(boundaries[-1]+1, min(total-len(scenes)+index+1, end))
        boundaries.append(end)
    boundaries[-1] = total
    return boundaries


def get_moment(frame_index, scenes, settings, cuts=None):
    cuts = cuts if cuts is not None else timeline(scenes, settings.total)
    index = 0
    while index < len(scenes)-1 and frame_index >= cuts[index+1]:
        index += 1
    start, end = cuts[index], cuts[index+1]
    local = (frame_index-start) / settings.fps
    progress = clamp((frame_index-start) / max(1, end-start-1))
    return Moment(index, frame_index, start, end, local, progress)


def project_to_json(project, settings):
    payload = {
        "version": "15.0",
        "project": asdict(project),
        "settings": asdict(settings),
    }
    return json.dumps(payload, ensure_ascii=False, indent=2)


def srt_time(seconds):
    milliseconds = max(0, round(seconds * 1000))
    hours, rest = divmod(milliseconds, 3600000)
    minutes, rest = divmod(rest, 60000)
    secs, ms = divmod(rest, 1000)
    return f"{hours:02d}:{minutes:02d}:{secs:02d},{ms:03d}"


def export_srt(project, settings):
    cuts = timeline(project.scenes, settings.total)
    text = []
    number = 1
    for index, scene in enumerate(project.scenes):
        start = srt_time(cuts[index] / settings.fps)
        end = srt_time(cuts[index+1] / settings.fps)
        caption = scene.caption.strip()
        if caption:
            text.extend([str(number), f"{start} --> {end}", caption, ""])
            number += 1
    return "\n".join(text)


# ================================================================
# 02. CENOGRAFIA ORIGINAL: ILUSTRAÇÕES, PLANOS E ATMOSFERA
# ================================================================

def sky_gradient(w, h, top, bottom):
    img = Image.new("RGB", (w, h))
    draw = ImageDraw.Draw(img)
    for y in range(h):
        f = smooth(y / (h*.83))
        draw.line((0, y, w, y), fill=mix(top, bottom, f))
    return img


def far_stars(c, seed, top, amount=125):
    rng = random.Random(seed)
    for _ in range(amount):
        x = rng.uniform(0, 720)
        y = rng.uniform(8, 780)
        radius = rng.choice((.5, .9, 1.2, 1.7))
        color = mix(top, (234, 240, 255), rng.uniform(.28, .82))
        c.ellipse((x-radius, y-radius, x+radius, y+radius), color)


def terrace_floor(c, color, horizon=805):
    # Piso em linhas de fuga, com plaquetas de pedra e luz refletida.
    c.rect((0, horizon, 720, 1280), color)
    for step in range(-6, 9):
        x = 360 + step*210
        c.line([(360+(x-360)*.095, horizon), (x, 1280)], mix(color, (19, 21, 40), .28), 2)
    for step in range(12):
        y = horizon + (step/11)**1.92*(1280-horizon)
        c.line([(0, y), (720, y)], mix(color, (20, 24, 49), .36), 2)
    rng = random.Random(912)
    for _ in range(58):
        y = rng.uniform(horizon+12, 1280)
        x = rng.uniform(0, 720)
        sz = 1.7 + 6*(y-horizon)/(1280-horizon)
        c.ellipse((x-sz, y-sz*.28, x+sz, y+sz*.28), mix(color, (200, 205, 224), .22))


def desert_scene(c, seed):
    rng = random.Random(seed)
    # Dunas separadas por três níveis de profundidade.
    for level in range(4):
        base = 600 + level*76
        color = mix((164, 101, 100), (235, 161, 102), level/5)
        points = [(0, 980)]
        for k in range(23):
            x = k*34
            y = base + 43*math.sin(k*.28+level) + 21*math.sin(k*.61)
            points.append((x, y))
        points.append((750, 980))
        c.poly(points, color)
    c.ellipse((477, 157, 636, 316), (248, 214, 138))
    for x, y, size in [(-40, 746, 340), (315, 760, 320), (500, 698, 180)]:
        top = (x+size*.57, y-size*.78)
        c.poly([(x, y), top, (x+size, y)], (196, 136, 86), (146, 95, 79), 2)
        c.poly([top, (x+size, y), (x+size*.73, y)], (127, 87, 82))
        for j in range(1, 8):
            f = j/8
            Y = top[1]+f*(y-top[1])
            c.line([(top[0]+f*(x-top[0]), Y), (top[0]+f*(x+size-top[0]), Y)],
                   (145, 98, 79), 1.5)
    for x in (36, 650):
        y = 725
        c.line([(x, y), (x+12, y-58), (x+7, y-126)], (77, 83, 68), 10)
        for i in range(7):
            angle = -math.pi*.95+i*math.pi/6
            tip = (x+7+70*math.cos(angle), y-126+55*math.sin(angle))
            c.poly([(x+7, y-126), (tip[0], tip[1]), (tip[0]+12, tip[1]+8)], (64, 125, 101))
    for _ in range(16):
        x = rng.uniform(0, 720)
        y = rng.uniform(755, 810)
        c.poly([(x, y), (x+13, y-8), (x+26, y)], (150, 100, 84))


def futuristic_building(c, x, y, width, height, color, glow, rng):
    depth = width*.22
    block(c, x, y-height, width, height, depth, color, (24, 28, 51))
    c.rect((x+width*.12, y-height+14, x+width*.18, y-12), mix(color, glow, .44))
    for yy in range(round(y-height+25), round(y-22), 31):
        for col in range(2):
            xx = x+width*(.34+col*.28)
            tone = mix(color, glow, rng.choice((.18, .30, .72, .92)))
            c.rect((xx, yy, xx+width*.15, yy+14), tone, r=2)
    c.line([(x+width*.56, y-height-depth), (x+width*.56, y-height-depth-34)], glow, 2)
    c.ellipse((x+width*.56-3, y-height-depth-39, x+width*.56+3, y-height-depth-33), glow)


def neon_scene(c, seed):
    rng = random.Random(seed)
    tones = [(35, 56, 87), (67, 49, 99), (38, 76, 104), (61, 70, 120)]
    lights = [(91, 229, 242), (229, 115, 210), (251, 187, 99)]
    for layer in range(3):
        for i in range(8):
            x = -50+i*104+layer*27
            width = rng.uniform(62, 99)
            height = rng.uniform(174, 425) + layer*35
            y = 635+layer*52
            factor = .20 if layer==0 else 0
            col = mix(rng.choice(tones), (12, 22, 52), factor)
            glow = mix(rng.choice(lights), col, factor+.12)
            futuristic_building(c, x, y, width, height, col, glow, rng)
    c.poly([(0, 782), (720, 782), (695, 819), (0, 819)], (40, 63, 89))
    for k in range(9):
        x = k*100-30
        c.line([(x, 779), (x+16, 820)], (89, 215, 228), 3)
    for x, y, txt in [(32, 544, "NOVA"), (540, 458, "07"), (250, 625, "M")]:
        c.rect((x, y, x+110, y+48), (17, 26, 54), (98, 215, 236), 2, r=6)
        c.text((x+55, y+24), txt, 20, (139, 241, 245), 0)


def boat(c, x, y, size, color):
    c.poly([(x-size*.75, y), (x+size*.70, y), (x+size*.47, y+size*.22),
            (x-size*.43, y+size*.22)], color, (46, 68, 95), 2)
    c.line([(x, y), (x, y-size*.95)], (125, 81, 66), 4)
    c.poly([(x+7, y-size*.92), (x+7, y-11), (x+size*.60, y-11)], (237, 222, 187))
    c.poly([(x-7, y-size*.75), (x-7, y-11), (x-size*.49, y-11)], (237, 169, 128))


def ocean_scene(c, seed):
    rng = random.Random(seed)
    c.ellipse((504, 188, 630, 314), (252, 229, 167))
    for level, col in enumerate([(95, 154, 175), (74, 134, 158), (52, 103, 130)]):
        base = 570+level*65
        pts = [(0, 850)]
        for i in range(24):
            pts.append((i*32, base+math.sin(i*.45+level)*18))
        pts.append((750, 850))
        c.poly(pts, col)
    for _ in range(42):
        x, y = rng.uniform(0, 720), rng.uniform(585, 795)
        w = rng.uniform(15, 72)
        c.line([(x, y), (x+w, y)], (126, 185, 191), 2)
    boat(c, 175, 676, 115, (143, 88, 87))
    boat(c, 528, 723, 142, (112, 91, 113))
    # Cais, cordas e luminárias.
    for x in (20, 150, 570, 700):
        block(c, x-10, 677, 20, 145, 8, (116, 93, 80))
        c.ellipse((x-20, 663, x+20, 686), (145, 114, 85))
    c.line([(20, 708), (150, 762), (570, 759), (700, 704)], (165, 138, 110), 7)


def planet(c, x, y, radius, color):
    c.ellipse((x-radius, y-radius, x+radius, y+radius), color, mix(color, (243, 239, 255), .27), 3)
    for j in range(6):
        yy = y-radius*.67+j*radius*.25
        rr = math.sqrt(max(0, radius**2-(yy-y)**2))
        c.line([(x-rr*.88, yy), (x+rr*.86, yy+4)], mix(color, (35, 25, 73), .23), max(2, radius*.07))
    c.ellipse((x-radius*1.44, y-radius*.34, x+radius*1.44, y+radius*.35),
              None, (191, 182, 239), 4)


def space_scene(c, seed):
    planet(c, 510, 305, 160, (109, 103, 187))
    planet(c, 75, 460, 67, (173, 105, 148))
    for side in (-1, 1):
        x = 54 if side < 0 else 622
        block(c, x-40, 570, 90, 248, 22, (82, 95, 145))
        c.rect((x-20, 602, x+15, 756), (86, 201, 233), r=4)
    # Janela estrutural acima da plataforma.
    c.poly([(0, 95), (720, 95), (720, 132), (0, 158)], (50, 55, 92), (23, 30, 66), 3)
    c.poly([(0, 95), (38, 132), (36, 780), (0, 811)], (77, 86, 134))
    c.poly([(720, 95), (678, 132), (684, 780), (720, 811)], (77, 86, 134))
    for y in range(210, 750, 108):
        c.line([(0, y), (25, y)], (106, 223, 238), 4)
        c.line([(695, y), (720, y)], (106, 223, 238), 4)
    c.rect((238, 681, 482, 735), (26, 42, 79), (123, 194, 239), 2, r=11)
    c.text((360, 708), "ORBITAL", 24, (160, 222, 245))


def snowy_tree(c, x, base, size):
    block(c, x-11, base-size*.65, 22, size*.65, 8, (91, 79, 75))
    for k in range(3):
        yy = base-size*.83+k*size*.23
        w = size*(.37+k*.11)
        c.poly([(x, yy-size*.39), (x+w, yy+size*.05), (x-w, yy+size*.05)],
               (54, 107, 127), (39, 78, 103), 1.5)
        c.poly([(x, yy-size*.39), (x+w*.67, yy-size*.08), (x+w*.17, yy-size*.11),
                (x-w*.46, yy-size*.02), (x-w*.67, yy-size*.08)], (213, 236, 245))


def snow_scene(c, seed):
    rng = random.Random(seed)
    for k, (x, y, w) in enumerate([(-95, 315, 365), (150, 220, 465), (420, 340, 420)]):
        p = (x+w*.5, y)
        c.poly([(x, 820), p, (x+w, 820)], (112, 147, 183))
        c.poly([p, (x+w, 820), (x+w*.48, 820)], (83, 117, 160))
        c.poly([p, (x+w*.30, y+(820-y)*.43), (x+w*.44, y+(820-y)*.34),
                (x+w*.60, y+(820-y)*.45), (x+w*.71, y+(820-y)*.42)], (223, 242, 249))
    for i in range(8):
        x = (i%4)*74-24 if i<4 else 511+(i%4)*68
        snowy_tree(c, x, 764+rng.uniform(-25, 24), rng.uniform(120, 230))


@functools.lru_cache(maxsize=4)
def world_background(world, width, height, seed):
    if world in WORLD5:
        base = illustrated_background(world, width, height).copy()
        return base
    top, bottom, accent, floor = WORLD6[world]
    img = sky_gradient(width, height, top, bottom)
    img = gradient_glow(img, 414, 524, 450, accent, 127)
    c = Canvas(img)
    if world in ("neon", "space", "snow"):
        far_stars(c, seed, top, 140 if world == "space" else 80)
    if world == "desert":
        desert_scene(c, seed)
    elif world == "neon":
        neon_scene(c, seed)
    elif world == "ocean":
        ocean_scene(c, seed)
    elif world == "space":
        space_scene(c, seed)
    elif world == "snow":
        snow_scene(c, seed)
    terrace_floor(c, floor)
    return img


def animate_environment(img, world, t, seed, mood):
    # Camada animada situada antes dos personagens: chuva, neve, nuvens,
    # luzes do porto, fogo-fátuo e partículas de fundo.
    layer = Image.new("RGBA", img.size)
    c = Canvas(layer)
    rng = random.Random(seed+19)
    _, _, accent, _ = WORLD6[world]
    for k in range(34):
        x = (rng.uniform(-60, 780) + t*(9+rng.random()*12)) % 780-30
        y = rng.uniform(72, 1010) + 13*math.sin(t*.9+k)
        r = rng.uniform(.7, 2.3)
        alpha = int(65+82*(.5+.5*math.sin(t*2.1+k)))
        c.ellipse((x-r, y-r, x+r, y+r), (*accent, alpha))
    if world == "ocean":
        for k in range(14):
            x = (k*53 + t*18) % 740
            y = 600+k*12
            c.line([(x, y), (x+18+8*math.sin(t+k), y)], (200, 232, 233, 94), 2.5)
    if world == "snow":
        for k in range(70):
            x = rng.uniform(0, 720)+12*math.sin(t*1.6+k)
            y = (rng.uniform(0, 1280)+t*rng.uniform(30, 85)) % 1280
            r = rng.uniform(.8, 3.5)
            c.ellipse((x-r, y-r, x+r, y+r), (236, 250, 255, 140))
    if world == "neon":
        y = 440+34*math.sin(t*.8)
        x = (t*73+90) % 870-80
        c.line([(x, y), (x+84, y)], (119, 233, 248, 105), 4)
        c.line([(x+55, y+8), (x+96, y+8)], (245, 125, 214, 91), 2)
    if mood == "mystery" or world == "cave":
        for k in range(3):
            x = 100+k*260+24*math.sin(t*.4+k)
            c.ellipse((x-95, 785+k*20, x+95, 824+k*20), (*accent, 12))
    return Image.alpha_composite(img.convert("RGBA"), layer).convert("RGB")


# ================================================================
# 03. DIREÇÃO DE PERSONAGENS, CÂMERA E COREOGRAFIA
# ================================================================

@dataclass(frozen=True)
class Pose:
    x: float
    y: float
    scale: float
    motion: str
    role: str
    expression: str
    tilt: float = 0.0
    phase: float = 0.0


def ease_out(t):
    t = clamp(t)
    return 1 - (1-t)**3


def ease_in_out(t):
    return smooth(t)


def bob(t, speed=3, amplitude=5):
    return amplitude * math.sin(t*speed)


def director_poses(scene, moment):
    t, u = moment.local, moment.u
    z = ease_in_out(u)
    action = scene.action
    if action == "arrival":
        return [Pose(286+107*z, 951, 1.26+.13*z, "walk", "hero", "calm")]
    if action == "run":
        return [Pose(145+410*z, 952, 1.18, "run", "hero", "determined", .045)]
    if action == "encounter":
        if not scene.supporting:
            return [Pose(360, 964, 1.45, "point", "hero", "calm")]
        return [
            Pose(175, 930, 1.09, "point", "guard", "surprise", phase=.2),
            Pose(503, 963, 1.25, "idle", "hero", "surprise", phase=.7),
        ]
    if action == "search":
        return [Pose(354+13*math.sin(u*math.pi), 970, 1.43, "point", "hero", "calm", -.045)]
    if action == "jump":
        altitude = 220*math.sin(math.pi*u)
        return [Pose(125+420*z, 960-altitude, 1.20, "jump", "hero", "determined",
                     .10*math.sin(math.pi*u))]
    if action == "reveal":
        lift = 75*ease_out(u)
        return [Pose(360, 959-lift, 1.42+.09*z, "power", "hero", "power")]
    if action == "portal":
        return [Pose(185+180*z, 982-21*z, 1.10+.13*z, "walk", "hero", "surprise")]
    if action == "duel":
        # Confronto fantástico sem violência gráfica: postura, gestos e luz.
        if scene.supporting:
            return [
                Pose(155+43*z, 967, 1.09, "fight", "watch", "determined", .04),
                Pose(538-54*z, 967, 1.18, "fight", "hero", "determined", -.06),
            ]
        return [Pose(360, 968, 1.40, "fight", "hero", "determined")]
    if action == "reaction":
        strength = min(1, u*1.6)
        if scene.supporting:
            return [
                Pose(275-120*strength, 941+40*strength, 1.13, "shock", "watch",
                     "surprise", -.93*strength),
                Pose(545+55*strength, 951, .99, "shock", "guard",
                     "surprise", .22*strength, .6),
            ]
        return [Pose(360-86*z, 951+28*z, 1.31, "shock", "hero", "surprise", -.23*z)]
    if action == "challenge":
        if scene.supporting:
            return [
                Pose(180, 979, .95, "point", "guard", "determined", phase=.4),
                Pose(527, 979, 1.02, "idle", "hero", "determined"),
            ]
        return [Pose(360, 982, 1.13, "point", "hero", "determined")]
    if action == "escape":
        if scene.supporting:
            return [
                Pose(538-300*z, 949, 1.15, "run", "hero", "surprise", -.04),
                Pose(719-170*z, 930, .92, "run", "watch", "surprise", -.03, .8),
            ]
        return [Pose(537-350*z, 949, 1.22, "run", "hero", "determined", -.04)]
    return [Pose(360, 993, 1.44+.12*z, "victory", "hero", "happy")]


def pose_shadow(img, poses):
    layer = Image.new("RGBA", img.size)
    c = Canvas(layer)
    for pose in poses:
        x = pose.x
        # O personagem flutuante conserva sombra no piso.
        y = max(934, pose.y)
        radius = pose.scale*105
        alpha = 119 if pose.y > 925 else 70
        c.ellipse((x-radius, y-17, x+radius, y+20), (8, 11, 26, alpha))
    layer = layer.filter(ImageFilter.GaussianBlur(max(3, img.width/130)))
    return Image.alpha_composite(img.convert("RGBA"), layer).convert("RGB")


def draw_poses(img, poses, project, moment):
    c = Canvas(img)
    for pose in sorted(poses, key=lambda p: p.y):
        costume = COSTUMES[project.costume] if pose.role == "hero" else None
        actor(c, pose.x, pose.y, pose.scale, moment.local+pose.phase,
              pose.motion, pose.role, pose.expression, pose.tilt, costume)


def shake_amount(action, u):
    if action == "reaction":
        return 9.5*math.exp(-u*4)
    if action == "duel":
        return 5.0*(.35+.65*math.sin(math.pi*u))
    if action == "reveal":
        return 4.5*smooth(u)
    return 0


def camera_transform(img, scene, moment, target_x=None):
    # A câmera atua somente na imagem do mundo; textos são desenhados
    # depois para que continuem alinhados, nítidos e dentro das margens.
    u, t = moment.u, moment.local
    shot = scene.shot
    zoom = 1.015
    horizontal = 0
    vertical = 0
    if shot == "wide":
        zoom = 1.015+.028*smooth(u)
    elif shot == "medium":
        zoom = 1.035+.04*smooth(u)
    elif shot == "close":
        zoom = 1.08+.095*smooth(u)
        vertical = -29*smooth(u)
    elif shot == "low":
        zoom = 1.04+.075*smooth(u)
        vertical = -18*smooth(u)
    elif shot == "pan":
        zoom = 1.07
        horizontal = 31*math.sin((u-.5)*math.pi)
    elif shot == "dynamic":
        zoom = 1.035+.065*math.sin(math.pi*u)
        horizontal = 18*math.sin(t*2)
    if target_x is not None and shot in ("pan", "close"):
        horizontal += .13*(target_x-360)
    shake = shake_amount(scene.action, u)
    horizontal += shake*math.sin(t*29)
    vertical += shake*.55*math.sin(t*34+.75)
    w, h = img.size
    cw, ch = round(w/zoom), round(h/zoom)
    left = round((w-cw)/2 + horizontal*w/720)
    top = round((h-ch)/2 + vertical*h/1280)
    left = max(0, min(w-cw, left))
    top = max(0, min(h-ch, top))
    if (cw, ch) != (w, h):
        img = img.crop((left, top, left+cw, top+ch)).resize((w, h), Image.Resampling.LANCZOS)
    return img


def draw_crystal(c, x, y, radius, t, color):
    # Cristal facetado original, gira visualmente com o tempo.
    wobble = 9*math.sin(t*2.1)
    x += wobble
    y += 10*math.sin(t*2.8)
    top = (x, y-radius*1.25)
    bottom = (x, y+radius*1.09)
    side_a = (x-radius*.52, y-radius*.13)
    side_b = (x+radius*.52, y-radius*.13)
    c.poly([top, side_a, bottom, side_b], mix(color, (56, 71, 151), .12), (210, 250, 255), 2.3)
    c.poly([top, (x+radius*.10, y+radius*.01), bottom, side_b], mix(color, (237, 252, 255), .41))
    c.poly([top, side_a, (x+radius*.10, y+radius*.01)], mix(color, (39, 92, 178), .17))
    c.line([top, (x+radius*.10, y+radius*.01), bottom], (231, 251, 255), 2.1)


def draw_artifact(img, scene, moment, project):
    if scene.action != "search":
        return img
    color = COSTUMES[project.costume].accent
    phase = moment.local
    img = gradient_glow(img, 525, 719, 123, color, 145)
    c = Canvas(img)
    block(c, 477, 846, 113, 54, 23, (110, 111, 137))
    draw_crystal(c, 537, 708, 65, phase, color)
    return img


def challenge_panel(img, moment, magic):
    overlay = Image.new("RGBA", img.size)
    c = Canvas(overlay)
    c.rect((102, 227, 618, 451), (12, 24, 49, 237), (124, 222, 248, 235), 2.5, r=19)
    title = "SINAL DE ENERGIA" if magic else "PROGRESSO DA JORNADA"
    c.text((360, 260), title, 25, (194, 235, 249))
    colors = [(87, 192, 236), (143, 131, 244), (244, 199, 105), (251, 112, 173)]
    for k, col in enumerate(colors):
        y = 298+k*34
        c.rect((150, y, 570, y+18), (33, 53, 80), r=6)
        fraction = clamp(smooth(moment.u*1.8-k*.15))
        if fraction > .005:
            c.rect((150, y, 150+420*fraction, y+18), col, r=6)
            c.line([(155, y+3), (146+420*fraction, y+3)], mix(col, (244, 252, 255), .44), 1.5)
    return Image.alpha_composite(img.convert("RGBA"), overlay).convert("RGB")


# ================================================================
# 04. EFEITOS ESPECIAIS
# ================================================================

def blend_overlay(img, paint):
    layer = Image.new("RGBA", img.size)
    paint(Canvas(layer))
    return Image.alpha_composite(img.convert("RGBA"), layer).convert("RGB")


def soft_orb(img, x, y, radius, color, opacity=170):
    img = gradient_glow(img, x, y, radius*2.15, color, opacity)
    def paint(c):
        c.ellipse((x-radius*.24, y-radius*.24, x+radius*.24, y+radius*.24),
                  (*mix(color, (255, 255, 255), .70), 223))
    return blend_overlay(img, paint)


def fx_aura(img, x, y, t, u, color):
    radius = 180 + 45*math.sin(t*2.8)
    img = gradient_glow(img, x, y, radius*1.65, color, 164)
    def paint(c):
        for k in range(4):
            phase = (t*66+k*57) % 235
            r = 65+phase
            alpha = int(160*(1-phase/235))
            c.ellipse((x-r, y+r*.42-23, x+r, y+r*.81+20), None, (*color, alpha), 3.8)
        rng = random.Random(521)
        for k in range(38):
            angle = rng.uniform(0, TAU)+t*.9
            r = rng.uniform(55, 215)
            xx = x + r*math.cos(angle)
            yy = y + r*math.sin(angle)*1.24
            size = rng.uniform(1.8, 4.8)
            c.poly([(xx, yy-size), (xx+size, yy), (xx, yy+size), (xx-size, yy)],
                   (*color, 185))
    return blend_overlay(img, paint)


def fx_portal(img, x, y, t, u, color):
    img = gradient_glow(img, x, y, 298, color, 155)
    def paint(c):
        # Portal oval vertical composto de anéis e vórtices.
        for k in range(6):
            grow = .55+.45*smooth(u*2)
            rx = (116+k*13)*grow
            ry = (234+k*12)*grow
            alpha = max(35, 210-k*30)
            c.ellipse((x-rx, y-ry, x+rx, y+ry), None, (*color, alpha), 3+k*.35)
        for k in range(7):
            pts = []
            for i in range(65):
                f = i/64
                a = f*TAU*1.7 + t*1.4 + k*.89
                r = 5+122*f
                pts.append((x+math.cos(a)*r, y+math.sin(a)*r*1.65))
            c.line(pts, (*mix(color, (236, 255, 255), .32), 121), 2)
    return blend_overlay(img, paint)


def fx_lightning(img, x, y, t, u, color):
    img = gradient_glow(img, x, y, 260, color, 135)
    rng = random.Random(812+int(t*12))
    def paint(c):
        for k in range(6):
            angle = k*TAU/6+math.sin(t*3)*.22
            target = (x+math.cos(angle)*250, y+math.sin(angle)*235)
            pts = [(x, y)]
            for j in range(1, 10):
                f = j/9
                xx = x+(target[0]-x)*f + rng.uniform(-17, 17)
                yy = y+(target[1]-y)*f + rng.uniform(-17, 17)
                pts.append((xx, yy))
            c.line(pts, (*color, 57), 19)
            c.line(pts, (*color, 198), 6)
            c.line(pts, (237, 253, 255, 244), 2.3)
    return blend_overlay(img, paint)


def fx_shield(img, x, y, t, u, color):
    radius = 180+10*math.sin(t*4)
    img = gradient_glow(img, x, y, 285, color, 87)
    def paint(c):
        c.ellipse((x-radius, y-radius*1.36, x+radius, y+radius*1.36), (*color, 23), (*color, 195), 5)
        for j in range(4):
            yy = y+(-1.0+j*.6)*radius
            c.ellipse((x-radius*.86, yy-16, x+radius*.86, yy+16),
                      None, (*color, 74), 2.4)
        for k in range(6):
            pts = []
            for i in range(49):
                a = i*TAU/48
                xx = x+radius*math.sin(a)*math.cos(k*.54+t*.25)
                yy = y+radius*1.35*math.cos(a)
                pts.append((xx, yy))
            c.line(pts, (*color, 74), 1.6)
    return blend_overlay(img, paint)


def fx_speed(img, t, strength, color):
    rng = random.Random(92)
    def paint(c):
        for k in range(34):
            side = -1 if k%2 else 1
            y = rng.uniform(180, 1140)
            length = rng.uniform(52, 166)*(strength+.4)
            x = (rng.uniform(0, 720)-side*t*480) % 920-100
            alpha = rng.randint(26, 105)
            c.line([(x, y), (x+side*length, y-8)], (*color, alpha), rng.uniform(1.2, 3.6))
    return blend_overlay(img, paint)


def fx_weather(img, mode, t, seed):
    rng = random.Random(seed)
    def paint(c):
        for k in range(78 if mode == "rain" else 55):
            xx = rng.uniform(-30, 750)
            speed = rng.uniform(360, 690) if mode == "rain" else rng.uniform(28, 95)
            yy = (rng.uniform(0, 1280)+t*speed) % 1360-40
            if mode == "rain":
                x = (xx+t*110) % 780-30
                c.line([(x, yy), (x-12, yy+43)], (194, 224, 248, rng.randint(47, 135)), rng.uniform(1, 2.9))
            else:
                x = xx+18*math.sin(t*1.1+k)
                r = rng.uniform(1, 5)
                c.ellipse((x-r, yy-r, x+r, yy+r), (240, 252, 255, rng.randint(105, 205)))
    return blend_overlay(img, paint)


def fx_confetti(img, t, seed):
    rng = random.Random(seed+18)
    colors = [(254, 207, 100), (111, 234, 237), (239, 143, 207),
              (156, 152, 255), (219, 244, 193)]
    def paint(c):
        for k in range(58):
            x = rng.uniform(0, 720)+17*math.sin(t*2+k)
            y = (rng.uniform(-200, 1000)+t*rng.uniform(60, 125)) % 1350
            size = rng.uniform(3, 8)
            a = rng.uniform(0, TAU)+t*2
            pts = [
                (x+size*math.cos(a+j*math.pi/2), y+size*math.sin(a+j*math.pi/2))
                for j in range(4)
            ]
            c.poly(pts, (*rng.choice(colors), rng.randint(155, 235)))
    return blend_overlay(img, paint)


def fx_stars(img, t, seed, color):
    rng = random.Random(seed+160)
    def paint(c):
        for k in range(42):
            x = rng.uniform(10, 710)+17*math.sin(t*1.3+k)
            y = (rng.uniform(0, 1280)-t*13) % 1280
            r = rng.uniform(1.0, 3.3)*(1+.35*math.sin(t*3+k))
            alpha = int(90+95*(.5+.5*math.sin(t*2+k)))
            c.poly([(x, y-r), (x+r, y), (x, y+r), (x-r, y)], (*color, alpha))
    return blend_overlay(img, paint)


def fx_beam(img, x, y, t, u, color):
    img = gradient_glow(img, x, y, 367, color, 145)
    def paint(c):
        width = 19+36*smooth(u)
        c.poly([(x-width*1.1, -20), (x+width*1.2, -20),
                (x+width*1.9, y+42), (x-width*1.9, y+42)], (*color, 100))
        c.poly([(x-width*.34, -20), (x+width*.34, -20),
                (x+width*.68, y+48), (x-width*.68, y+48)], (240, 255, 250, 195))
        for k in range(3):
            radius = 60+(t*115+k*74)%220
            c.ellipse((x-radius, y+173-radius*.21, x+radius, y+173+radius*.21),
                      None, (*color, 143-k*26), 4)
    img = blend_overlay(img, paint)
    return fx_aura(img, x, y, t, u, color)


def fx_burst(img, x, y, t, u, color):
    # Ondas de choque e raios abstratos, sem violência realista.
    img = gradient_glow(img, x, y, 550, mix(color, (172, 134, 255), .5), 164)
    def paint(c):
        for k in range(16):
            a = k*TAU/16+t*.17
            radius = 1100
            c.poly([(x, y), (x+math.cos(a-.018)*radius, y+math.sin(a-.018)*radius),
                    (x+math.cos(a+.037)*radius, y+math.sin(a+.037)*radius)],
                   (*color, int(38+26*(1-u))))
        for k in range(4):
            r = 45+((t*115+k*42)%268)
            c.ellipse((x-r, y-r*.80, x+r, y+r*.80), None, (*color, 121-k*21), 3)
    img = blend_overlay(img, paint)
    return fx_stars(img, t, 93, color)


def magic_center(poses):
    for pose in poses:
        if pose.role == "hero":
            return pose.x, pose.y-260*pose.scale
    return 360, 635


def apply_effect(img, scene, moment, poses, project):
    name = scene.effect
    t, u = moment.local, moment.u
    color = COSTUMES[project.costume].accent
    x, y = magic_center(poses)
    if name == "none":
        return img
    if name == "aura":
        return fx_aura(img, x, y, t, u, color)
    if name == "rings":
        return light_rings(img, x, y+80, t, .94+.14*smooth(u), burst=u>.68)
    if name == "lightning":
        return fx_lightning(img, 360 if scene.action=="duel" else x, y, t, u, color)
    if name == "portal":
        return fx_portal(img, 456, 584, t, u, color)
    if name == "shield":
        return fx_shield(img, x, y, t, u, color)
    if name == "burst":
        return fx_burst(img, 360, 632, t, u, color)
    if name == "beam":
        return fx_beam(img, x, y, t, u, color)
    if name == "speed":
        return fx_speed(img, t, 1.0, color)
    if name in ("snow", "rain"):
        return fx_weather(img, name, t, project.seed+moment.index)
    if name == "confetti":
        return fx_confetti(img, t, project.seed+moment.index)
    if name == "stars":
        return fx_stars(img, t, project.seed+moment.index, color)
    return img


# ================================================================
# 05. FOTOGRAFIA, LEGENDAS E MONTAGEM
# ================================================================

MOOD_GRADE = {
    "adventure": ((235, 227, 210), .035, 1.06),
    "mystery": ((102, 125, 196), .055, 1.09),
    "epic": ((226, 162, 124), .035, 1.09),
    "warm": ((248, 193, 124), .06, .99),
    "dark": ((75, 92, 150), .075, 1.13),
}


def grade_color(img, mood):
    color, strength, contrast = MOOD_GRADE.get(mood, MOOD_GRADE["adventure"])
    img = Image.blend(img, Image.new("RGB", img.size, color), strength)
    img = ImageEnhance.Contrast(img).enhance(contrast)
    return ImageEnhance.Color(img).enhance(1.055)


@functools.lru_cache(maxsize=3)
def grain_mask(width, height, seed):
    sw, sh = max(1, width//5), max(1, height//5)
    rng = random.Random(seed)
    pixels = bytes(rng.randint(65, 188) for _ in range(sw*sh))
    noise = Image.frombytes("L", (sw, sh), pixels)
    return noise.resize((width, height), Image.Resampling.BILINEAR).convert("RGB")


def finish_image(img, mood, grain=True, seed=0):
    img = grade_color(img, mood)
    if grain:
        # Opacidade muito baixa: textura discreta, sem prejudicar a compressão.
        noise = grain_mask(img.width, img.height, seed%3)
        img = Image.blend(img, ImageChops.soft_light(img, noise), .10)
    img.paste((8, 12, 28), mask=vignette(img.width, img.height))
    return img


def fit_lines(canvas, text, start_size, max_size_px, max_lines, min_size=24):
    size = start_size
    lines = wrap(canvas.d, text, font(round(size*canvas.s)), round(max_size_px*canvas.s))
    while len(lines) > max_lines and size > min_size:
        size -= 1
        lines = wrap(canvas.d, text, font(round(size*canvas.s)), round(max_size_px*canvas.s))
    if len(lines) > max_lines:
        lines = lines[:max_lines]
        line = lines[-1].rstrip(".,; ")
        while line and canvas.d.textlength(line+"…", font=font(round(size*canvas.s))) > max_size_px*canvas.s:
            line = line[:-1]
        lines[-1] = line+"…"
    return lines, size


def text_overlay(img, scene, project, moment, settings):
    if not settings.subtitles and not settings.dialogue:
        return img
    layer = Image.new("RGBA", img.size)
    c = Canvas(layer)
    # A legenda é posicionada acima da área de interface típica de Shorts.
    if settings.subtitles and scene.caption.strip():
        lines, size = fit_lines(c, scene.caption, 42, 620, 3, 30)
        line_height = size*1.15
        y0 = 1024 - (len(lines)-1)*line_height*.5
        for i, line in enumerate(lines):
            c.text((360, y0+i*line_height), line, size, (255, 253, 248), 4.1)
    if settings.dialogue and scene.dialogue.strip() and .12 < moment.u < .88:
        lines, size = fit_lines(c, scene.dialogue, 32, 554, 3, 25)
        height = 65 + len(lines)*size*1.25
        y0 = 84
        accent = COSTUMES[project.costume].accent
        c.rect((55, y0, 665, y0+height), (11, 19, 41, 233), (*accent, 232), 2.5, r=18)
        speaker = safe_text(scene.speaker.upper(), 34)
        if speaker:
            c.text((360, y0+23), speaker, 20, accent)
        for i, line in enumerate(lines):
            c.text((360, y0+56+i*size*1.25), line, size, (250, 252, 255))
    return Image.alpha_composite(img.convert("RGBA"), layer).convert("RGB")


def title_card(img, project, moment):
    if moment.index != 0 or moment.u >= .11:
        return img
    # Exibe o título brevemente, sem sobrepor os diálogos subsequentes.
    layer = Image.new("RGBA", img.size)
    c = Canvas(layer)
    alpha = int(230*clamp(moment.u/.035))
    c.rect((52, 75, 668, 165), (9, 15, 36, 205), (*COSTUMES[project.costume].accent, 102), 2, r=16)
    lines, size = fit_lines(c, project.title, 36, 575, 2, 28)
    for i, line in enumerate(lines):
        c.text((360, 104+i*size*1.20), line, size, (247, 251, 255, alpha))
    return Image.alpha_composite(img.convert("RGBA"), layer).convert("RGB")


def transition_frame(img, scene, moment, settings):
    frames = max(1, round(settings.fps*.16))
    edge = min(moment.frame-moment.start, moment.end-moment.frame-1)
    if settings.transition == "cut" or edge >= frames:
        return img
    fraction = smooth(edge/frames)
    if settings.transition == "flash" and scene.effect in ("burst", "lightning", "beam", "rings"):
        color = (199, 236, 250)
        alpha = .26*(1-fraction)
        return Image.blend(img, Image.new("RGB", img.size, color), alpha)
    # Dissolve curto para fundo escuro, sem repetir o último quadro.
    alpha = .42*(1-fraction)
    return Image.blend(img, Image.new("RGB", img.size, (9, 13, 28)), alpha)


def render_frame(project, settings, frame_index, cuts=None, preview=False):
    moment = get_moment(frame_index, project.scenes, settings, cuts)
    scene = project.scenes[moment.index]
    scene,moment=cine.adventure(scene,moment,settings.fps)
    out_w, out_h = settings.width, settings.height
    # Antialiasing opcional: rasteriza elementos até 1,33x maiores e
    # reduz com Lanczos. Em Full HD limita-se a 1080 para economizar RAM.
    internal_w = min(1080, round(out_w*1.25)) if settings.antialias and not preview else out_w
    internal_w = max(out_w, internal_w)
    internal_h = round(internal_w*16/9)
    seed = project.seed % 10000
    img = world_background(scene.world, internal_w, internal_h, seed).copy()
    img = animate_environment(img, scene.world, moment.local, seed+moment.index, scene.mood)
    poses = director_poses(scene, moment)
    if scene.effect == "portal" and settings.effects:
        # O portal é desenhado atrás do personagem para dar profundidade.
        img = fx_portal(img, 456, 584, moment.local, moment.u, COSTUMES[project.costume].accent)
    if settings.effects and scene.effect == "beam":
        hx, hy = magic_center(poses)
        img = fx_beam(img, hx, hy, moment.local, moment.u, COSTUMES[project.costume].accent)
    if scene.action == "challenge":
        img = challenge_panel(img, moment, has_magic(project.idea))
    img = draw_artifact(img, scene, moment, project)
    img = pose_shadow(img, poses)
    draw_poses(img, poses, project, moment)
    if settings.effects and scene.effect == "beam":
        hx, hy = magic_center(poses)
        img = fx_aura(img, hx, hy, moment.local, moment.u, COSTUMES[project.costume].accent)
    elif settings.effects and scene.effect != "portal":
        img = apply_effect(img, scene, moment, poses, project)
    hero_center = next((p.x for p in poses if p.role == "hero"), None)
    img = camera_transform(img, scene, moment, hero_center)
    img = finish_image(img, scene.mood, settings.grain, project.seed)
    if not settings.wide: img = text_overlay(img, scene, project, moment, settings)
    img = title_card(img, project, get_moment(frame_index, project.scenes, settings, cuts))
    img = transition_frame(img, scene, moment, settings)
    if img.size != (out_w, out_h):
        img = img.resize((out_w, out_h), Image.Resampling.LANCZOS)
    if settings.wide:
        line=scene.caption if settings.subtitles else ""
        if settings.dialogue and scene.dialogue:line+="\n"+scene.speaker+" — "+scene.dialogue
        return cine.spread(img,WORLD_LABELS[scene.world],line,frame_index/settings.total,moment.index+1)
    return img


# ================================================================
# 06. TRILHA SONORA E SONOPLASTIA ORIGINAIS
# ================================================================
# Tons e envelopes são sintetizados em Python. Não usa música,
# fala ou arquivos de áudio de terceiros.

SAMPLE_RATE = 24000
MOOD_CHORDS = {
    "epic": [(146.83, 220, 293.66), (164.81, 246.94, 329.63), (130.81, 196, 261.63), (196, 293.66, 392)],
    "adventure": [(130.81, 164.81, 196), (146.83, 196, 220), (110, 164.81, 220), (98, 146.83, 196)],
    "mystery": [(110, 130.81, 164.81), (103.83, 130.81, 155.56), (98, 116.54, 146.83), (123.47, 146.83, 196)],
    "warm": [(130.81, 164.81, 196), (174.61, 220, 261.63), (146.83, 174.61, 220), (196, 246.94, 293.66)],
    "dark": [(98, 116.54, 146.83), (92.5, 110, 138.59), (110, 130.81, 155.56), (82.41, 98, 123.47)],
}


def oscillator(freq, t, phase=0):
    return math.sin(TAU*freq*t+phase)


def musical_sample(t, chord, rhythm):
    vibrato = .12*math.sin(TAU*.27*t)
    pad = 0.0
    for index, freq in enumerate(chord):
        pad += .027*oscillator(freq, t, vibrato+index*.3)
        pad += .008*oscillator(freq*2, t)
    step = int(t/rhythm) % len(chord)
    beat = t % rhythm
    envelope = math.exp(-beat*7.7)
    bass = .038*envelope*oscillator(chord[0]*.5, t)
    bell = .019*envelope*oscillator(chord[step]*2, t)
    return pad+bass+bell


def effect_sample(scene, local, length):
    # Cada efeito tem envelope próprio; sem ruído contínuo incômodo.
    local = max(0, local)
    effect = scene.effect
    if effect == "lightning":
        pulse = .14*math.exp(-local*10)
        return pulse*oscillator(48+27*local, local)+.024*oscillator(560+100*math.sin(local*9), local)
    if effect in ("rings", "aura", "beam", "portal"):
        rise = min(1, local/.35)
        tail = min(1, max(0, (length-local)/.36))
        return rise*tail*(.033*oscillator(155+57*local, local)+.015*oscillator(690+24*local, local))
    if effect == "burst":
        return .13*math.exp(-local*5)*oscillator(46+12*local, local)
    if effect == "speed":
        return .022*math.sin(TAU*70*local+.6*math.sin(local*15))*math.sin(math.pi*clamp(local/length))
    if effect == "confetti":
        beat = local % .23
        return .035*math.exp(-beat*22)*oscillator(930+(int(local/.23)%4)*180, beat)
    if scene.action == "jump":
        return .061*math.exp(-local*5)*oscillator(140+120*local, local)
    if scene.action == "encounter":
        return .021*math.exp(-local*8)*oscillator(660, local)
    return 0.0


def synthesize_score(path, project, settings, cuts=None):
    cuts = cuts if cuts is not None else timeline(project.scenes, settings.total)
    count = round(settings.duration*SAMPLE_RATE)
    samples = array.array("h")
    index = 0
    chord = MOOD_CHORDS["adventure"][0]
    for sample in range(count):
        t = sample/SAMPLE_RATE
        while index < len(project.scenes)-1 and t >= cuts[index+1]/settings.fps:
            index += 1
        scene = project.scenes[index]
        length = (cuts[index+1]-cuts[index])/settings.fps
        local = t-cuts[index]/settings.fps
        mood = scene.mood
        chord_set = MOOD_CHORDS.get(mood, MOOD_CHORDS["adventure"])
        chord = chord_set[index % len(chord_set)]
        val = 0.0
        if settings.music:
            # Crossfade leve entre cenas evita estalos de troca de acorde.
            current = musical_sample(t, chord, .38 if mood in ("epic", "adventure") else .52)
            if index > 0 and local < .22:
                previous = project.scenes[index-1]
                old_set = MOOD_CHORDS.get(previous.mood, MOOD_CHORDS["adventure"])
                old_chord = old_set[(index-1)%len(old_set)]
                old = musical_sample(t, old_chord, .38 if previous.mood in ("epic", "adventure") else .52)
                fraction = smooth(local/.22)
                current = old*(1-fraction)+current*fraction
            val += current
        if settings.sfx:
            val += effect_sample(scene, local, length)
        fade = min(1, t/.28, max(0, (settings.duration-t)/.48))
        val = val*fade*settings.audio_volume
        # Limitação suave de amplitude para manter a trilha sem clipping.
        val = math.tanh(val*1.3)
        samples.append(round(clamp(val, -.93, .93)*32767))
    if __import__("sys").byteorder != "little":
        samples.byteswap()
    with wave.open(str(path), "wb") as output:
        output.setnchannels(1)
        output.setsampwidth(2)
        output.setframerate(SAMPLE_RATE)
        output.writeframes(samples.tobytes())


# ================================================================
# 07. EXPORTAÇÃO DE VÍDEO COMPATÍVEL COM CELULAR E STREAMLIT
# ================================================================

def ffmpeg_args(destination, settings, audio_path=None):
    width, height = settings.output
    crf = 15 if settings.quality=="1080" else 16
    command = [
        ffmpeg_binary(), "-hide_banner", "-loglevel", "error", "-y",
        "-f", "rawvideo", "-pix_fmt", "rgb24",
        "-s", f"{width}x{height}", "-r", str(settings.fps),
        "-i", "pipe:0",
    ]
    if audio_path is not None:
        command.extend(["-i", str(audio_path), "-map", "0:v:0", "-map", "1:a:0",
                        "-c:a", "aac", "-b:a", "128k", "-t",str(settings.duration)])
    else:
        command.append("-an")
    command.extend([
        "-c:v", "libx264", "-preset", "veryfast", "-crf", str(crf),
        "-pix_fmt", "yuv420p", "-threads", "2",
        "-movflags", "+faststart", str(destination),
    ])
    return command


def render_project(destination, project, settings, progress=None):
    if not project.scenes:
        raise ValueError("Crie um roteiro primeiro.")
    if not 1 <= settings.duration <= 180:
        raise ValueError("Escolha duração de até 180 segundos.")
    cuts = timeline(project.scenes, settings.total)
    with tempfile.TemporaryDirectory() as folder, tempfile.TemporaryFile() as errors:
        audio_path = None
        if settings.music or settings.sfx:
            audio_path = Path(folder)/"trilha.wav"
            if progress:
                progress(0, 0, "Criando trilha sonora")
            synthesize_score(audio_path, project, settings, cuts)
        command = ffmpeg_args(destination, settings, audio_path)
        proc = subprocess.Popen(command, stdin=subprocess.PIPE, stdout=subprocess.DEVNULL, stderr=errors)
        try:
            for index in range(settings.total):
                image = render_frame(project, settings, index, cuts)
                proc.stdin.write(image.tobytes())
                if progress and (index % max(1, settings.fps//4) == 0 or index==settings.total-1):
                    scene_index = get_moment(index, project.scenes, settings, cuts).index+1
                    progress((index+1)/settings.total, scene_index, "Renderizando cenas")
            proc.stdin.close()
            if proc.wait() != 0:
                errors.seek(0)
                raise RuntimeError(errors.read().decode("utf-8", errors="replace")[-2000:] or "Falha no FFmpeg.")
        except BaseException as exc:
            if proc.poll() is None:
                proc.kill()
            if proc.stdin and not proc.stdin.closed:
                try:
                    proc.stdin.close()
                except OSError:
                    pass
            proc.wait()
            if isinstance(exc, BrokenPipeError):
                errors.seek(0)
                raise RuntimeError("FFmpeg: "+errors.read().decode("utf-8", errors="replace")[-2000:]) from exc
            raise
    if not os.path.exists(destination) or os.path.getsize(destination) < 1024:
        raise RuntimeError("O vídeo não foi gerado corretamente.")


def thumbnail(project, settings, scene_index, fraction=.55):
    # Prévia leve: tamanho menor, mesmo enquadramento, mesmos efeitos.
    quick = Settings(wide=settings.wide,
        quality="540",
        duration=settings.duration,
        subtitles=settings.subtitles,
        dialogue=settings.dialogue,
        effects=settings.effects,
        music=False,
        sfx=False,
        antialias=False,
        grain=settings.grain,
        transition=settings.transition,
    )
    cuts = timeline(project.scenes, quick.total)
    selected = min(len(project.scenes)-1, max(0, scene_index))
    index = cuts[selected] + round((cuts[selected+1]-cuts[selected]-1)*clamp(fraction))
    return render_frame(project, quick, index, cuts, preview=True)


# ================================================================
# 08. INTERFACE RESPONSIVA E EDITOR DE CENAS
# ================================================================

def label_options(options):
    return list(options.keys())


def selected_index(values, choice):
    return values.index(choice) if choice in values else 0


def pick(st, label, options, current, key):
    keys = label_options(options)
    return st.selectbox(label, keys, index=selected_index(keys, current),
                        format_func=lambda k: options[k], key=key)


def edit_scene(st, scene, index, revision, hero):
    prefix = f"minepet_{revision}_{index}_"
    with st.expander(f"Cena {index+1} — {WORLD_LABELS[scene.world]} / {ACTION_LABELS[scene.action]}", expanded=False):
        left, right = st.columns(2)
        with left:
            world = pick(st, "Cenário", WORLD_LABELS, scene.world, prefix+"world")
            action = pick(st, "Ação", ACTION_LABELS, scene.action, prefix+"action")
            shot = pick(st, "Enquadramento", SHOT_LABELS, scene.shot, prefix+"shot")
        with right:
            effect = pick(st, "Efeito", EFFECT_LABELS, scene.effect, prefix+"effect")
            mood = pick(st, "Atmosfera", MOOD_LABELS, scene.mood, prefix+"mood")
            weight = st.slider("Duração relativa", .5, 2.0, float(scene.weight), .25, key=prefix+"weight")
        caption = st.text_area("Legenda da cena", scene.caption, max_chars=180, key=prefix+"caption")
        speaker = st.text_input("Personagem que fala", scene.speaker, max_chars=36, key=prefix+"speaker")
        dialogue = st.text_area("Diálogo na tela", scene.dialogue, max_chars=180, key=prefix+"dialogue")
        supporting = st.checkbox("Personagens secundários quando a ação permitir", scene.supporting, key=prefix+"actors")
    return Scene(world, action, shot, effect, caption, speaker or hero, dialogue, weight, mood, supporting)


# O último sinal • curta independente em primeira pessoa
INK = "#201d2c"
POV = [
    ("Sala", "O sinal tocou às seis. A escola já estava vazia."),
    ("Alerta", "Então alguém escreveu no quadro…"),
    ("Corredor", "Lia correu. Eu fui atrás dela."),
    ("Porta", "Do outro lado, ouvi a minha voz."),
    ("Lia", "“Se você abrir, quem vai sair de lá?”"),
    ("Escolha", "O QUE VOCÊ FARIA?"),
]


def school(c, shot, u, t):
    sin, cos = math.sin, math.cos
    room = shot in ("Sala", "Alerta")
    alarm = shot != "Sala"
    run = shot == "Corredor"
    stride = t * 11
    sway = .07*sin(stride) if run else .025*sin(2*t)
    horizon = 602 + (15*cos(stride*2) if run else 5*sin(t*3))
    if room:
        horizon -= 121*(1-smooth(u)) if not alarm else 0
    distance = {"Sala":6.6, "Alerta":5.6-2.1*smooth(u),
                "Corredor":13-9*u, "Porta":4-1.9*smooth(u),
                "Lia":2.7, "Escolha":2.1}.get(shot, 3)
    side = 3.9 if room else 1.65
    eye = 1.27 if room else 1.52
    focus = 510
    def p(x,y,z):
        k = focus/max(.24,z)
        return 360+(x-sway)*k, horizon+(eye-y)*k
    def panel(x1,y1,x2,y2,z,color,edge=INK,w=2):
        c.rect((*p(x1,y2,z),*p(x2,y1,z)),color,edge,w)
    def quad(pts,color,edge=INK,w=2):
        c.poly([p(*v) for v in pts],color,edge,w)
    def wall(s,a,b,y,h,color,edge=INK):
        x = side*s
        quad([(x,y,a),(x,y,b),(x,h,b),(x,h,a)],color,edge)
    d = distance
    c.rect((0,0,720,1280),"#aa9b92" if alarm else "#ded6bb")
    quad([(-side,0,d),(side,0,d),(side,0,.3),(-side,0,.3)],"#b8998d" if alarm else "#d6c5ac")
    for i in range(-6,7):
        c.line([p(i*.62,0,d),p(i*.62,0,.4)],"#776365",1.3)
    for i in range(25):
        z=d-i*.62
        if z<.3: break
        c.line([p(-side,0,z),p(side,0,z)],"#776365",1.4)
    for s in (-1,1):
        wall(s,.3,d,0,3.3,"#d7beaa" if s<0 else "#e7cfb4")
        wall(s,.3,d,0,1.12,"#497676")
        wall(s,.3,d,0,.11,"#253d4b")
    panel(-side,0,side,3.3,d,"#d1bda3")
    panel(-side,0,side,1.12,d,"#416968")
    for i in range(9):
        z=d-i*1.8
        if z < .55: break
        a=max(.31,z-1.5)
        wall(1,a,z,1.15,2.88,"#283549")
        for j in range(3):
            b=a+(z-a)*j/3
            e=b+(z-a)*.30
            wall(1,b,e,1.23,2.8,"#f96550" if alarm else "#a5dfea")
            wall(1,b,e,1.23,1.66,"#a94145" if alarm else "#63999c")
        wall(-1,a,z-.14,.04,2.56,"#293643")
        wall(-1,a+.06,z-.21,.08,2.45,"#815349")
        wall(-1,a+.18,z-.34,1.53,2.23,"#344c59")
        if alarm:
            quad([(side,0,a),(side,0,z-.2),(-side,0,z-.98),(-side,0,a-.78)],"#d28874",None)
        if z>1:
            for width,y,col in [(.45,3.27,"#3d3941"),(.39,3.25,"#ff8b63" if alarm else "#fff9d3")]:
                quad([(-width,y,z),(width,y,z),(width,y,z-.38),(-width,y,z-.38)],col)
    if room:
        panel(-2.12,.84,2.12,2.69,d,"#f5d796")
        panel(-2.05,.91,2.05,2.62,d,"#214944")
        if alarm:
            c.text(p(0,1.8,d),"NÃO ABRA A 13"[:int(16*min(1,u*2))],110/d,"#ffaf93")
        else:
            c.text(p(0,1.87,d),"Projeto de ciências",100/d,"#ecedcd")
            c.text(p(0,1.4,d),"Luz  +  água  +  CO₂",78/d,"#dbd9b0")
        x,y=p(-2.73,2.35,d)
        r=125/d
        c.ellipse((x-r,y-r,x+r,y+r),"#f7eacd",INK,3)
        c.line([(x,y-r*.8),(x,y),(x,y+r*.55)],INK,3)
        for j in range(3):
            z=d-1.55-j*1.48
            if z<1: continue
            for x in (-2.6,-1.3,0,1.3,2.6):
                if x==0 and (alarm or j>0): continue
                for a in (-.41,.41):
                    panel(x+a-.025,0,x+a+.025,.73,z,"#364151")
                panel(x-.5,.65,x+.5,.78,z,"#d99653")
                panel(x-.32,.39,x+.32,.48,z-.35,"#447bae")
                for a in (-.28,.28):
                    panel(x+a-.02,0,x+a+.02,.96,z-.39,"#343748")
                panel(x-.34,.77,x+.34,1.08,z-.39,"#527fa2")
    else:
        panel(-.76,0,.76,2.47,d,"#203542")
        panel(-.68,.035,.68,2.39,d,"#336565")
        panel(-.58,.13,.58,2.29,d,"#407774")
        for i in range(4):
            panel(-.41,1.92+i*.075,.41,1.95+i*.075,d,"#1d343d")
        panel(-.3,1.35,.3,1.79,d,"#efb957")
        c.text(p(0,1.58,d),"13",151/d,INK)
        panel(.28,1,.54,1.06,d,"#ecc88c")
        panel(-.41,2.58,.41,2.76,d,"#872e39")
        panel(-.34,2.62,.34,2.72,d,"#ff7359",None)
        if shot=="Porta":
            panel(-.68,.04,-.68+.105*smooth(3*u-2),2.38,d,"#ffda87",None)
    if run or shot=="Lia":
        z=2.65+.2*sin(t*4) if run else 1.65-.22*smooth(u)
        x,y=p(.23*sin(t*3) if run else -.08,0,z)
        draw_lia(c,x,y,510/z,run,t,u)
    return alarm


def draw_lia(c,x,y,k,run,t,u):
    step=math.sin(t*11) if run else 0
    y-=k*(.04*abs(step)+.008*math.sin(t*4))
    def q(a,b): return x+k*a,y-k*b
    def oval(a,b,w,h,col,outline=INK):
        c.ellipse((*q(a-w,b+h),*q(a+w,b-h)),col,outline,k*.011)
    def limb(points,col,w):
        path=[q(a,b) for a,b in points]
        for shade,r in [(INK,w+.021),(col,w)]:
            c.line(path,shade,k*r)
            for a,b in points: oval(a,b,r/2,r/2,shade,None)
    skin="#bd714d"
    oval(.03,0,.29,.049,"#695255",None)
    for s in (-1,1):
        foot=.06+max(0,s*step)*.22
        limb([(s*.077,.7),(s*.096,.38+s*step*.09),(s*.11,foot)],"#293454",.115)
        oval(s*.12,foot,.084,.05,"#f7dfbe")
    oval(0,1.27,.294,.303,"#322030")
    for s in (-1,1):
        oval(s*.234,1.41,.115,.123,"#392335")
        oval(s*.221,1.323,.069,.024,"#e87d40")
        hand=(s*.256,.68+.155*s*step)
        if not run and s==1:
            hand=(.25+.12*smooth(3*u),.68+.55*smooth(3*u))
        limb([(s*.14,1.035),(s*.254,.855),hand],"#eda323",.106)
        oval(*hand,.063,.072,skin)
    c.poly([q(-.16,1.1),q(.16,1.1),q(.196,.62),q(-.196,.62)],"#f3aa29",INK,k*.012)
    if run:
        c.rect((*q(-.16,1.04),*q(.16,.67)),"#923247",INK,3,k*.07)
        c.rect((*q(-.13,.86),*q(.13,.71)),"#c54c4e",INK,2,k*.03)
        oval(0,1.315,.25,.245,"#392335")
        return
    oval(0,1.292,.239,.218,skin)
    for s in (-1,1):
        oval(s*.1,1.294,.079,.083,"#fff4e1")
        oval(s*.1+.023*math.sin(4*t),1.29,.037,.055,INK)
        oval(s*.1+.013,1.31,.011,.013,"white",None)
        c.line([q(.045*s,1.42),q(.165*s,1.39)],INK,k*.018)
        oval(s*.138,1.487,.127,.059,"#392335",None)
    oval(0,1.15,.048,.013+.032*abs(math.sin(10*t)),INK)


def pov_hands(c,shot,u,t):
    if shot=="Sala":
        dy=220*smooth(u)
        c.poly([(-80,843+dy),(800,843+dy),(860,1400),(-120,1400)],"#d49b62",INK,5)
        c.poly([(135,886+dy),(560,886+dy),(672,1260+dy),(43,1260+dy)],"#fff3d6",INK,4)
        for i in range(10):
            y=930+i*31+dy
            c.line([(152-i*7,y),(550+i*8,y)],"#97aabe",2)
        c.line([(350,887+dy),(351,1259+dy)],"#b19388",3)
        c.text((258,957+dy),"18h00",30,"#343658")
    for s in (-1,1):
        if shot in ("Porta","Escolha") and s<0: continue
        a=math.sin(t*11)*s if shot=="Corredor" else 0
        reach=smooth(u) if shot=="Porta" else 0
        x=360+s*(292+74*a-140*reach)
        y=1100+150*a+10*math.cos(t*4)-317*reach
        if shot=="Sala":
            x-=s*(91+24*math.sin(7*t))
            y+=220*smooth(u)-82
        elif shot in ("Lia","Alerta","Escolha"): y+=145
        def q(h,v): return x+h*s,y+v
        c.poly([q(220,375),q(-34,39),q(52,-14),q(410,225)],"#28477b",INK,5)
        c.poly([q(2,103),q(-41,39),q(48,-20),q(89,35)],"#3e6196",INK,4)
        skin="#ce8657"
        c.poly([q(-34,27),q(-88,-45),q(-51,-84),q(11,-65),q(46,-15)],skin,INK,4)
        for j in range(4):
            end=q(-101+29*j,-55-j*13-(54*reach if j==2 else 0))
            for col,w in [(INK,30),(skin,22)]:
                c.line([q(-57+21*j,-21-j*5),end],col,w)
                h,v=end
                c.ellipse((h-w/2,v-w/2,h+w/2,v+w/2),col)
        if shot=="Sala" and s==1:
            c.poly([q(-161,-18),q(42,-113),q(52,-96),q(-134,-11)],"#ffc64f",INK,3)
        c.line([q(-17,6),q(-89,-14)],INK,33)
        c.line([q(-19,5),q(-89,-15)],skin,25)


def pov_frame(settings,i,lines,choices):
    t=i/settings.fps
    idx=min(5,int(i*6/settings.total))
    u=i*6/settings.total-idx
    k,u,count=cine.beat(u,settings.duration/6)
    shot=POV[settings.school_shots[idx] if settings.school_shots else idx][0]
    w,h=settings.width,settings.height
    img=Image.new("RGB",(w,h))
    c=Canvas(img)
    final=idx==5 and k==count-1
    if (k or idx==5) and not final:shot=POV[(idx+k)%5][0]
    alarm=school(c,shot,u,t)
    pov_hands(c,shot,u,t)
    img=img.transform(img.size,Image.Transform.MESH,lens(w,h),Image.Resampling.BILINEAR)
    if alarm:
        img=Image.blend(img,Image.new("RGB",img.size,(87,13,28)),.12+.09*math.sin(t*5))
    img=Image.composite(Image.new("RGB",img.size,(14,12,29)),img,vignette(w,h))
    if settings.environments: img=rt.ambience(img,*settings.environments[idx],t)
    if final:
        img=Image.blend(img,Image.new("RGB",img.size,(9,12,30)),.55)
    c=Canvas(img)
    def label(txt,y,size,color):
        for sz in range(size,9,-1):
            parts=wrap(c.d,txt,font(round(sz*c.s)),570*c.s)
            if len(parts)<=2: break
        for j,line in enumerate(parts):
            c.text((349,y+(j-(len(parts)-1)/2)*sz*1.19),line,sz,color,4)
    if final:
        label(lines[idx],392,54,"white")
        for j,(name,col) in enumerate(zip(choices,["#156483","#bf402c"])):
            y=583+j*155+46*(1-smooth(u*6-j*.65))
            c.rect((43,y-65,655,y+65),col,INK,5,25)
            label(name,y,38,"white")
        label("Comente A ou B",905,37,"#ffcf54")
    elif settings.subtitles and not settings.wide:
        label(lines[idx],955 if idx==2 else 875,39,"#ffe18a")
    if settings.wide:return cine.spread(img,"Suspense escolar",lines[idx] if settings.subtitles else "",i/settings.total,idx+1)
    return img


@functools.lru_cache(maxsize=3)
def lens(w,h):
    def distort(x,y):
        dx,dy=x-w/2,y-h/2
        scale=.89+.107*((dx/w)**2+(dy/h)**2)*2
        return w/2+dx*scale,h/2+dy*scale
    mesh=[]
    for x in range(0,w,48):
        for y in range(0,h,48):
            b=min(y+48,h)
            r=min(x+48,w)
            mesh.append(((x,y,r,b),(*distort(x,y),*distort(x,b),*distort(r,b),*distort(r,y))))
    return mesh


def school_audio(path,seconds):
    # Uma camada de ambiente e eventos relativos ao início de cada plano.
    hz=24000
    part=seconds/6
    samples=array.array('h')
    sin=math.sin
    for n in range(hz*seconds):
        t=n/hz
        j=int(t/part)
        u=t-part*j
        a=.046*sin(TAU*55*t)+.026*sin(TAU*55.6*t)
        a+=.024*sin(TAU*82.4*t+sin(2*t))
        if j==0:
            v=u%1.1
            a+=.16*math.exp(-3*v)*(sin(TAU*660*v)+.42*sin(TAU*991*v))
        if j in (1,2):
            a+=.07*sin(TAU*313*t+19*sin(5*t))*(.5+.5*sin(t*5))
        if j in (2,3,4):
            v=u%(.286 if j==2 else .86)
            a+=.31*math.exp(-21*v)*(sin(TAU*74*v)+.31*sin(TAU*167*v))
        if j==3:
            a+=.065*sin(2050*t+5*sin(51*t))*smooth(u/part)
        if j==5:
            v=u%1.5
            a+=.15*math.exp(-3*v)*sin(TAU*392*v)
        gain=min(1,t*8,(seconds-t)*2,.22+min(u,part-u)*28)
        samples.append(int(31000*a*gain))
    with wave.open(str(path),"wb") as out:
        out.setparams((1,2,hz,0,"NONE","NONE"))
        out.writeframes(samples.tobytes())


def render_school(dest,settings,lines,choices,voice=None,progress=None):
    with tempfile.TemporaryDirectory() as folder, tempfile.TemporaryFile() as log:
        bg=Path(folder)/"som.wav"
        if settings.sfx:
            school_audio(bg,settings.duration)
        cmd=ffmpeg_args(dest,settings,bg if settings.sfx else None)
        if voice:
            src=Path(folder)/"voz"
            src.write_bytes(voice)
            pos=cmd.index("-c:v")
            # Apenas arquivos locais, com a voz completada por silêncio até o fim.
            args=["-protocol_whitelist","file,pipe","-i",str(src)]
            if settings.sfx:
                args+=["-filter_complex","[1:a]volume=0.34[bg];[2:a]aresample=48000,apad[v];[bg][v]amix=inputs=2:duration=first:normalize=0,alimiter=limit=0.94[m]","-map","0:v","-map","[m]"]
            else:
                args+=["-map","0:v","-map","1:a","-af","apad"]
            cmd=cmd[:cmd.index("-map") if settings.sfx else pos-1]+args+["-c:a","aac","-b:a","160k","-t",str(settings.duration)]+cmd[pos:]
        with subprocess.Popen(cmd,stdin=subprocess.PIPE,stderr=log) as process:
            try:
                for i in range(settings.total):
                    process.stdin.write(pov_frame(settings,i,lines,choices).tobytes())
                    if progress and i%10==0: progress((i+1)/settings.total)
                process.stdin.close()
                if process.wait(): raise BrokenPipeError
            except BrokenPipeError:
                process.wait()
                log.seek(0)
                raise RuntimeError(log.read().decode(errors="replace")[-700:])
            finally:
                if process.poll() is None: process.kill()
        if progress: progress(1.)


def school_ui(st,story):
    st.subheader("Direção em primeira pessoa")
    lines=[line.strip() for line in story.splitlines() if line.strip()]
    if len(lines)==1:
        lines=re.split(r"(?<=[.!?])\s+",lines[0])
    if len(lines)!=6 or any(len(line)>76 for line in lines):
        st.info("Para este modelo, escreva seis linhas com até 76 caracteres cada. A sexta linha é a pergunta final.")
        return
    with st.expander("Conferir os seis planos"):
        for (plan,_),line in zip(POV,lines): st.write(f"{plan} · {line}")
    choices=[k+"   "+st.text_input("Opção "+k,v,max_chars=30) for k,v in zip("AB",["Abrir a porta","Voltar com Lia"])]
    duration=st.session_state["length13"]
    school_shots=[]
    environments=[]
    with st.expander("Editar enquadramento, iluminação e clima"):
        for i,line in enumerate(lines):
            st.write(f"{i+1} · {line}")
            school_shots.append(st.selectbox("Plano",range(6),index=i,format_func=lambda j:POV[j][0],key=f"povshot{i}"))
            environments.append(rt.scene_controls(st,i,"school"))
    quality=st.selectbox("Resolução",list(PROFILES),index=1,format_func=lambda k:k+"p")
    captions=st.checkbox("Exibir legendas",True)
    sound=st.checkbox("Ambiente, passos e sinal",True)
    voice=st.file_uploader("Narração opcional desde o início do vídeo",type=["wav","mp3","m4a"])
    if voice:
        st.audio(voice.getvalue(),format=voice.type)
        st.caption("A gravação é cortada no fim do vídeo. Se for mais curta, o restante fica sem voz.")
    settings=Settings(wide=st.session_state.get("format14","").startswith("YouTube"),quality=quality,duration=duration,subtitles=captions,sfx=sound,school_shots=tuple(school_shots),environments=tuple(environments))
    selected=st.selectbox("Prévia",range(6),format_func=lambda i:POV[i][0])
    st.image(pov_frame(settings,round((selected+.64)*settings.total/6),lines,choices),width=270)
    srt="\n\n".join(f"{i+1}\n{srt_time(i*duration/6)} --> {srt_time((i+1)*duration/6)}\n{line}" for i,line in enumerate(lines) if line)
    st.download_button("Baixar legendas",srt,"escola.srt","text/plain")
    key=hashlib.sha256(repr((settings,lines,choices)).encode())
    if voice: key.update(voice.getbuffer())
    signature=key.hexdigest()
    if st.button("Gerar vídeo escolar",type="primary"):
        bar=st.progress(0.)
        try:
            with tempfile.TemporaryDirectory() as folder:
                target=Path(folder)/"escola.mp4"
                render_school(target,settings,lines,choices,voice.getvalue() if voice else None,bar.progress)
                st.session_state["pov_result"]=(signature,target.read_bytes())
        except (RuntimeError,OSError,ValueError) as error:
            st.error(f"Falha na exportação. Confira o áudio e o FFmpeg. {error}")
    saved,data=st.session_state.get("pov_result",(None,None))
    if saved==signature:
        st.video(data)
        st.download_button("Baixar MP4",data,"escola.mp4","video/mp4")


# Histórias com elenco • interpretação local em português
import sys
import io
import textwrap
import bisect

VOICE_WORKER = r"""
import espeakng_loader as loader, ctypes as c, json, sys, wave
from pathlib import Path
lib=c.CDLL(str(loader.get_library_path()))
rate=lib.espeak_Initialize(2, 50, str(Path(loader.get_data_path()).parent).encode(), 0x8000)
if rate<=0: raise ValueError("Voz indisponível")
chunks=[]
@c.CFUNCTYPE(c.c_int, c.c_void_p, c.c_int, c.c_void_p)
def receive(ptr,count,events):
    if ptr and count: chunks.append(c.string_at(ptr,2*count))
    return 0
lib.espeak_SetSynthCallback(receive)
for i,person,phrase in json.load(sys.stdin):
    variant=["m3","f3","m2","f4","m1","f2","m4"][person%7]
    if lib.espeak_SetVoiceByName(("pt-br+"+variant).encode()):
        raise ValueError("Voz em português indisponível")
    lib.espeak_SetParameter(1,156+person%3*5,0)
    lib.espeak_SetParameter(3,45+person%4*5,0)
    chunks.clear()
    data=phrase.encode("utf-8")
    if lib.espeak_Synth(data,len(data)+1,0,1,0,1,None,None) or not chunks:
        raise ValueError("Falha de síntese")
    with wave.open(str(i)+".wav","wb") as f:
        f.setparams((1,2,rate,0,"NONE","NONE"))
        f.writeframes(b"".join(chunks))
lib.espeak_Terminate()
"""

EXAMPLE8="""[Biblioteca]
Na última página do atlas, quatro amigos acharam uma estrela.
Lia: Espera! Ela está piscando.
Bento: E se for um pedido de socorro?
Nina: Olhem para o teto!
[Terraço]
Caio: Tem um buraco no céu.
Lia: Já sei! O mapa está de cabeça para baixo.
Bento: Vira, Lia!
De repente, a estrela voltou para casa."""
STAGES={"library":"Biblioteca","roof":"Terraço","class":"Sala de aula","hall":"Corredor",**WORLD_LABELS}
GEAR=["Óculos","Boné","Fones","Laço","Cachecol","Brincos","Mochila","Presilha"]
CAST8=[
    ("Lia","#ba6951","#341e32","#ffb333",0,["Óculos","Mochila"]),
    ("Bento","#864634","#21192a","#37bdad",1,["Boné","Fones"]),
    ("Nina","#ffbd85","#812941","#ef5c78",2,["Laço","Brincos"]),
    ("Caio","#d99861","#362537","#7179ed",3,["Cachecol"]),
    ("Sol","#9a5238","#231d32","#ae72da",1,["Presilha","Óculos"]),
    ("Davi","#e9a86e","#623124","#ea6841",3,["Mochila","Fones"]),
]


def script8(story):
    rows=[]
    names=[]
    place="library"
    for raw in story.strip().splitlines():
        line=raw.strip()
        if not line: continue
        match=re.match(r"^\[([^\]]+)\]\s*(.*)",line)
        if match:
            query=normalize_text(match[1].strip())
            place=next((k for k,v in STAGES.items() if query in (k,normalize_text(v),normalize_text(v).split()[0])),None)
            if not place: raise ValueError(f"Cenário desconhecido — {match[1]}. Use os nomes da lista.")
            line=match[2].strip()
            if not line: continue
        else:
            words=normalize_text(line)
            for key,terms in {**WORDS9,"class":["sala de aula"],"hall":["corredor"],"roof":["terraco","telhado"],"library":["biblioteca"],**WORLD_TERMS}.items():
                if any(re.search(r"\b"+re.escape(term)+(r"\b" if len(term)<=4 else ""),words) for term in terms):
                    place=key
                    break
        speaker=""
        m=re.match(r"^([\w À-ÿ.'-]{1,24}):\s*(.+)$",line)
        if m:
            name,line=m.groups()
            if normalize_text(name.strip()) not in ("narrador","narradora","narracao"):
                speaker=next((n for n in names if n.casefold()==name.strip().casefold()),name.strip())
                if speaker not in names: names.append(speaker)
        for sentence in re.split(r"(?<=[.!?])\s+(?=[A-ZÀ-Ú])",line):
            for chunk in textwrap.wrap(sentence,90):
                rows.append((place,speaker,chunk))
    if not rows: raise ValueError("Escreva a história antes de montar as cenas.")
    if len(names)>6: raise ValueError("Use até seis personagens com falas por história.")
    if len(rows)>100: raise ValueError("Divida a história em episódios de até 100 trechos.")
    return rows,names


def voices8(rows,cast,folder,auto=True,recordings=None):
    jobs=[]
    recordings=recordings or {}
    for i,(_,name,line) in enumerate(rows):
        if i in recordings:
            proc=subprocess.run([ffmpeg_binary(),"-v","error","-protocol_whitelist","file,pipe",
                 "-i","pipe:0","-vn","-ac","1","-ar","22050","-t","31",str(folder/f"{i}.wav")],
                 input=recordings[i],capture_output=True,timeout=45)
            if proc.returncode: raise ValueError(f"Confira a gravação do trecho {i+1}.")
        elif auto:
            jobs.append((i,cast[name]["voice"] if name else 0,line))
    if jobs:
        proc=subprocess.run([sys.executable,"-c",VOICE_WORKER],input=json.dumps(jobs).encode(),cwd=folder,capture_output=True,timeout=100)
        if proc.returncode: raise ValueError("Falha na voz local. Instale espeakng-loader ou desative as vozes automáticas. "+proc.stderr.decode(errors="replace")[-240:])


def cast8(names):
    people={}
    for i,name in enumerate(names or [c[0] for c in CAST8[:4]]):
        _,skin,hair,shirt,style,gear=CAST8[i]
        people[name]=dict(skin=skin,hair=hair,shirt=shirt,style=style,gear=gear,voice=i+1)
    return people


def character8(c,person,x,y,k,t,look,active,mouth,idx,emotion,action=0):
    """Rig com pivôs locais para cabeça, cotovelos, olhos e acessórios."""
    from PIL.ImageColor import getrgb
    sin,cos=math.sin,math.cos
    skin,hair,shirt=map(getrgb,[person[a] for a in ("skin","hair","shirt")])
    style=person["style"]
    gear=person["gear"]
    dark=mix(shirt,(23,12,44),.36)
    shadow=mix(skin,(104,22,57),.31)
    highlight=mix(hair,(254,189,148),.23)
    light=mix(shirt,(255,242,168),.45)
    phase=t*2.9+idx*2
    base=y
    y+=k*(3*sin(phase)+4*mouth)
    def p(a,b): return (x+a*k,y+b*k)
    def oval(a,b,w,h,col,edge=INK,width=3):
        c.ellipse((*p(a-w,b-h),*p(a+w,b+h)),col,edge,width*k)
    def poly(points,col,edge=INK,w=3):
        c.poly([p(*v) for v in points],col,edge,w*k)
    def line(points,col,w=3):
        c.line([p(*v) for v in points],col,w*k)
    def stroke(points,col,w):
        for color,size in [(INK,w+6),(col,w)]:
            line(points,color,size)
            for a,b in points: oval(a,b,size/2,size/2,color,None)
    def box(a,b,w,h,col,r=9,edge=INK):
        c.rect((*p(a,b),*p(a+w,b+h)),col,edge,3*k,r*k)
    navy="#292644"
    oval(0,323,117,16,"#36263f",None)
    for side in (-1,1):
        a=side*32
        foot=310+(base-y)/k-(42*max(0,side*sin(9*t)) if action%6==1 else 0)
        stroke([(a,173),(a*1.2,237),(a*1.39,foot-7)],navy,46)
        line([(a+12,200),(a*1.39+12,foot-25)],"#48436b",6)
        box(a*1.5-36,foot-26,72,38,shirt,17)
        box(a*1.5-38,foot,76,14,"#fff3ce",6)
        for b in (0,9): line([(a*1.45-9,foot-16+b),(a*1.45+11,foot-16+b)],"white",3)
    if style==2: box(-102,-92,204,202,hair,55)
    if "Mochila" in gear: box(-95,43,190,128,"#b5414a",28)
    poly([(-70,44),(-31,19),(32,19),(70,44),(72,184),(-74,184)],shirt)
    poly([(-68,69),(-44,144),(67,166),(70,182),(-72,182)],dark,None)
    line([(-64,170),(63,170)],light,4)
    oval(0,39,31,22,shadow)
    for s in (-1,1):
        if "Mochila" in gear:
            stroke([(s*50,47),(s*48,132)],"#78364a",14)
            box(s*49-9,108,18,15,"#ffce70",3)
        raised=active and s==(1 if look>=0 else -1)
        f=.78+.16*sin(5*t) if raised else .04+.025*sin(phase)
        if action:
            f=(.45+.42*s*sin(8*t),1.32,.89 if s>0 else 0,.15,1.15+.23*sin(t*5),.65+.54*s*cos(4*t))[ (action-1)%6 ]
        elbow=(s*(82+14*f),114-38*f)
        hand=(s*(83+45*f),171-132*f)
        stroke([(s*65,58),elbow,hand],shirt,36)
        line([(s*75,61),(s*(91+14*f),109)],light,5)
        oval(*hand,20,22,skin)
        if raised:
            stroke([(hand[0],hand[1]),(hand[0]+s*4,hand[1]-30)],skin,12)
        oval(hand[0]-s*13,hand[1]-6,8,10,skin)
    if "Cachecol" in gear:
        box(4,55,40,103,"#db3c49",9)
        line([(5,133),(41,133)],"#ffc95c",8)
        box(-65,24,130,45,"#f9534f",19)
    else:
        poly([(0,81),(20,102),(0,123),(-20,102)],light,None)
        oval(0,102,8,8,shirt,None)
    # Cabeça articulada pelo ritmo da voz
    x+=k*3*sin(phase)
    y+=k*(2*cos(phase)+mouth*4)
    oval(0,-68,106,111,hair)
    if style==0:
        for s in (-1,1):
            oval(s*86,-140,46,47,hair)
            oval(s*90,-155,23,10,highlight,None)
            oval(s*77,-110,23,9,shirt)
    if style==1:
        for j in range(9):
            a=j*math.pi/8
            oval(94*cos(a),-84-76*sin(a),30,32,hair)
    for s in (-1,1):
        oval(s*91,-26,20,25,skin)
        oval(s*96,-25,9,11,shadow,None)
        if "Brincos" in gear: oval(s*98,-3,7,11,"#ffd25b",INK,2)
    oval(0,-50,95,94,shadow)
    oval(3,-56,90,92,skin,None)
    oval(30,-87,38,30,mix(skin,(255,221,150),.18),None)
    x+=k*look*9
    blink=(t+idx*.8)%3.07<.115
    for s in (-1,1):
        a=s*40
        oval(a*1.37,-13,17,7,mix(skin,(244,64,77),.32),None)
        if blink:
            line([(a-19,-41),(a,-37),(a+19,-41)],INK,5)
        else:
            oval(a,-44,23,28,"#fff8ec")
            b=a+look*8
            oval(b,-42,14,21,"#5d3640")
            oval(b,-46,11,15,INK,None)
            oval(b-5,-55,5,6,"white",None)
            oval(b+6,-35,2.6,3,"#ffda9e",None)
        lift=9 if active and emotion else 0
        line([(a-s*19,-80-lift),(a,-86-lift),(a+s*18,-80)],hair,6)
        if "Óculos" in gear:
            oval(a,-43,35,36,None,navy,6)
            line([(a-19,-64),(a-10,-71)],"white",3)
    if "Óculos" in gear: line([(-6,-48),(6,-48)],navy,6)
    line([(-3,-28),(-7,-19),(2,-17)],shadow,4)
    if mouth>.13:
        oval(0,7,13+mouth*6,4+mouth*12,"#552131")
        oval(0,9+mouth*5,10,3+3*mouth,"#ff8690",None)
        if mouth>.45: box(-11,6-mouth*10,22,5,"#fff9dd",2,None)
    elif emotion and active: oval(0,6,7,5,INK,None)
    else: line([(-15,3),(-7,8),(3,9),(15,3)],INK,4)
    x-=k*look*9
    if style==3:
        poly([(-101,-60),(-105,-145),(-132,-164),(-54,-164),(-23,-203),(-14,-170),(65,-184),(102,-144),(91,-69),(57,-115),(7,-93),(13,-119),(-72,-94)],hair)
    else:
        poly([(-94,-54),(-95,-133),(-48,-163),(27,-166),(93,-123),(95,-67),(52,-108),(37,-94),(10,-119),(-34,-93),(-22,-115),(-77,-88)],hair,None)
    line([(-70,-126),(-47,-142),(-19,-149)],highlight,8)
    if "Boné" in gear:
        oval(0,-140,106,56,shirt)
        box(-112,-138,190,28,dark,14)
        oval(8,-166,15,14,"#fff2be")
    if "Laço" in gear:
        poly([(-49,-158),(-113,-186),(-107,-126),(-47,-159),(-10,-198),(1,-142)],shirt)
        oval(-53,-158,16,16,"#ffce58")
    if "Presilha" in gear:
        stroke([(56,-115),(83,-98)],"#ffcb62",9)
    if "Fones" in gear:
        for s in (-1,1):
            box(s*108-18,-74,36,76,navy,16)
            box(s*111-10,-61,20,50,light,9)


@functools.lru_cache(maxsize=3)
def set8(place,w,h):
    if place in WORLD6: return world_background(place,w,h,42).copy()
    img=sky_gradient(w,h,(22,21,70),(227,125,116))
    c=Canvas(img)
    if place in ("class","hall"):
        school(c,"Sala" if place=="class" else "Porta",.13,0)
        return img
    rng=random.Random(487)
    for j in range(180):
        x,y=rng.randrange(720),rng.randrange(700)
        r=rng.choice([1,1,2,3])
        c.ellipse((x-r,y-r,x+r,y+r),"#fff2cd")
    c.ellipse((454,144,578,268),"#ffdeb0")
    c.ellipse((429,121,553,245),"#4b316a")
    for row,col in enumerate(["#533567","#292551"]):
        for x in range(-20,730,64):
            y=rng.randint(348,540)+row*125
            c.rect((x,y,x+64,822),col)
            for i in range(3):
                for j in range(6):
                    if rng.random()<.6:
                        a=x+i*18+7
                        b=y+j*24+9
                        c.rect((a,b,a+9,b+14),rng.choice(["#ffc478","#de8880","#8574aa"]))
    c.rect((0,747,720,1280),"#413255")
    for i in range(-8,9):
        c.line([(360+56*i,747),(360+247*i,1280)],"#291f40",4)
    for y in (782,843,942,1087,1271):
        c.line([(0,y),(720,y)],"#291f40",4)
    if place=="library":
        for x in (-30,517):
            c.rect((x,0,x+235,780),"#3a2037",INK,6)
            for y in range(60,780,118):
                a=x+10
                while a<x+203:
                    b=a+rng.randrange(13,32)
                    top=y-rng.randrange(56,104)
                    col=rng.choice(["#c95748","#c98441","#428088","#523a63","#844268","#417273"])
                    c.rect((a,top,b,y),col,INK,2,3)
                    c.line([(a+4,top+12),(b-4,top+12)],"#ffc887",3)
                    c.line([(a+4,y-12),(b-4,y-12)],"#ffc887",2)
                    a=b+1
                c.rect((x,y,x+235,y+14),"#975143",INK,3)
        for x in (211,360,509):
            c.rect((x-7,0,x+7,748),"#783c3d",INK,3)
        for y in (175,465,710):
            c.rect((206,y,515,y+13),"#713841",INK,3)
        for x in (104,616):
            c.line([(x,0),(x,166)],INK,7)
            c.ellipse((x-38,152,x+38,233),"#ffdc86",INK,4)
            c.poly([(x-77,194),(x-27,124),(x+27,124),(x+77,194)],"#28777e",INK,5)
            img=gradient_glow(img,x,219,191,(255,176,64),152)
            c=Canvas(img)
    else:
        for x in range(0,721,72): c.rect((x,535,x+9,747),"#27233f")
        c.rect((0,531,720,550),"#211d39")
        c.line([(0,533),(720,533)],"#ce91aa",4)
    img.paste((12,10,44),mask=vignette(w,h))
    return img


# Direção de arte compartilhada pelos dois estilos.
from PIL.ImageColor import getrgb

STYLE9 = ["Arredondado","Blocos"]
EXTRA9 = {"room":"Quarto","avenue":"Rua","drug":"Farmácia","sunset":"Cidade ao pôr do sol"}
STAGES.update(EXTRA9)
WORDS9={"room":["quarto","dormitorio"],"avenue":["rua","avenida","bairro"],
        "drug":["farmacia","drogaria"],"sunset":["por do sol","entardecer"]}
SAMPLE9="""[Quarto]
Lia: Bento, achei uma pista!
[Rua]
Bento: Siga as luzes azuis.
[Farmácia]
Lia: Olha o reflexo no vidro!
[Cidade ao pôr do sol]
O céu inteiro virou um mapa."""


def cube_actor(c,person,x,y,k,t,look,active,mouth,idx,emotion,action=0):
    skin,hair,shirt=[getrgb(person[a]) for a in ("skin","hair","shirt")]
    style=person["style"]
    gear=person["gear"]
    dark=mix(shirt,(22,15,46),.38)
    light=mix(shirt,(255,242,196),.6)
    shine=mix(hair,(255,195,145),.23)
    black=(31,27,50)
    white=(255,246,224)
    gold=(255,197,73)
    red=(207,56,68)
    offset=math.sin(t*3+idx*2)
    def box(a,b,w,h,color,d=0,edge=None):
        if d:
            block(c,x+a*k,y+b*k,w*k,h*k,d*k,color,edge or black)
        else:
            c.rect((x+a*k,y+b*k,x+(a+w)*k,y+(b+h)*k),color,edge,2*k)
    box(-94,308,196,19,(41,29,56))
    for s in (-1,1):
        a=s*34-28+(s*14*math.sin(9*t) if action%6==1 else 0)
        box(a,151,53,148,(50,52,85),12)
        box(a+6,219,40,17,(66,70,105))
        box(a-6,284,62,32,shirt,10)
        box(a-6,307,62,10,white)
        box(a+5,288,27,6,white)
    y+=k*offset*3
    if "Mochila" in gear: box(-78,48,153,105,red,18)
    box(-66,34,123,141,shirt,14)
    box(-65,153,121,21,dark)
    box(-24,34,42,17,skin)
    box(-14,86,22,33,light)
    box(-20,92,34,21,light)
    box(-9,97,12,12,shirt)
    for s in (-1,1):
        a=60 if s>0 else -110
        if "Mochila" in gear:
            box(s*41-11,38,15,95,(105,38,58))
            box(s*41-12,99,17,13,gold)
        up=active and s==(1 if look>=0 else -1)
        if action:up=action%6 in (2,5) or (action%6==3 and s==1) or (action%6 in (0,1) and s*math.sin(t*6)>0)
        box(a,42,42,67,shirt,10)
        box(a,80,42,16,dark)
        if up:
            by=17+12*math.sin(t*6)
            box(a+23*s,by,39,100-by,dark,9)
            box(a+23*s,by-36,39,39,skin,9)
            box(a+23*s+12,by-51,13,16,skin,5)
        else:
            h=51+offset*s*7
            box(a,102,40,h,shirt,9)
            box(a,102+h,40,36,skin,9)
    if "Cachecol" in gear:
        box(-68,35,128,30,red,8)
        box(7,64,33,80,red,6)
        box(7,119,33,9,gold)
    x+=k*(look*7-5)
    y+=k*(mouth*5+2*offset)
    if style==2: box(-101,-98,197,173,hair,20)
    box(-95,-130,178,162,skin,22)
    box(-93,18,175,13,mix(skin,(116,44,58),.19))
    box(-99,-147,188,43,hair,20)
    for j,h in enumerate(((59,18,2,22,58),(38,16,28,13,40),(80,29,15,8,79),(60,30,15,6,40))[style]):
        box(-99+j*38,-110,37,h,hair)
    if style==3:
        for j in range(4): box(-94+j*41,-182+j*10,43,36,hair,14)
    if style==1:
        for j in range(6): box(-102+j*32,-154-(j%2)*13,35,36,hair,10)
    if style==0:
        for a in (-120,59): box(a,-174,49,43,hair,11)
    box(-75,-138,40,8,shine)
    for s in (-1,1):
        a=s*42-5
        if "Brincos" in gear: box(s*94-10,3,14,22,gold,5)
        if (t+.84*idx)%3.3<.125:
            box(a-20,-40,40,6,black)
        else:
            box(a-20,-62,40,37,white)
            pupil=a+round(9*look)-10
            box(pupil,-62,20,37,black)
            box(pupil+2,-59,8,8,white)
        box(a-21,-83-(9 if active and emotion else 0),41,7,hair)
        box(a-16,-14,31,8,mix(skin,red,.29))
        if "Óculos" in gear:
            box(a-32,-72,64,58,None,edge=black)
            box(a-33,-75,67,6,black)
            box(-16,-54,22,6,black)
        if "Fones" in gear:
            box(85 if s>0 else -118,-80,25,71,black,7)
            box(89 if s>0 else -114,-64,16,42,light)
    if mouth>.13:
        box(-23,-7,34,6+mouth*19,(73,26,43))
        box(-18,-4+mouth*14,24,5,(246,122,132))
    else:
        box(-19,2,28,5,black)
        box(9,-3,5,7,black)
    if "Boné" in gear:
        box(-100,-167,191,54,shirt,19)
        box(-117,-126,203,17,dark,12)
        box(-18,-158,25,23,light)
    if "Laço" in gear:
        for a in (-116,-64): box(a,-163,40,44,shirt,7)
        box(-82,-151,23,23,gold,5)
    if "Presilha" in gear: box(37,-117,42,12,gold,4)


# Direção de arte • os fundos são compostos uma vez por plano e resolução.


def palette10(w,h,stops):
    """Gradiente em coordenadas de cena, com transição suave entre matizes."""
    strip=Image.new("RGB",(1,h))
    for (a,col),(b,end) in zip(stops,stops[1:]):
        for y in range(round(a*h/1280),round(b*h/1280)):
            strip.putpixel((0,y),mix(getrgb(col),getrgb(end),smooth((y*1280/h-a)/(b-a))))
    return strip.resize((w,h),Image.Resampling.NEAREST)


class Set10:
    def __init__(self,w,h,cubes,seed):
        self.w,self.h=w,h
        self.cubes=cubes
        self.r=random.Random(seed)

    def paint(self,img):
        self.img=img
        self.c=Canvas(img)

    def glow(self,x,y,r,col,alpha):
        self.paint(gradient_glow(self.img,x,y,r,getrgb(col),alpha))

    def rect(self,x,y,w,h,col,r=0,d=0,edge=None):
        if self.cubes and d:
            block(self.c,x,y,w,h,d,getrgb(col),edge or "#332c47")
        else:
            self.c.rect((x,y,x+w,y+h),col,edge,2,0 if self.cubes else r)

    def dot(self,x,y,r,col):
        if not self.cubes:
            self.c.ellipse((x-r,y-r,x+r,y+r),col)
        elif r<7:
            self.rect(x-r,y-r,r*2,r*2,col)
        else:
            for j in range(-9,10):
                half=round(math.sqrt(94-j*j))*r/9.6
                self.rect(x-half,y+(j-.5)*r/9.5,half*2,r/9.5+.5,col)

    def skyline(self,night=False):
        if night:
            colors=[(0,"#121443"),(296,"#463384"),(505,"#ab638b"),(1280,"#ed9971")]
        else:
            colors=[(0,"#352565"),(200,"#a24f91"),(415,"#ff8964"),(586,"#ffda8b"),(1280,"#492647")]
        self.paint(palette10(self.w,self.h,colors))
        r=self.r
        for i in range(116):
            x,y=r.randrange(720),r.randrange(360)
            self.dot(x,y,r.uniform(.6,2),"#fff0c6")
            if i%14==0:
                self.c.line([(x-5,y),(x+5,y)],"#ffddd0",1)
                self.c.line([(x,y-6),(x,y+6)],"#fff2da",1)
        if night:
            self.dot(439,267,59,"#fff3ca")
            self.dot(418,248,55,"#392e79")
            self.glow(439,262,155,"#ffde9c",66)
        else:
            self.dot(363,391,142,"#fff2ae")
            for j in range(6):
                self.rect(210,390+20*j,306,3+j,"#ff976f")
            self.glow(364,401,300,"#ffb644",76)
        for i in range(32):
            x=r.choice([-50,487])+r.randrange(175)
            y=r.randrange(189,470)
            self.rect(x,y,r.randrange(69,258),r.randrange(3,10),"#644587" if night else "#ffa278",8)
        for j,col in enumerate(["#aa5a80","#743f73","#462e62","#201f43"] if not night else ["#64477f","#423771","#252554","#131c41"]):
            x=-32
            while x<730:
                width=r.randint(36,71)+8*j
                y=r.randint(395,512)+74*j-abs(x-358)*.15
                if night: y-=30
                self.rect(x,y,width,910-y,col)
                side=mix(getrgb(col),(16,18,50),.27)
                self.rect(x,y,width*.25,910-y,side)
                self.rect(x+width*.25,y,width*.75,3,"#e79281" if not night else "#8a78c9")
                if r.random()<.55:
                    self.rect(x+11,y-19,width*.5,20,col)
                    self.rect(x+18,y-54,3,40,col)
                    self.dot(x+19,y-54,2,"#ff9382")
                for a in range(x+int(width*.3),x+width-8,12+2*j):
                    for b in range(round(y)+11,823,18+2*j):
                        if r.random()<.45:
                            self.rect(a,b,6+j,9+j,r.choice(["#ffb27c","#ffde9b","#62c9cf","#a79ada"]))
                x+=width+r.randint(1,7)
        if not night:
            self.glow(357,461,310,"#ff8860",90)

    def plant(self,x,y,k):
        for i in range(13):
            a=i*2.4
            dx=math.sin(a)*48*k
            dy=-(46+38*math.cos(a))*k
            end=x+dx,y+dy
            self.c.line([(x,y),end],"#224752",3*k)
            self.dot(*end,k*(12+4*(i%3)),["#195061","#247b73","#60a66d","#9abc65"][i%4])
        self.rect(x-32*k,y,64*k,56*k,"#b65047",9,5,"#502f45")
        self.rect(x-37*k,y-3*k,74*k,15*k,"#ed9160",5,4)
        self.rect(x-25*k,y+16*k,7*k,31*k,"#dd7856",3)

    def terrace(self):
        self.skyline()
        self.rect(0,801,720,480,"#372347")
        for i in range(-8,9):
            self.c.line([(360+i*53,802),(360+i*233,1280)],"#96507b",3)
        for y in (810,835,875,938,1040,1192):
            self.rect(0,y,720,3,"#c16b88")
        for i in range(62):
            y=self.r.randint(807,1050)
            self.rect(355+self.r.randint(-90,55),y,self.r.randint(8,60),2,"#ffb475")
        self.glow(350,836,238,"#fa6d54",80)
        for x in range(-18,728,79):
            self.rect(x,633,10,169,"#1c1835",2,3)
        self.rect(0,619,720,20,"#211e3d",5,6)
        self.rect(0,619,720,3,"#ffc08d")
        self.plant(28,749,1.1)
        self.plant(681,750,1.4)
        for s in (-1,1):
            pts=[(360+s*i,54+149*math.sin(i/265)) for i in range(0,370,4)]
            self.c.line(pts,"#251933",4)
            for x,y in pts[26::15]:
                self.rect(x-4,y,8,12,"#30203e")
                self.dot(x,y+18,8,"#ffe39d")
                self.glow(x,y+18,43,"#ffb348",72)

    def bedroom(self):
        self.skyline(True)
        window=self.img.copy()
        self.paint(palette10(self.w,self.h,[(0,"#332453"),(528,"#a3576c"),(793,"#563557"),(1280,"#2d193a")]))
        for x in range(0,740,32):
            self.rect(x,0,3,780,"#824566")
        self.rect(114,86,492,507,"#291b43",16,10)
        self.rect(127,100,466,476,"#ce715f",8,8)
        box=(*self.c.p((143,116)),*self.c.p((577,563)))
        self.img.paste(window.crop(box),box)
        for x in (276,483):
            self.rect(x,114,11,453,"#462543",3,3)
            self.rect(x+10,114,2,451,"#c58b85")
        self.rect(143,329,435,12,"#442341")
        self.rect(96,566,535,27,"#db8161",5,6,"#50234a")
        for x in (75,519):
            for j in range(5):
                a=x+j*26
                self.rect(a,80,33,544,"#393768" if j%2 else "#59518d",15,4)
                self.rect(a+4,98,5,494,"#7764a1",3)
            self.rect(x-6,357,147,37,"#c17556",11,7)
            self.rect(x-6,358,147,7,"#ffd088",4)
        self.rect(43,62,640,19,"#e39065",8,6)
        for x in (43,683): self.dot(x,71,15,"#ffc87d")
        for x in range(0,740,87):
            self.c.line([(x,785),(x*2-360,1280)],"#331c32",3)
        self.rect(0,770,720,24,"#43253f")
        self.rect(420,523,367,252,"#63334c",27,15,"#311f41")
        self.rect(401,601,340,190,"#ae5462",27,10)
        self.rect(468,556,187,84,"#ffd3a8",35,10,"#743958")
        self.rect(481,568,162,56,"#ffe6c3",26)
        self.rect(392,632,353,119,"#346d89",19,10,"#362440")
        for x in range(408,759,48):
            self.rect(x,634,18,112,"#4193a3",4)
        self.rect(394,634,337,21,"#8ecac5",9,5)
        self.rect(-12,626,203,167,"#693044",7,8)
        for y in (635,706):
            self.rect(-6,y,185,65,"#be5f46",8,6)
            self.dot(95,y+31,10,"#faba58")
        self.rect(76,467,11,159,"#4c253a",6,3)
        self.rect(38,609,86,14,"#68263d",6,4)
        self.dot(82,523,35,"#fff3a7")
        self.c.poly([(28,420),(128,420),(164,523),(0,523)],"#ffc157","#822d3d",4)
        self.rect(0,510,163,12,"#fff0aa",4)
        self.plant(212,520,.78)
        self.glow(79,502,290,"#ff9b32",156)
        self.glow(82,511,104,"#fff190",136)
        self.glow(439,267,201,"#737aff",60)

    def pavement(self):
        self.rect(0,716,720,564,"#58546b")
        self.rect(0,716,720,169,"#e3ba97")
        for x in range(-256,1050,107):
            self.c.line([(x,717),(360+(x-360)*1.65,885)],"#956f76",2)
        for y in (733,781,856):
            self.rect(0,y,720,3,"#aa7971")
        self.rect(0,868,720,25,"#ab7674")
        self.rect(0,893,720,12,"#403f5a")
        for x in range(-65,740,205):
            self.rect(x,1021,104,22,"#ecd5ad",2)
        for j in range(170):
            x=self.r.randrange(720)
            y=self.r.randint(908,1279)
            self.rect(x,y,self.r.randrange(2,19),1,"#776d7a")

    def pharmacy(self):
        self.paint(palette10(self.w,self.h,[(0,"#316d92"),(360,"#e2f9da"),(1280,"#de8469")]))
        for x in range(-10,740,155):
            self.rect(x,55,137,150,"#204262",7,6)
            self.rect(x+9,60,119,122,"#70a8b6",5)
            self.rect(x+60,60,7,128,"#204262")
        self.pavement()
        self.rect(-3,186,730,549,"#ffdfae",0,0,"#442943")
        for x in range(5,725,56): self.rect(x,190,3,541,"#e5b592")
        self.rect(-3,320,734,405,"#214650",5,7)
        for j in range(3):
            x=17+233*j
            self.rect(x,335,219,373,"#32717b",6)
            self.rect(x+6,346,206,349,"#7cc7c4",5)
            for b in (404,487,573,657):
                for m in range(9):
                    a=x+13+m*21
                    height=self.r.randint(23,43)
                    col=self.r.choice(["#f4ddd0","#34999b","#dc8874","#ebe8b8","#f5b45e"])
                    self.rect(a,b-height,17,height,col,4,2)
                    self.rect(a,b-height+9,17,7,"#f8f2ce",2)
                    self.rect(a+2,b-height-3,13,5,"#456e85",2)
                self.rect(x+5,b,209,12,"#427381",3,2)
                self.rect(x+5,b,209,3,"#f3edbf")
            self.c.poly([(x+7,527),(x+7,476),(x+134,348),(x+187,348)],"#b8ebe1")
            self.c.poly([(x+10,559),(x+10,546),(x+201,350),(x+210,350)],"#d3f0d8")
        self.rect(0,664,720,63,"#286669",3,5)
        self.rect(0,718,720,12,"#20334b")
        self.rect(239,323,243,414,"#184759",5,7)
        self.rect(251,340,219,386,"#285166")
        for x in (261,367):
            self.rect(x,358,94,341,"#7bc5cc",4,3)
            self.rect(x,546,94,23,"#267b7a")
        self.rect(-10,296,752,53,"#325960",6)
        self.rect(3,199,714,129,"#0b5557",13,9)
        self.rect(12,207,696,111,"#188070",9)
        self.rect(17,213,684,6,"#93ddaf")
        self.rect(17,305,684,6,"#69c9a6")
        self.rect(87,226,28,69,"#f4ffd5",4)
        self.rect(65,247,72,28,"#f4ffd5",4)
        self.c.text((406,260),"FARMÁCIA",62,"#fffadb",2)
        for x in (86,324,639):
            self.rect(x-26,334,52,7,"#fff7c6",4)
            self.glow(x,346,95,"#e8ffb2",85)
        self.plant(43,679,1.25)
        self.plant(681,682,1.12)
        self.glow(101,258,113,"#5ceaa7",57)

    def avenue(self):
        self.paint(palette10(self.w,self.h,[(0,"#2474ac"),(281,"#71cee1"),(599,"#fff0c3"),(1280,"#845062")]))
        for x,y in [(155,198),(415,248),(328,396)]:
            for j in range(7):
                self.dot(x+j*26,y-15*math.sin(j),self.r.randint(23,42),"#fff5d8")
        for x in range(0,720,55):
            y=self.r.randint(372,534)
            self.rect(x,y,60,689-y,"#77a0b2",3,5)
            for b in range(y+12,632,27):
                for a in range(x+6,x+55,18): self.rect(a,b,10,17,"#aadddc")
        self.rect(0,612,720,668,"#665d70")
        for s in (-1,1):
            def pt(d,h):
                return (360+s*d,590+(h-590)*d/380)
            def wall(a,b,top,bottom,col,edge=None):
                self.c.poly([pt(a,top),pt(b,top),pt(b,bottom),pt(a,bottom)],col,edge,2)
            self.c.poly([pt(60,782),pt(60,970),pt(380,970),pt(380,782)],"#edc8a1")
            for j,(a,b) in enumerate([(62,108),(108,165),(165,265),(265,409)]):
                top=[-264,-133,7,134][j]
                col=(["#d48269","#f5c472","#cd7061","#ffb076"] if s<0 else ["#8298a1","#8fbca4","#6bb6a5","#54999e"])[j]
                wall(a,b,top,784,col,"#47344a")
                wall(a,b,top-20,top+22,"#45344e")
                wall(a,b,top+22,top+34,"#ffdc91")
                for m in range(2):
                    left=a+(b-a)*(.1+.46*m)
                    right=left+(b-a)*.33
                    for y in range(top+69,466,155):
                        wall(left,right,y,y+123,"#33445e")
                        wall(left+3,right-3,y+10,y+102,"#8ed4d6")
                        wall(left,right,y+59,y+68,"#44647a")
                        wall(left-2,right+2,y+114,y+128,"#fff1c1")
                wall(a+6,b-6,554,780,"#394057")
                wall(a+9,b-10,572,745,"#528494")
                for m in range(7):
                    wall(a+m*(b-a)/7,a+(m+1)*(b-a)/7,494,567,"#fff1c7" if m%2 else "#da4c43")
                for d in (a,b): self.c.line([pt(d,786),pt(d,970)],"#a3726a",3)
            self.c.line([pt(51,965),pt(390,965)],"#fff0c6",6)
            for x,y,k in [(202,676,.43),(316,766,1)]:
                x=360+s*x
                self.rect(x-9*k,y-360*k,18*k,360*k,"#553646",5,5)
                for i in range(49):
                    a=self.r.uniform(0,math.tau)
                    length=self.r.uniform(8,102)*k
                    px=x+math.sin(a)*length
                    py=y-351*k+math.cos(a)*length*.94
                    color=self.r.choice(["#17635d","#337a58","#519957"] if py>y-352*k else ["#66ab4b","#b1cb54","#7bb548"])
                    self.dot(px,py,k*self.r.randint(23,46),color)
        for j in range(5):
            y=648+j*j*22
            self.rect(355-j*4,y,10+8*j,9+j*9,"#fff2c8")
        self.glow(404,351,304,"#ffdf88",85)

    def finish(self):
        self.img.paste((23,14,43),mask=vignette(self.w,self.h))
        return self.img


def light_stage(img,place):
    """Luz ambiental calculada uma vez por cenário, antes das figuras."""
    w,h=img.size
    cold=place in ("space","cave","neon","snow","roof","ruins")
    warm=place in ("room","sunset","desert","library","class","forest","ocean")
    hue=(135,198,255) if cold else (255,212,136) if warm else (198,224,255)
    light=Image.new("L",(144,256))
    d=ImageDraw.Draw(light)
    origin=113 if cold else 37
    for i in range(4):
        x=origin+16*i
        slant=-82 if cold else 69
        d.polygon([(x-9,22),(x,22),(x+slant+15,187),(x+slant-12,187)],fill=29-4*i)
    light=light.filter(ImageFilter.GaussianBlur(4))
    result=ImageEnhance.Color(img).enhance(1.08)
    result=ImageEnhance.Contrast(result).enhance(1.06)
    result.paste(hue,mask=light.resize((w,h),Image.Resampling.BILINEAR))
    return result

@functools.lru_cache(maxsize=3)
def stage9(place,w,h,cubes):
    scene=Set10(w,h,cubes,301)
    if place in EXTRA9:
        {"drug":scene.pharmacy,"room":scene.bedroom,
         "avenue":scene.avenue,"sunset":scene.terrace}[place]()
        return light_stage(scene.finish(),place)
    base=set8(place,w,h).copy()
    scene.paint(base)
    if place in ("library","class","hall"):
        scene.glow(559,338,428,"#ffd695",63)
    elif place in ("cave","space","neon","roof","ruins"):
        scene.glow(450,474,421,"#6595fc",49)
    else:
        scene.glow(206,351,357,"#ffdd98",58)
    if cubes:
        # Preserva as bordas dos cenários em alta resolução.
        for j in range(7):
            x=scene.r.choice([32,685])+scene.r.randint(-21,19)
            y=scene.r.randint(280,798)
            scene.rect(x,y,12,12,"#efc27b",0,5)
    return light_stage(scene.img,place)


def atmosphere10(c,place,t,cubes):
    """Movimento ambiental determinístico. Não depende do FPS."""
    if place in ("avenue","forest","mountain","sky"):
        for j in range(13):
            y=(j*127+66*t)%1050
            x=(j*171+t*54+49*math.sin(j+t*2))%775-26
            dx=3+5*math.cos(j+t*3)
            col=["#d3d564","#87b44d","#fab148"][j%3]
            if cubes: c.rect((x,y,x+9,y+7),col)
            else: c.poly([(x-dx,y-5),(x+6,y),(x+dx,y+6),(x-5,y)],col)
    elif place in ("room","library","sunset","roof","snow","cave","space","neon","ruins","desert","ocean"):
        for j in range(32):
            x=(j*551+12*math.sin(j+t))%720
            y=(j*103+(61 if place=="snow" else -11)*t)%873
            radius=1.3+1.2*math.sin(t*2+j*7)
            col="#edfaff" if place in ("snow","space","cave") else "#ffecaa"
            if cubes: c.rect((x,y,x+radius*2,y+radius*2),col)
            else: c.ellipse((x-radius,y-radius,x+radius,y+radius),col)


def titles9(c,settings,text,u,progress):
    if settings.stars:
        for j in range(5):
            x=448+42*j
            pts=[]
            for l in range(10):
                a=l*math.pi/5-math.pi/2
                r=18 if l%2==0 else 9
                pts.append((x+r*math.cos(a),85+r*math.sin(a)))
            c.poly(pts,"#ffdc58" if j<math.ceil(progress*5) else "#685c80",INK,2)
    if settings.words and settings.subtitles:
        parts=text.upper().split()
        if not parts: return
        n=clamp((u-.04)/.86)*len(parts)
        j=min(len(parts)-1,int(n))
        size=round(49+6*math.sin((n-j)*math.pi))
        lines,size=fit_lines(c,parts[j],size,596,2,19)
        for i,word in enumerate(lines):
            c.text((355,155+i*size),word,size,"#ffdc49" if j%2 else "#fff6e1",5)



def blue_trail9(c,t,u,cubes):
    for i in range(12):
        f=(u*.85+i/12)%1
        x=-22+f*765
        y=315+54*math.sin(f*6.28+t*1.8)
        r=4+4*(1+math.sin(4*t+i))
        for scale,col in [(1.24,"#1851a8"),(1,"#16c5fc"),(.52,"#eaffff")]:
            d=r*scale
            box=(x-d,y-d,x+d,y+d)
            if cubes: c.rect(box,col)
            else: c.ellipse(box,col)


def frame8(settings,row,cast,t,u,mouth,number,prop,aa=False,progress=0,beat_id=0,line_progress=None):
    line_progress=u if line_progress is None else line_progress
    place,speaker,text=row
    names=list(cast)
    focus=names.index(speaker) if speaker else -1
    w,h=settings.width,settings.height
    if aa: w,h=w*3//2,h*3//2
    base=stage9(place,w,h,settings.cubes)
    scale=1.04+.045*smooth(u)
    dw=(1-1/scale)*w
    dx=dw*(.5+.39*math.sin(t*.64))
    img=base.transform((w,h),Image.Transform.EXTENT,(dx,dw*.72,w-dw+dx,h-dw*1.058),Image.Resampling.BILINEAR)
    c=Canvas(img)
    atmosphere10(c,place,t,settings.cubes)
    if "luzes azuis" in normalize_text(text):
        blue_trail9(c,t,u,settings.cubes)
    if focus<0:
        n=len(names)
        back=0 if n<=3 else n-3 if n>=5 else 2
        group=[]
        for start,count in [(0,back),(back,n-back)]:
            if not count: continue
            far=start==0 and back>0
            for j in range(count):
                a=(j+.5)*720/count
                group.append((start+j,a,409 if far else 666 if back else 548,
                              .68 if far else min(.85 if back else 1.16,2.54/count)))
    else:
        other=[i for i in range(len(names)) if i!=focus]
        group=[]
        for j,i in enumerate((other[number%len(other):]+other[:number%len(other)])[:2] if other else []):
            side=1 if len(other)==1 and (place=="room" or number%2==0) else j
            group.append((i,106+508*side,650,.688))
        direction=1 if number%2 else -1
        group.append((focus,360+direction*(18-32*smooth(u)),570,1.19+.064*smooth(u)))
    action=normalize_text(text)
    first=next((j for j,terms in enumerate((("caminhou","correu","atravessou","andou"),("saltou","pulou","salto"),("aproximou","olhou"),("abaixou","escondeu"),("brilhou","invocou"),("dancou","girou")),1) if any(v in action for v in terms)),0)
    beat_id+=first
    floor=list(group)
    group=cine.pose(group,beat_id,u)
    if settings.wide:
        img=ImageOps.fit(img,(h,w),centering=(.5,.5))
        c=Canvas(img)
        group=[(i,x,y*.36+7,k*.39) for i,x,y,k in group]
    shadows=ImageDraw.Draw(img,"RGBA")
    for _,x,y,k in floor:
        if settings.wide:y,k=y*.36+7,k*.39
        base=y+k*317
        for j in range(6):
            rx=k*(138-13*j)
            ry=k*(29-3*j)
            shadows.ellipse(tuple(round(q*c.s) for q in (x-rx,base-ry,x+rx,base+ry)),fill=(21,12,48,15))
    for i,x,y,k in group:
        on=i==focus
        gaze=(1 if number%2 else -1)*.68 if on else (360-x)/295
        draw_actor=cube_actor if settings.cubes else character8
        draw_actor(c,cast[names[i]],x,y,k,t,gaze,on,mouth if on else 0,i,any(ch in text for ch in "?!"),beat_id)
    if prop:
        x=360+58*math.sin(t*1.65)
        y=55+8*math.cos(t*2.6) if settings.wide else 222+28*math.cos(t*2.6)
        if prop=="Estrela":
            pts=[]
            for j in range(10):
                angle=j*math.pi/5-math.pi/2+.23*math.sin(t*3)
                r=48 if j%2==0 else 24
                pts.append((x+r*math.cos(angle),y+r*math.sin(angle)))
            c.poly(pts,"#ffd04b","#fff1ab",5)
            for j in range(16):
                a=j*2.4+t*.6
                r=62+(j*13+t*28)%108
                b=x+r*math.cos(a)
                d=y+r*.61*math.sin(a)
                c.line([(b-3,d),(b+3,d)],"#ffe8a2",2)
                c.line([(b,d-4),(b,d+4)],"#ffe8a2",2)
        else:
            draw_crystal(c,x,y,48,t,(97,233,255))
        img=gradient_glow(img,x,y,152,(255,190,63) if prop=="Estrela" else (85,190,255),125)
    if settings.wide:
        if aa:img=img.resize(settings.output,Image.Resampling.LANCZOS)
        if settings.environments:img=rt.ambience(img,*settings.environments[number],t)
        if settings.words and settings.subtitles and text.split():
            words=text.upper().split()
            cine.letter(img,words[min(int(line_progress*len(words)),len(words)-1)],img.width*.5,img.height*.086,img.width*.55,img.height*.054,"#ffdc49",stroke=3)
        if settings.stars:
            cine.letter(img,"★"*math.ceil(progress*5),img.width*.88,img.height*.08,img.width*.19,img.height*.043,"#ffdc49",stroke=2)
        return cine.lower(img,((speaker+" — " if speaker else "")+text) if settings.subtitles else "")
    if aa: img=img.resize((settings.width,settings.height),Image.Resampling.LANCZOS)
    c=Canvas(img)
    if settings.environments:
        img=rt.ambience(img,*settings.environments[number],t)
        c=Canvas(img)
    titles9(c,settings,text,line_progress,progress)
    if settings.subtitles:
        lines,size=fit_lines(c,text,39,572,3,23)
        top=1035-len(lines)*size*.62
        c.rect((36,top,674,1071+len(lines)*size*.62),"#191830","#514768",2,28)
        if speaker:
            f=min(30,round(470/max(1,len(speaker))))
            name_width=c.d.textlength(speaker,font=font(round(f*c.s)))/c.s
            c.rect((65,top-38,117+name_width,top+16),cast[speaker]["shirt"],INK,3,18)
            c.text((91+name_width/2,top-11),speaker,f,"#fffbee",2)
        for j,line in enumerate(lines):
            c.text((355,1055+(j-(len(lines)-1)/2)*size*1.15),line,size,"#fff6d8")
    return img


def tracks8(rows,cast,folder,settings,auto,recordings):
    voices8(rows,cast,folder,auto,recordings)
    hz=22050
    fps=settings.fps
    sizes=[]
    for i in range(len(rows)):
        src=folder/f"{i}.wav"
        if src.exists():
            with wave.open(str(src)) as wav: sizes.append(wav.getnframes())
        else:sizes.append(0)
    cuts=rt.schedule(sizes,rows,settings.duration,fps,hz)
    face=[]
    subtitles=[]
    audio=array.array("h")
    for i,(_,name,text) in enumerate(rows):
        src=folder/f"{i}.wav"
        data=array.array("h")
        if src.exists():
            with wave.open(str(src)) as wav:
                if wav.getframerate()!=hz or wav.getnchannels()!=1: raise ValueError("Formato de voz incompatível.")
                data.frombytes(wav.readframes(wav.getnframes()))
            if not data or len(data)>30*hz: raise ValueError(f"Use de 0,1 a 30 segundos de áudio no trecho {i+1}.")
        start,end=cuts[i:i+2]
        caption=(name+" — " if name else "")+text
        subtitles.append(f"{i+1}\n{srt_time(start/fps)} --> {srt_time(end/fps)}\n{caption}\n")
        delay=int(.1*hz)
        audio.extend(array.array('h',[0])*delay)
        audio.extend(data)
        audio.extend(array.array('h',[0])*(round(end*hz/fps)-len(audio)))
        peak=max(1,max(map(abs,data),default=1))
        for j in range(start,end):
            part=audio[round(j*hz/fps):round((j+1)*hz/fps):4]
            if data:
                level=sum(map(abs,part))/(len(part)*peak)
                face.append(min(1,(level*9)**.6))
            else: face.append(.8*abs(math.sin(j*13/fps)))
    if settings.music:
        # Pequeno motivo original de quatro compassos.
        beat=round(hz*.52)
        notes=(392,493.88,587.33,739.99,659.26,587.33,493.88,329.63,
               293.66,440,587.33,659.26,493.88,392,329.63,293.66)
        tones=[]
        for f in notes:
            tones.append(array.array("h",(int(1180*math.sin(TAU*f*i/hz)*math.exp(-5*i/hz)*min(1,i/180,(beat-i)/500)) for i in range(beat))))
        for j in range(len(audio)):
            value=tones[(j//beat)%len(tones)][j%beat]
            audio[j]=int(clamp(audio[j]*.92+value*min(1,(len(audio)-j)/hz),-32766,32766))
    with wave.open(str(folder/"mix.wav"),"wb") as out:
        out.setparams((1,2,hz,0,"NONE","NONE"))
        out.writeframes(audio.tobytes())
    return cuts,face,"\n".join(subtitles)


def movie8(target,rows,cast,settings,auto=True,recordings=None,prop=None,progress=None,renderer=None):
    with tempfile.TemporaryDirectory() as tmp,tempfile.TemporaryFile() as log:
        folder=Path(tmp)
        cuts,face,srt=tracks8(rows,cast,folder,settings,auto,recordings)
        args=ffmpeg_args(target,settings,folder/"mix.wav")

        with subprocess.Popen(args,stdin=subprocess.PIPE,stderr=log) as proc:
            try:
                part=-1
                previous=None
                for i,level in enumerate(face):
                    n=bisect.bisect_right(cuts,i)-1
                    u=(i-cuts[n])/(cuts[n+1]-cuts[n])
                    line_progress=u
                    k,u,_=cine.beat(u,(cuts[n+1]-cuts[n])/settings.fps)
                    if previous!=(n,k):
                        part+=1
                        previous=n,k
                    image=renderer(n,i/settings.fps,u,level,k,part) if renderer else frame8(settings,rows[n],cast,i/settings.fps,u,level,n,prop,settings.antialias,(i+1)/len(face),k,line_progress)
                    if image.size!=settings.output or image.mode!="RGB":raise ValueError("Quadro incompatível com a saída")
                    proc.stdin.write(image.tobytes())
                    if progress and i%10==0: progress(i/len(face))
                proc.stdin.close()
                if proc.wait(): raise BrokenPipeError
            except BrokenPipeError:
                proc.wait()
                log.seek(0)
                raise RuntimeError(log.read().decode(errors="replace")[-800:])
            finally:
                if proc.poll() is None: proc.kill()
        if progress: progress(1.)
        return srt


def studio8(st,story,style):
    with st.expander("Cenários disponíveis"):
        st.write(" · ".join(STAGES.values()))
        st.caption("Indique o cenário entre colchetes ou ajuste o local de cada trecho abaixo.")
    try: rows,names=script8(story)
    except ValueError as err:
        st.warning(str(err))
        return
    if not names:
        st.caption("Seu texto será narrado. Escolha quantas pessoas aparecem na cena.")
        names=[item[0] for item in CAST8[:st.slider("Pessoas em cena",1,6,4)]]
    cast=cast8(names)
    st.subheader("Elenco")
    st.caption(f"{len(rows)} trechos · {len(cast)} personagens. Nos diálogos aparecem até dois ouvintes ao lado de quem fala.")
    for name,person in cast.items():
        prefix=f"cast8_{name}_"
        with st.expander("Personalizar "+name):
            for col,(k,title) in zip(st.columns(3),[("skin","Pele"),("hair","Cabelo"),("shirt","Roupa")]):
                person[k]=col.color_picker(title,person[k],key=prefix+k)
            person["style"]=st.selectbox("Penteado",range(4),index=person["style"],
                format_func=lambda n:["Dois coques","Cachos","Comprido","Espetado"][n],key=prefix+"style")
            person["gear"]=st.multiselect("Acessórios",GEAR,person["gear"],key=prefix+"gear")
            person["voice"]=st.selectbox("Voz sintética",range(1,7),index=person["voice"]-1,key=prefix+"voice")
    st.subheader("Direção de cena")
    auto=st.checkbox("Vozes automáticas em português",True)
    music=st.checkbox("Trilha instrumental",True)
    captions=st.checkbox("Mostrar legendas e nomes",True)
    stars=st.checkbox("Marcar o avanço da história com estrelas",True)
    words=st.checkbox("Destacar palavras no alto da tela",True,help="O tempo é estimado pela duração de cada trecho.")
    prop=st.selectbox("Objeto animado em todos os planos",["Nenhum","Estrela","Cristal"],
        index=1 if "estrela" in story.lower() else 2 if "cristal" in story.lower() else 0)
    recordings={}
    environments=[]
    with st.expander("Editar cenários, clima e gravações"):

        st.caption("Cada gravação substitui a voz automática do trecho. Use MP3 ou WAV de até 30 segundos.")
        for i,(place,who,line) in enumerate(rows):
            key=hashlib.sha256(repr((i,who,line,place)).encode()).hexdigest()
            st.write(f"{i+1} · {who or 'Narração'} — {line}")
            location=st.selectbox("Local",list(STAGES),index=list(STAGES).index(place),
                                  format_func=STAGES.get,key="loc"+key)
            rows[i]=(location,who,line)
            environments.append(rt.scene_controls(st,i,"desenho"))
            rec=st.file_uploader("Gravação opcional",type=["wav","mp3"],key="rec"+key)
            if rec: recordings[i]=rec.getvalue()
    idx=st.selectbox("Prévia do trecho",range(len(rows)),
                     format_func=lambda i:f"{i+1} · {rows[i][1] or 'Narração'} — {rows[i][2][:45]}")
    obj=None if prop=="Nenhum" else prop
    for col,look in zip(st.columns(2),STYLE9):
        cfg=Settings(wide=st.session_state.get("format14","").startswith("YouTube"),quality="540",environments=tuple(environments),cubes=look=="Blocos",stars=stars,words=words,subtitles=captions)
        preview=frame8(cfg,rows[idx],cast,1.4,.5,.59,idx,obj,True,(idx+.5)/len(rows))
        col.image(preview,caption=look+(" · selecionado" if look==style else ""),width="stretch")
    quality=st.selectbox("Qualidade",list(PROFILES),index=1,
        format_func=lambda q:f"{q}p · {PROFILES[q][2]} fps")
    aa=st.checkbox("Suavizar contornos com renderização ampliada",True,help="Desative para exportar mais rápido.")
    config=Settings(wide=st.session_state.get("format14","").startswith("YouTube"),quality=quality,duration=st.session_state["length13"],environments=tuple(environments),antialias=aa,subtitles=captions,music=music,cubes=style=="Blocos",stars=stars,words=words)
    digest=hashlib.sha256(repr((rows,cast,obj,auto,config)).encode())
    for i,data in recordings.items():
        digest.update(bytes([i]))
        digest.update(hashlib.sha256(data).digest())
    signature=digest.hexdigest()
    if st.button("Gerar minha história",type="primary"):
        bar=st.progress(0.)
        try:
            with tempfile.TemporaryDirectory() as folder:
                file=Path(folder)/"historia.mp4"
                srt=movie8(file,rows,cast,config,auto,recordings,obj,bar.progress)
                st.session_state["film8"]=(signature,file.read_bytes(),srt)
        except (RuntimeError,OSError,ValueError,subprocess.TimeoutExpired,wave.Error) as err:
            st.error(str(err))
    saved,data,srt=st.session_state.get("film8",(None,None,None))
    if signature==saved:
        st.video(data)
        st.download_button("Baixar vídeo",data,"historia.mp4","video/mp4")
        st.download_button("Baixar legendas",srt,"historia.srt","text/plain")


STORY12="""Ao amanhecer, a praça ficou em silêncio.
Lia: A luz voltou!
Orion: O cristal escolheu você.
Kael: Mas eu não tenho poderes.
Kael tocou o cristal.
A multidão recuou, espantada.
Uma energia antiga despertou.
Kael: Agora eu entendo."""
MODELS12=["Fantasia 3D","Arredondado","Blocos","Suspense escolar","Aventura"]
EXAMPLES12=[STORY12,EXAMPLE8,SAMPLE9,"\n".join(line for _,line in POV),"Kael chegou à cidadela flutuante. Um rugido ecoou no vale. Ele seguiu a luz até o portal. Uma sombra bloqueou a passagem. Kael ergueu seu escudo. O portal se abriu."]
HELP12=[
    "Três cenários, magia e personagens em 3D. Até três personagens com falas e um narrador.",
    "Desenho com contornos suaves. Até seis personagens e 18 cenários.",
    "Desenho em blocos com acessórios. Até seis personagens e 18 cenários.",
    "Seis cenas em primeira pessoa, com duas escolhas no final. Use uma linha para cada cena.",
    "Uma aventura com seis ou oito cenas. Escolha o protagonista, o figurino e o clima."
]


def parse12(story):
    """Preserva a ordem dos diálogos e mantém o nome fora da locução."""
    segments=[]
    names=[]
    for raw in story.splitlines():
        line=re.sub(r"^\[[^\]]+\]\s*","",raw.strip())
        if not line: continue
        speaker=""
        m=re.match(r"^([\w À-ÿ.'-]{1,24}):\s*(.+)$",line)
        if m:
            name,line=m.groups()
            if normalize_text(name.strip()) not in {"narracao","narradora","narrador"}:
                speaker=next((n for n in names if n.casefold()==name.strip().casefold()),name.strip())
                if speaker not in names: names.append(speaker)
        for sentence in re.split(r"(?<=[.!?])\s+",line):
            segments.extend((speaker,s) for s in textwrap.wrap(sentence,48))
    if not segments: raise ValueError("Inclua pelo menos uma frase.")
    if len(segments)>100: raise ValueError("Divida o texto em episódios de até 100 trechos para o modelo 3D.")
    if len(names)>3: raise ValueError("Use até três personagens com falas no 3D ou selecione Arredondado ou Blocos para usar até seis.")
    return segments,names


def suggest12(segments,roles):
    result=[]
    for i,(who,line) in enumerate(segments):
        text=normalize_text(line)
        if who:
            shot=roles[who]
            if shot==1 and i==len(segments)-1: shot=5
        elif any(w in text for w in ("saltou","pulou","salto","pular")):shot=10
        elif any(w in text for w in ("andou","caminhou","atravessou","avancou","correu")):shot=9
        elif any(w in text for w in ("invocou","conjurou","gemas")):shot=11
        elif any(w in text for w in ("multida","pessoas","plateia","todos","publico")): shot=8
        elif "toc" in text or "mao" in text: shot=2
        elif any(w in text for w in ("energia","despert","poder","transform","raio")): shot=4
        elif "cristal" in text or "rach" in text: shot=3
        elif i==0: shot=0
        elif i==len(segments)-1: shot=5
        else: shot=[0,1,8,3,4][i%5]
        result.append(shot)
    return result


def movie11(target,plans,lines,settings,shirt,scarf,auto=True,progress=None,speakers=None,voices=None):
    from fantasia import Film,finish
    if not plans or len(plans)!=len(lines): raise ValueError("Cada trecho precisa de um plano.")
    speakers=speakers or [""]*len(lines)
    if len(speakers)!=len(lines):raise ValueError("Confira a quantidade de falas.")
    rows=[("sky",who,line) for who,line in zip(speakers,lines)]
    cast={n:{"voice":(voices or {}).get(n,2)} for n in speakers if n}
    film=Film(*settings.output,quality=settings.antialias)
    try:
        def render(n,t,u,level,k,part):
            shot=cine.shot_for(plans[n],n,k)
            image=film.render(shot,t,u,level if shot in (1,5,6,7) else 0,shirt,scarf,settings.themes[n] if settings.themes else 0)
            if settings.environments: image=rt.ambience(image,*settings.environments[n],t)
            return finish(image,lines[n] if settings.subtitles else "",u,shot)
        return movie8(target,rows,cast,settings,auto=auto,progress=progress,renderer=render)
    finally:
        film.close()


def studio11(st,story):
    st.caption("Abra Editar cenários, câmeras e clima para personalizar cada trecho.")
    if re.search(r"(?m)^\s*\[",story): st.caption("Os marcadores de cenário entre colchetes são ignorados na praça 3D.")
    st.caption("O texto define a narração e as falas no mundo 3D. Você pode mudar as sugestões de câmera e escolher entre nove ações predefinidas.")
    try:
        from fantasia import Film,finish,SHOTS,LINES
        import moderngl
    except ImportError as exc:
        st.warning(f"Para ativar o 3D, instale o projeto completo com fantasia.py e requirements.txt. {exc}")
        return
    try: segments,names=parse12(story)
    except ValueError as exc:
        st.warning(str(exc))
        return
    speakers,lines=zip(*segments)
    roles,voices={},{}
    used=set()
    for name in names:
        key=normalize_text(name)
        preference={"lia":6,"orion":7,"kael":1}.get(key,1)
        suggested=next((v for v in (preference,1,6,7) if v not in used),1)
        used.add(suggested)
        a,b=st.columns(2)
        roles[name]=a.selectbox(f"Personagem de {name}",[1,6,7],index=[1,6,7].index(suggested),
            format_func={1:"Protagonista",6:"Inventora",7:"Guardião"}.get,key=f"role12_{name}")
        voices[name]=b.selectbox(f"Voz de {name}",range(1,7),index={1:2,6:1,7:4}[roles[name]]-1,
                                 key=f"voice12_{name}")
    if len(set(roles.values()))!=len(names):
        st.warning("Escolha personagens diferentes para cada nome do roteiro.")
        return
    left,right=st.columns(2)
    shirt=left.color_picker("Roupa do protagonista","#18377e")[1:]
    scarf=right.color_picker("Cachecol","#c91632")[1:]
    plans=[]
    suggestions=suggest12(segments,roles)
    themes=[]
    environments=[]
    with st.expander("Editar cenários, câmeras e clima",expanded=len(lines)<=2):
        st.caption("Um plano de reação pode mostrar outro personagem enquanto a fala continua em áudio.")
        for i,((who,line),suggestion) in enumerate(zip(segments,suggestions)):
            st.markdown(f"**Cena {i+1:02d}**")
            themes.append(st.selectbox("Cenário",range(len(rt.TOWNS)),format_func=rt.TOWNS.__getitem__,key=f"town13_{i}"))
            environments.append(rt.scene_controls(st,i,"3d"))
            key=hashlib.sha256(repr((i,who,line,suggestion)).encode()).hexdigest()
            plans.append(st.selectbox(f"{i+1} · {who or 'Narração'} — {line}",list(range(len(SHOTS))),
                index=suggestion,format_func=SHOTS.__getitem__,key="shot12_"+key))
    auto=st.checkbox("Narração em português",True)
    music=st.checkbox("Trilha instrumental",True)
    captions=st.checkbox("Legendas em destaque",True)
    quality=st.selectbox("Resolução do vídeo",list(PROFILES),index=1,format_func=lambda k:k+"p")
    smooth_edges=st.checkbox("Suavizar bordas e refinar sombras",True,help="Usa mais memória e tempo. Desmarque se o servidor estiver lento.")
    cfg=Settings(wide=st.session_state.get("format14","").startswith("YouTube"),antialias=smooth_edges,quality=quality,duration=st.session_state["length13"],themes=tuple(themes),environments=tuple(environments),music=music,subtitles=captions)
    idx=st.selectbox("Prévia",range(len(lines)),format_func=lambda i:f"{i+1} · {SHOTS[plans[i]]}")
    signature=hashlib.sha256(repr((plans,segments,voices,shirt,scarf,auto,cfg)).encode()).hexdigest()
    try:
        if st.button("Ver plano 3D"):
            film=Film(960,540,smooth_edges) if cfg.wide else Film(540,960,smooth_edges)
            try:
                image=film.render(plans[idx],1.1,.55,0,shirt,scarf,themes[idx])
                image=rt.ambience(image,*environments[idx],1.1)
                st.image(finish(image,lines[idx] if captions else "",.55,plans[idx]),width="stretch" if cfg.wide else 310)
            finally: film.close()
        if st.button("Gerar fantasia 3D",type="primary"):
            bar=st.progress(0.)
            with tempfile.TemporaryDirectory() as folder:
                file=Path(folder)/"fantasia.mp4"
                srt=movie11(file,plans,lines,cfg,shirt,scarf,auto,bar.progress,speakers,voices)
                st.session_state["video11"]=(signature,file.read_bytes(),srt)
    except ValueError as exc:
        st.warning(str(exc))
    except Exception as exc:
        st.error(f"Falha na renderização. Confira as dependências do projeto e o suporte a OpenGL 3.3 com EGL no Linux. Detalhe — {exc}")
    sig,data,srt=st.session_state.get("video11",(None,None,None))
    if sig==signature:
        st.video(data)
        st.download_button("Baixar filme",data,"fantasia.mp4","video/mp4")
        st.download_button("Baixar legendas",srt,"fantasia.srt","text/plain")


def interface6():
    import streamlit as st

    st.set_page_config(
        page_title="Minepet AI Studio 15.0",
        page_icon="🎬",
        layout="centered",
    )
    if not rt.home(st):return
    mode,duration,story=rt.editor(st,MODELS12,EXAMPLES12,HELP12)
    if mode=="documentary": return cine.facts_ui(st,rt,Settings,movie8,PROFILES)
    if not story.strip(): return
    if mode=="Fantasia 3D": return studio11(st,story)
    if mode in STYLE9: return studio8(st,story,mode)
    if mode=="Suspense escolar": return school_ui(st,story)
    if len(story)>4000:
        st.warning("Use até 4.000 caracteres no modelo Aventura.")
        return
    idea=story
    title = st.text_input("Título do filme", value="Uma nova aventura", max_chars=80)
    hero = st.text_input("Protagonista", value="Kael", max_chars=40)
    costume = pick(st, "Visual do protagonista", COSTUME_LABELS, "explorer", "costume")
    count = st.radio("Quantidade de cenas", [6, 8], horizontal=True)
    mood = pick(st, "Gênero visual", {"auto": "Automático", **MOOD_LABELS}, "auto", "overall_mood")
    if st.button("✨ Montar roteiro", type="primary", width="stretch"):
        if not idea.strip():
            st.warning("Digite uma ideia ou roteiro primeiro.")
        else:
            st.session_state["minepet6_project"] = plan_project(idea, hero, title, costume, count, mood)
            st.session_state["minepet6_revision"] = st.session_state.get("minepet6_revision", 0)+1
            st.session_state.pop("minepet6_video", None)
    if "minepet6_project" not in st.session_state:
        st.info("Monte o roteiro para editar as cenas e gerar o vídeo.")
        st.caption("Motor procedural local: não depende de serviços de IA externos.")
        return
    old = st.session_state["minepet6_project"]
    if old.idea!=idea.strip():
        st.info("O texto mudou. Use Montar roteiro para atualizar as cenas.")
        return
    revision = st.session_state["minepet6_revision"]
    st.markdown("### Personalize as cenas")
    st.caption("Altere cenário, ação, câmera, efeitos, falas e ritmo de cada cena.")
    edited = tuple(edit_scene(st, scene, index, revision, old.hero)
                   for index, scene in enumerate(old.scenes))
    project = Project(old.title, old.hero, old.costume, old.idea, edited, old.seed)
    st.markdown("### Qualidade e exportação")
    labels = {
        "720": "HD • 720 × 1280 • 30 FPS",
        "1080": "Full HD • 1080 × 1920 • 30 FPS",
        "540": "Leve • 540 × 960 • 24 FPS",
    }
    quality = pick(st, "Qualidade do vídeo", labels, "720", "quality6")

    with st.expander("Configurações de imagem e som", expanded=False):
        subtitles = st.checkbox("Legendas narrativas", True)
        dialogue = st.checkbox("Diálogos na tela", True)
        effects = st.checkbox("Efeitos cinematográficos", True)
        music = st.checkbox("Trilha sonora original", True)
        sfx = st.checkbox("Efeitos sonoros", True)
        antialias = st.checkbox("Suavizar contornos (mais lento)", True)
        grain = st.checkbox("Textura cinematográfica discreta", True)
        transition = pick(st, "Transição", {"dissolve":"Suave", "cut":"Corte direto", "flash":"Flash de energia"}, "dissolve", "transition6")
        volume = st.slider("Volume da trilha", 0.0, 1.0, .8, .05)
    settings = Settings(quality, duration, subtitles, dialogue, effects,
                        music, sfx, antialias, grain, transition, volume, wide=st.session_state.get("format14","").startswith("YouTube"))
    adventure_signature=hashlib.sha256(repr((project,settings)).encode()).hexdigest()
    if quality=="1080" or duration>=30:
        st.caption("Full HD e filmes longos podem demorar; em hospedagem gratuita, comece pelo modo de 540p por 15 segundos.")
    scene_num = st.selectbox("Prévia da cena", list(range(len(project.scenes))),
                             format_func=lambda n: f"Cena {n+1}")
    if st.button("🖼️ Visualizar cena", width="stretch"):
        st.image(thumbnail(project, settings, scene_num), width="stretch" if settings.wide else 310)
    col1, col2 = st.columns(2)
    with col1:
        st.download_button("Exportar roteiro JSON", project_to_json(project, settings),
                           "roteiro_minepet6.json", "application/json", width="stretch")
    with col2:
        st.download_button("Exportar legendas SRT", export_srt(project, settings),
                           "legendas_minepet6.srt", "text/plain", width="stretch")
    if st.button("🚀 Gerar vídeo MP4", type="primary", width="stretch"):
        st.session_state.pop("minepet6_video", None)
        progress = st.progress(0.0)
        status = st.empty()
        try:
            with tempfile.TemporaryDirectory() as folder:
                output = Path(folder)/"minepet6.mp4"
                def notify(percent, scene_index, message):
                    progress.progress(float(clamp(percent)))
                    if scene_index:
                        status.write(f"{message}: {scene_index}/{len(project.scenes)} · {percent:.0%}")
                    else:
                        status.write(message)
                render_project(output, project, settings, notify)
                st.session_state["minepet6_video"] = output.read_bytes()
                st.session_state["rendered13"]=adventure_signature
                st.session_state["minepet6_filename"] = f"minepet6_{quality}p.mp4"
            status.empty()
            st.success("Vídeo concluído!")
        except Exception as error:
            status.empty()
            st.error(f"Não foi possível gerar o vídeo: {error}")
            st.info("Tente duração menor, qualidade Leve ou desative a suavização de contornos.")
    if "minepet6_video" in st.session_state and st.session_state.get("rendered13")==adventure_signature:
        st.video(st.session_state["minepet6_video"])
        st.download_button("⬇️ Baixar vídeo MP4", st.session_state["minepet6_video"],
                           st.session_state["minepet6_filename"], "video/mp4", width="stretch")
    st.caption("Animação procedural original, com roteiro por regras e edição manual. Sem IA generativa de vídeo e sem narração humana.")


# ================================================================
# 09. MODO DE TESTE E RENDERIZAÇÃO SEM INTERFACE
# ================================================================

DEMO_IDEA = """Cena 1: Kael chega a uma cidadela flutuante.
Cena 2: Encontra uma guardiã que conhece um segredo.
Cena 3: Corre pela metrópole futurista em busca de uma pista.
Cena 4: Desperta uma energia extraordinária na caverna de cristais.
Cena 5: Atravessa um portal dimensional até uma estação espacial.
Cena 6: Uma explosão de luz surpreende os vigias.
Cena 7: Enfrenta o desafio no templo antigo.
Cena 8: Conquista a vitória nas montanhas."""


def verify_engine():
    project = plan_project(DEMO_IDEA, "Kael", "Além dos mundos", "explorer", 8)
    settings = Settings(quality="540", duration=12, antialias=False)
    cuts = timeline(project.scenes, settings.total)
    assert len(project.scenes) == 8
    assert len(cuts) == 9 and cuts[0]==0 and cuts[-1]==settings.total
    assert all(a<b for a, b in zip(cuts, cuts[1:]))
    for index, scene in enumerate(project.scenes):
        frame = (cuts[index]+cuts[index+1])//2
        image = render_frame(project, settings, frame, cuts, preview=True)
        assert image.size == (540, 960)
        assert image.mode == "RGB"
    assert "00:00:00,000" in export_srt(project, settings)
    assert json.loads(project_to_json(project, settings))["version"] == "15.0"
    # Exercita cada ambiente novo e cada efeito no tamanho de saída leve.
    for world in WORLD6:
        assert world_background(world, 540, 960, 19).size == (540, 960)
    for effect in EFFECT_LABELS:
        scene = Scene("sky", "reveal", "medium", effect, "", "", "")
        single = Project("Teste", "Kael", "emerald", "magia", (scene,), 42)
        assert render_frame(single, settings, 100, preview=True).size == (540, 960)
    print("Testes OK: linha do tempo, 8 cenas, 10 ambientes, todos os efeitos, roteiro e legendas.")


def cli():
    parser = argparse.ArgumentParser(description="Minepet AI Studio 15.0")
    parser.add_argument("--demo", help="Caminho do vídeo MP4")
    parser.add_argument("--self-test", action="store_true", help="Exercita funções do motor")
    parser.add_argument("--quality", choices=PROFILES, default="720")
    parser.add_argument("--duration", type=int, default=24)
    parser.add_argument("--idea", default=DEMO_IDEA)
    parser.add_argument("--title", default="Além dos mundos")
    parser.add_argument("--hero", default="Kael")
    parser.add_argument("--costume", choices=COSTUMES, default="explorer")
    parser.add_argument("--scenes", type=int, choices=(6, 8), default=8)
    parser.add_argument("--no-antialias", action="store_true")
    parser.add_argument("--silent", action="store_true")
    args = parser.parse_args()
    if args.self_test:
        verify_engine()
    if args.demo:
        project = plan_project(args.idea, args.hero, args.title, args.costume, args.scenes)
        settings = Settings(quality=args.quality, duration=args.duration,
                            antialias=not args.no_antialias, music=not args.silent, sfx=not args.silent)
        def report(percent, index, message):
            print(f"\r{message} {index}/{len(project.scenes)} · {percent:.0%}", end="", flush=True)
        render_project(args.demo, project, settings, report)
        print("\nVídeo salvo:", args.demo)


if __name__ == "__main__":
    import sys
    if "--demo" in sys.argv or "--self-test" in sys.argv:
        cli()
    else:
        interface6()
