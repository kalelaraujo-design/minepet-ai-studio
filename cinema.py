"""Montagem e ilustrações animadas do estúdio. Sem serviços remotos."""
from PIL import Image,ImageDraw,ImageFont,ImageOps
import math,random,functools,unicodedata,re,io,textwrap,hashlib
from math import sin,cos,pi
from dataclasses import replace

def beat(u,length,limit=4):
    count=max(1,math.ceil(length/limit-1e-7))
    v=min(.9999999,max(0,u))*count
    return int(v),v-int(v),count

def shot_for(plan,n,k):
    if not k:return plan
    sequences={0:[9,8,1,10,3,2],1:[6,11,8,7,9],2:[3,6,8,10,11],3:[7,2,8,10,4],
               4:[8,11,6,10,5],5:[8,10,6,11,4],6:[8,7,1,9,3],7:[1,6,3,10,8],8:[6,7,9,1,11]}
    seq=sequences.get(plan,[8,1,3,6,7])
    return seq[(k-1)%len(seq)]

def adventure(scene,moment,fps):
    k,u,count=beat(moment.u,(moment.end-moment.start)/fps)
    if count==1:return scene,moment
    moment=replace(moment,u=u,local=u*(moment.end-moment.start)/fps/count)
    if k:
        moves=[('search','stars'),('run','speed'),('jump','burst'),('reaction','lightning'),
               ('portal','portal'),('escape','speed'),('encounter','aura'),('reveal','shield')]
        action,effect=moves[(moment.index+k-1)%len(moves)]
        if action==scene.action: action,effect=moves[(moment.index+k)%len(moves)]
        scene=replace(scene,action=action,effect=effect)
    return scene,moment

def pose(group,k,u):
    if not k:return group
    out=[]
    for j,(i,x,y,z) in enumerate(group):
        shift=math.sin(pi*u)
        if k%6==1:
            x+=math.sin(2*pi*u+j)*min(60,z*60)
            y-=abs(sin(5*pi*u))*14*z
        elif k%6==2:y-=z*124*max(0,1-((u-.5)*3)**2)
        elif k%6==3:
            x+=(360-x)*.24*shift
            z*=1+.08*shift
        elif k%6==4:
            y+=z*41*shift
            x+=z*19*sin(u*6)
        elif k%6==5:
            y-=z*47*shift
            x+=z*22*sin(4*pi*u)
        else:
            x+=z*37*math.sin(3*pi*u)
            y-=z*32*abs(sin(3*pi*u))
        out.append((i,x,y,z))
    return out

@functools.lru_cache(128)
def font(size,bold=True):
    try:return ImageFont.truetype("DejaVuSans-Bold.ttf" if bold else "DejaVuSans.ttf",int(size))
    except OSError:return ImageFont.load_default(size=int(size))

def letter(img,text,cx,cy,width,sz,color,lines=2,stroke=0):
    if not text:return
    d=ImageDraw.Draw(img)
    for s in range(int(sz),5,-1):
        f=font(s)
        chunks=[]
        for word in text.split():
            if chunks and d.textlength(chunks[-1]+' '+word,font=f)<=width:
                chunks[-1]+=' '+word
            else:chunks.append(word)
        if len(chunks)<=lines and all(d.textlength(a,font=f)<=width for a in chunks):break
    for i,line in enumerate(chunks):
        d.text((cx,cy+(i-(len(chunks)-1)/2)*s*1.22),line,font=f,anchor="mm",fill=color,
               stroke_width=stroke,stroke_fill="#0d122a")

def lower(img,text):
    if not text:return img
    w,h=img.size
    d=ImageDraw.Draw(img,'RGBA')
    d.rounded_rectangle((.075*w,.766*h,.925*w,.95*h),radius=.024*h,fill=(6,13,33,217))
    letter(img,text,.5*w,.858*h,.79*w,.053*h,'#fff8dc')
    return img

def spread(im,title,text,frac,part):
    # Suspense e Aventura preservam todo o campo vertical, com painel de narrativa.
    w,h=im.height,im.width
    out=Image.new("RGB",(w,h),"#10172e")
    d=ImageDraw.Draw(out)
    for i in range(7):
        r=int(h*(.83-.073*i))
        d.ellipse((.16*w-r,h*.4-r,.16*w+r,h*.4+r),fill=(21+i*3,30+i*3,60+i*6))
    thumb=im.resize((round(h*9/16),h),Image.Resampling.LANCZOS)
    out.paste(thumb,(round(w*.08),0))
    d.rectangle((.4*w,0,.405*w,h),fill="#69e7c6")
    letter(out,title.upper(),.7*w,.235*h,.5*w,h*.044,"#85f0d7")
    letter(out,text,.7*w,.49*h,.5*w,h*.074,"white",5)
    letter(out,f"{part:02d}",.7*w,.787*h,.44*w,.046*h,"#c6bcff")
    d.rectangle((.49*w,.85*h,.91*w,.856*h),fill="#535b78")
    d.rectangle((.49*w,.85*h,(.49+.42*frac)*w,.856*h),fill="#ffb453")
    return out

def clean(text):
    return ''.join(c for c in unicodedata.normalize('NFD',text.lower()) if not unicodedata.combining(c))

TOPICS={
 "Lua e espaço":"lua lunar apollo astronauta foguete orbita eclipse espaco galaxia planeta terra sol venus marte saturno estrela",
 "Egito antigo":"egito egipcio piramide farao nilo esfinge mumia gize",
 "Mar e navegação":"navegacao caravela navio veleiro expedicao maritima colonizacao porto",
 "Oceano":"mar coral oceano oceanos baleia tubarao peixe peixes recife profundezas mergulho agua abissal",
 "Vulcão":"vulcao vulcoes erupcao magma lava pompeia vesuvio",
 "Antiguidade clássica":"roma romano romanos grecia grego imperio atenas templo greco",
 "Castelo medieval":"medieval castelo cavaleiro feudal muralha reino rei rainha fortaleza",
 "Floresta":"amazonia floresta arvore arvores planta plantas natureza selva mata fauna bioma",
 "Cidade":"cidade metropole industria predio predios avenida industrial urbanizacao",
 "Arquivo ilustrado":"mapa historia mundo data pais ano continente",
}
def topic(text,fallback="Arquivo ilustrado"):
    words=set(re.findall(r"[a-z]+",clean(text)))
    words.update([word[:-1] for word in words if word.endswith("s") and len(word)>4])
    if words.intersection({"vulcao","vulcoes","lava","magma"}):return "Vulcão"
    pairs=[(len(words.intersection(terms.split())),key) for key,terms in TOPICS.items()]
    n,key=max(pairs,key=lambda a:a[0])
    return key if n else fallback

def phrases(text):
    # Nunca cria dados históricos para preencher o tempo.
    result=[]
    for raw in text.splitlines():
        line=re.sub(r"^\s*[-•#]+\s*","",raw).strip()
        parts=re.split(r'(?<=[.!?])\s+(?=[A-ZÀ-Ú0-9])',line)
        for part in parts:
            result+=textwrap.wrap(part,width=96,break_on_hyphens=False)
    if not result or len(result)>100: raise ValueError("Use de 1 a 100 trechos. Divida textos maiores em episódios.")
    return result

@functools.lru_cache(10)
def gradient(w,h,a,b):
    line=Image.new("RGB",(1,h))
    for y in range(h):
        v=min(1,y/(h*.77))
        line.putpixel((0,y),tuple(round(x*(1-v)+z*v) for x,z in zip(a,b)))
    return line.resize((w,h),Image.Resampling.NEAREST)

def illustration(theme,w,h,t,u,part,line=""):
    """Coordenadas locais em uma janela de 1000 unidades de altura."""
    space,egypt,ships,deep,volcano,rome,castle,woods,city,archive=TOPICS
    if theme in (space,deep,archive):colors=((7,12,38),(29,70,114))
    elif theme in (volcano,city,castle):colors=((32,24,69),(254,128,82))
    elif theme==woods:colors=((17,67,82),(249,224,141))
    else:colors=((35,93,144),(255,211,144))
    im=gradient(w,h,*colors).copy()
    draw=ImageDraw.Draw(im,"RGBA")
    r=random.Random(400+part%4)
    s=h/1000
    ratio=w/s
    # A composição muda a cada corte, com movimento contínuo dentro do plano.
    z=(1+.065*u)*[1,1.24,.93,1.09][part%4]*(.79 if w<h else 1)
    shift=[0,-69,49,-25][part%4]+15*sin(t*.52)
    def p(x,y):return (w*.5+(x+shift)*s*z,h*.46+(y-460)*s*z)
    def box(x,y,a,b,c):draw.rectangle((*p(x,y),*p(a,b)),fill=c)
    def dot(x,y,a,c,b=None):
        b=a if b is None else b
        draw.ellipse((*p(x-a,y-b),*p(x+a,y+b)),fill=c)
    def poly(points,col):draw.polygon([p(*q) for q in points],fill=col)
    def path(points,col,size=3):
        draw.line([p(*q) for q in points],fill=col,width=max(1,round(size*s*z)),joint='curve')
    def light(x,y,a,col):
        for j in range(24,0,-1):dot(x,y,a*j/24,(*col,7))
    if theme in (space,archive,city,castle,volcano):
        for i in range(155):
            dot(r.uniform(-1150,1150),r.uniform(-250,790),1.2+1.1*sin(i+t*2),'#e6e3d9')
    words=clean(line)
    dark_sea=any(term in words for term in ("profundez","escuridao","propria luz","abiss","bioluminesc"))
    if theme in (space,archive):
        # Poeira estelar em profundidades diferentes.
        for j in range(100):
            x=850*sin(j*143.78)+t*(j%3+1)*.23
            y=468+590*cos(j*67.512)
            if j%12==0:
                path([(x-6,y),(x+6,y)],"#94bdee",1)
                path([(x,y-7),(x,y+7)],"#94bdee",1)
            dot(x,y,1.5+.77*sin(t+j),"#f4e7ff")
    if theme==space:
        # Quatro ações distintas: lançamento, órbita, aproximação e pouso.
        stage=part%4
        def planet(x,y,rad):
            light(x,y,rad*1.18,(40,117,255))
            dot(x,y,rad,'#79dcff')
            dot(x,y,rad*.976,'#1371b3')
            for i in range(32):
                a=i*2.4+t*.035
                k=r.random()*.79
                dot(x+rad*k*cos(a),y+rad*k*sin(a),rad*r.uniform(.05,.16),r.choice(['#61b79f','#287b8e','#bdeddb']),rad*.056)
            dot(x+rad*.18,y+rad*.1,rad*.81,(7,22,75,84))
        def rocket(x,y,a):
            def q(m,n):return (x+m*cos(a)-n*sin(a),y+m*sin(a)+n*cos(a))
            for k in (-1,1):poly([q(k*21,24),q(k*51,75),q(k*17,64)],'#f04e35')
            poly([q(-18,65),q(0,142+16*sin(22*t)),q(18,65)],'#ffaf38')
            poly([q(-11,68),q(0,111),q(11,68)],'#ffffce')
            poly([q(-23,65),q(-23,-54),q(0,-95),q(23,-54),q(23,65)],'#e7edf5')
            poly([q(0,-95),q(-23,-53),q(23,-53)],'#ea5840')
            poly([q(9,-51),q(23,-51),q(23,63),q(9,63)],'#85a1b4')
            dot(*q(0,-26),12,'#142e51')
            path([q(-22,39),q(22,39)],'#163256',12)
        if stage==0:
            planet(20,1160,512)
            for j in range(26):
                dot(r.uniform(-1,1)*(46+u*92),712+r.uniform(-47,40),r.randrange(23,65),(197,217,233,148))
            rocket(-60+110*u*u,592-391*u,.45*u)
        elif stage==1:
            planet(0,450,173)
            path([(253*cos(j*.063),450+185*sin(j*.063)) for j in range(101)],'#86b7d6',2)
            rocket(253*cos(u*4),450+185*sin(u*4),pi+u*4)
        else:
            planet(-146,238,66)
            dot(0,1315,740,'#aab2c3')
            for j in range(20):
                x=r.randint(-430,430)
                y=604+x*x/1350+r.uniform(15,204)
                dot(x,y,r.randint(21,55),'#737e96',13)
            if stage==2:
                y=240+254*(1-(1-u)**2)
                for sign in (-1,1):path([(0,y),(sign*74,y+83),(sign*95,y+83)],'#dde9e8',7)
                poly([(-34,y-63),(34,y-63),(57,y+5),(-57,y+5)],'#e6edf5')
                box(-56,y,-0+56,y+37,'#e7a242')
                box(-23,y-41,23,y-17,'#0a244a')
                light(0,y+57,56,(255,191,64))
            else:
                x=-145+212*u
                y=574-abs(sin(3*pi*u))*38
                for sign in (-1,1):
                    path([(x+sign*17,y),(x+sign*(23+13*sin(6*pi*u)),y+58)],'#e9edf2',24)
                box(x-37,y-94,x+37,y,'#edf4f4')
                dot(x,y-119,44,'#fafcf6')
                dot(x+8,y-119,34,'#243350',27)
                path([(x+27,y-60),(x+73,y-88)],'white',19)
                path([(x+73,y-187),(x+73,y+54)],'#e9eafa',5)
                poly([(x+73,y-185),(x+155,y-178+6*sin(t)),(x+155,y-129),(x+73,y-142)],'#fa9655')
    elif theme==deep:
        if dark_sea:draw.rectangle((0,0,w,h),fill="#030d23")
        for j in ([] if dark_sea else range(-4,5)):poly([(j*200,-250),(j*200+41,-250),(j*200-125,805),(j*200-339,805)],(73,218,236,17))
        for j in range(65):dot(r.randint(-880,880),880-(j*121+t*48)%1080,r.randint(2,7),(147,242,243,125))
        for j in range(0 if dark_sea else 23):
            x=(j*179+t*56)%1120-560
            y=310+103*sin(t*.7+j)+j*10
            k=10+6*cos(j)
            poly([(x-k,y),(x-k*2,y-k),(x-k*2,y+k)],'#ffb85c')
            dot(x,y,k*1.42,'#ffd17b',k*.65)
        if dark_sea:
            for j in range(6):
                x=(j*231+t*22)%1200-600
                y=370+107*sin(j*4.7+t*.97)
                light(x,y,122,(25,147,177))
                for l in range(5):
                    path([(x+12*(l-2)+sin(t*4+l+m*.38)*9,y+8*m) for m in range(15)],'#56e7d8',3)
                dot(x,y,54,'#51bdd8',39+4*sin(t*4))
                dot(x,y+9,47,'#9dfce5',18)
            if "peixe" in words or "propria luz" in words:
                x=-141+250*u
                y=520+25*sin(t*2)
                poly([(x-77,y),(x-171,y-51),(x-154,y+57)],'#453662')
                dot(x,y,113,'#694876',72)
                path([(x+12,y-58),(x+44,y-146),(x+125,y-132),(x+145,y-91)],'#d1858e',7)
                light(x+145,y-91,75,(128,255,192))
                dot(x+145,y-91,14,'#edffb0')
                dot(x+68,y-21,18,'#fcbd56')
                dot(x+71,y-21,11,'#152546')
                path([(x+53,y+21),(x+107,y+14)],'#261831',6)
        elif part%3==1:
            x=165-310*u
            y=431+80*u
            poly([(x-75,y),(x-190,y-95),(x-142,y+22)],'#ff9a49')
            dot(x,y,129,'#f8bf44',65)
            for j in (-1,0,1):
                dot(x+j*65,y,28,'#164065')
                dot(x+j*65,y,20,'#6dcedb')
            path([(x,y-61),(x,y-105),(x+36,y-105)],'#ffdf65',16)
            poly([(x+109,y),(x+429,y-78),(x+430,y+160)],(254,243,169,53))
        elif part%3==2:
            for j in range(9):
                x=-260+68*j+106*sin(t*1.4+j*.4)
                y=493+89*sin(t+j)
                poly([(x-30,y),(x-64,y-27),(x-64,y+27)],'#ff8734')
                dot(x,y,40,'#ffb859',24)
                dot(x+19,y-6,5,'#082f55')
        else:
            x=-182+360*u
            y=491+34*sin(t*1.6)
            poly([(x-111,y),(x-214,y-66+27*sin(4*t)),(x-183,y),(x-221,y+43),(x-90,y+38)],'#093151')
            dot(x,y,151,'#114267',66)
            dot(x+22,y+27,126,'#a8d6d6',36)
            dot(x+93,y-15,7,'#061632')
            poly([(x-43,y),(x-112,y+95),(x+30,y+33)],'#18597b')
        # Bancos de corais em paralaxe.
        for layer in range(3):
            base=730+layer*84
            poly([(x,base+38*cos(.009*x+layer)+26*sin(x*.018+layer)) for x in range(-1400,1401,14)]+[(1400,1500),(-1400,1500)],["#104559","#0b3344","#082337"][layer])
            for j in range(13):
                x=(j-6)*147+32*sin(7*j+layer)+u*23*(layer+1)
                y=base+29*cos(j)
                hue=["#117b83","#db817e","#416898"][layer]
                for side in (-1,1):
                    path([(x,y+40),(x+side*9,y-48),(x+side*33,y-59),(x+side*36,y-106+16*sin(j))],hue,10)
                    path([(x+side*9,y-41),(x+side*3,y-83),(x+side*15,y-104)],hue,8)
        for i in range(42):
            x=r.randint(-1024,1024)
            path([(x,1050),(x-25,813),(x+17*sin(2*t+i),r.randint(639,816))],r.choice(['#0c4356','#2c8b81','#ea8268']),12)
    else:
        light(110,322,247,(255,172,74))
        dot(110,324,91,'#fff0aa')
        for i in range(13):
            x=(i*179+12*t)%2400-1200
            dot(x,r.randint(198,409),r.randint(60,159),(255,230,201,63),10)
        for j,col in enumerate(['#997485','#674964','#35334d']):
            poly([(-1400,1300)]+[(x,545+j*71+53*sin(x*.009+j)+r.randrange(40)) for x in range(-1400,1500,80)]+[(1500,1300)],col)
        if theme==egypt:
            box(-1400,590,1400,1400,'#cd874b')
            if "cairo" in words:
                for j in range(-28,29):
                    x=j*46
                    top=r.randint(402,571)
                    box(x,top,x+43,590,"#886863")
                    for y in range(top+8,585,22):
                        for v in (6,24):box(x+v,y,x+v+10,y+10,'#eeb677')
            for x,b,k in [(-355,626,.61),(385,603,.79),(0,680,1)]:
                poly([(x-300*k,b),(x,b-380*k),(x+82*k,b)],'#f6bf66')
                poly([(x,b-380*k),(x+82*k,b),(x+308*k,b)],'#885044')
                for j in range(1,25):
                    y=b-(1-j/25)*380*k
                    path([(x-300*k*j/25,y),(x+80*k*j/25,y)],'#cf9651',2)
            for j in range(8):
                poly([(x,719+j*50+29*sin(x/121+j+t*.13)) for x in range(-1400,1500,60)]+[(1500,1400),(-1400,1400)],['#e8a251','#bd713f'][j%2])
            for k in range(3):
                x=(-1 if k==0 else 1)*(246+k*82)+26*u
                base=774+17*k
                path([(x,base),(x-12,base-98),(x+6,base-197)],'#563539',13)
                for j in range(8):
                    a=pi*j/7
                    tip=x+6+106*cos(a)
                    poly([(x+6,base-197),(x+6+61*cos(a),base-259+29*sin(a)),(tip,base-185-59*sin(a)+5*cos(t+j)),(x+6+49*cos(a),base-217)],'#264748' if j%2 else '#426044')
            for j in range(3):
                x=-235+315*u+j*68
                y=730+7*sin(j+t*3)
                dot(x,y-21,23,'#452b37',14)
                path([(x+15,y-25),(x+25,y-48),(x+35,y-46)],'#452b37',7)
                for a in [-13,13]:path([(x+a,y-16),(x+a+5*sin(8*t+a),y+11)],'#452b37',4)
            if "farao" in words or "queops" in words:
                # Representação simbólica do faraó, com toucado listrado.
                x=44-88*u
                gold,blue="#ffc657","#134067"
                poly([(x-161,694),(x-136,585),(x,523),(x+136,585),(x+161,694)],gold)
                for j in range(6):path([(x-120+j*7,582),(x,680-12*j),(x+120-j*7,582)],blue,6)
                poly([(x-128,362),(x-71,289),(x+71,289),(x+128,362),(x+96,494),(x+134,621),(x+62,602),(x,493),(x-62,602),(x-134,621),(x-96,494)],blue)
                for j in range(14):
                    y=371+j*17
                    path([(x-105-11*cos(j*.48),y),(x+105+11*cos(j*.48),y)],gold,7)
                poly([(x-76,377),(x+76,377),(x+62,514),(x+22,551),(x-22,551),(x-62,514)],'#b66d39')
                box(x-99,358,x+99,379,gold)
                dot(x,365,21,gold)
                dot(x,365,11,'#38cccf')
                for side in [-1,1]:
                    a=x+34*side
                    path([(a-19,428),(a,422),(a+19,428)],'#301924',6)
                    dot(a,428,6,'#301924')
                    path([(a-18,404),(a,397),(a+18,404)],'#301924',5)
                path([(x,438),(x-8,469),(x+6,469)],'#8c442a',5)
                path([(x-20,496),(x+20,496)],'#652936',5)
                box(x-12,539,x+12,608,blue)
                for j in range(6):path([(x-12,543+10*j),(x+12,543+10*j)],gold,3)
            elif "milhares" in words or "nilo" in words:
                box(-1400,552,1400,1410,'#176b83')
                x=294*u-150
                path([(x-181,552),(x-132,617),(x+116,617),(x+180,546)],'#633e31',22)
                path([(x,610),(x,341)],'#6f442b',11)
                poly([(x-98,369),(x+76,344),(x+126,513),(x-124,544)],'#ffe4af')
                for j in range(16):
                    path([(i,631+42*j+9*sin(i/46+t*2+j)) for i in range(-1400,1400,13)],'#63bcbd',5)
        elif theme==ships:
            box(-1400,540,1400,1400,'#0e637f')
            x=204*u-102
            y=553+12*sin(t*2)
            poly([(x-220,y),(x+191,y),(x+131,y+74),(x-144,y+74)],'#482a30')
            path([(x-185,y+19),(x+162,y+19)],'#ffb659',8)
            for j in [-1,0,1]:
                a=x+103*j
                b=y-315+68*abs(j)
                path([(a,y),(a,b)],'#392b33',7)
                poly([(a,b),(a+57,b+11+sin(7*t)*7),(a,b+28)],'#e35141')
                for v in [41,140]:
                    poly([(a-48,b+v),(a+48,b+v),(a+64,b+v+79),(a-34,b+v+91)],'#ffebbd')
            for j in range(120):
                x=270*sin(j*261+t*.4)
                y=668+142*sin(j*7.45+t*.51)
                path([(x,y),(x+20+14*cos(j),y)],(255,226,142,101),3)
            for j in range(9):
                path([(i,623+45*j+13*sin(i/46+t*2+j)) for i in range(-1400,1400,13)],'#63bcbd',5)
        elif theme==volcano:
            under=any(a in words for a in ("agua","submarin","oceano","submers"))
            if under:
                draw.rectangle((0,0,w,h),fill="#103557")
                for j in range(98):dot(r.randint(-910,910),920-(j*121+t*48)%1080,r.randint(2,8),(147,242,243,128))
            poly([(-561,734),(-74,396),(58,396),(517,734)],'#392642')
            for i in range(23):
                f=(i*.73+t*.43)%1
                dot((r.random()-.5)*201*f,396-f*301,19+f*87,(67,51,71,158))
            for i in range(51):
                f=(i*.053+t*.82)%1
                dot(sin(i)*243*f,398-755*f*(1-f)+74*f,r.randint(2,6),'#ffad39')
            for i in [-1,1]:
                path([(i*(j*7+18*sin(j*.55+t)),395+j*13) for j in range(23)],'#ff5b25',11)
            light(0,403,164,(245,68,17))
            if "ilha" in words:
                for j in range(11):
                    poly([(x,545+j*53+9*sin(t*2+x*.041+j)) for x in range(-1400,1501,12)]+[(1500,1500),(-1400,1500)],'#2d99b2' if j%2==0 else '#136084')
        elif theme in (rome,castle):
            box(-288,638,288,690,'#d89969')
            if theme==rome:
                for x in range(-211,212,70):
                    box(x-17,412,x+17,640,'#ffdc99')
                    box(x+6,412,x+17,640,'#b17760')
                    for y in (410,620):box(x-25,y,x+25,y+18,'#ebac71')
                poly([(-274,413),(0,268),(274,413)],'#fff1c7')
                poly([(-216,396),(0,286),(216,396)],'#b56550')
                dot(0,360,28,'#fccc73')
            else:
                box(-223,440,223,655,'#936476')
                for x in (-184,0,184):
                    y=320+abs(x)*.37
                    box(x-59,y,x+59,655,'#cf9477')
                    poly([(x-76,y),(x,y-121),(x+76,y)],'#273057')
                    box(x-12,y+40,x+12,y+89,'#563948')
                    path([(x,y-123),(x,y-172)],'#442c40',4)
                    poly([(x,y-172),(x+73,y-154+sin(t*5)*9),(x,y-139)],'#ad263e')
                dot(0,620,51,'#271f39',76)
                box(-51,610,51,657,'#271f39')
            for i in range(7):
                box(-280-i*21,658+i*16,280+i*21,674+i*16,['#925d5f','#b4755b'][i%2])
        elif theme==woods:
            for j in range(56):
                x=r.randint(-1050,1050)
                y=r.randint(288,622)
                box(x-10,y,x+10,904,'#203d44')
                for k in range(3):
                    a=y-87+k*96
                    poly([(x+7*sin(t+j),a-120),(x-86,a+57),(x+86,a+57)],['#13655f','#175452','#103a47'][k])
            for j in range(5):
                poly([(j*173-122,-180),(j*173-91,-180),(j*173-475,810),(j*173-630,810)],(255,234,163,18))
            for j in range(4):
                poly([(x,703+j*68+47*sin(x*.009+j)) for x in range(-1500,1501,12)]+[(1500,1500),(-1500,1500)],["#1e5653","#166258","#13434a","#112b41"][j])
            for j in range(40):dot(r.randint(-530,530),654+153*sin(t*.46+j),3,'#ffdd76')
        elif theme==city:
            for j in range(35):
                x=j*72-1200
                y=r.randint(245,612)
                box(x,y,x+75,902,'#243150')
                for b in range(y+15,760,27):
                    for a in range(x+6,x+66,18):
                        if r.random()<.5:box(a,b,a+8,b+12,r.choice(['#f1b268','#77bfd4']))
            for j in range(9):
                x=(t*218+j*325)%2050-1025
                box(x,744,x+94,759,'#fcd990')
        else:
            # Gravura genérica para fatos sem uma ilustração temática específica.
            dot(0,463,206,'#104863')
            for j in range(-4,5):
                path([(190*sin(j*.3)*cos(a*.0314),463+190*sin(a*.0314)) for a in range(-50,51)],'#6edcce',3)
                y=j*39
                b=math.sqrt(190**2-y*y)
                path([(-b,463+y),(b,463+y)],'#6edcce',2)
            path([(255*cos(i*.06283),463+250*sin(i*.06283)) for i in range(101)],'#ffcd81',4)
            dot(255*cos(t),463+250*sin(t),12,'#fff1b5')
        if theme not in (volcano,city,archive):
            for j in range(5):
                x=211*sin(t*.35+j*.43)
                y=271+46*cos(j)
                path([(x-15,y-5*sin(t*6+j)),(x,y+4),(x+15,y-5*sin(t*6+j))],'#31293a',3)
    return im

@functools.lru_cache(2)
def photo(data,w,h):
    with Image.open(io.BytesIO(data)) as im:
        if im.width*im.height>25000000:raise ValueError("Use imagens de até 25 megapixels.")
        return ImageOps.fit(ImageOps.exif_transpose(im).convert('RGB'),(w,h),method=Image.Resampling.LANCZOS)

def fact_frame(settings,theme,line,t,u,i,history,source=None):
    w,h=settings.output
    if source:
        img=photo(source,w,h).copy()
    elif settings.antialias:
        scale=1.5 if min(w,h)<=720 else 1.25
        img=illustration(theme,round(w*scale),round(h*scale),t,u,i,line).resize((w,h),Image.Resampling.LANCZOS)
    else: img=illustration(theme,w,h,t,u,i,line)
    d=ImageDraw.Draw(img,"RGBA")
    accent='#ffce76' if history else '#8affdb'
    label="HISTÓRIA   /   ILUSTRAÇÃO" if history else "CURIOSIDADES DO MUNDO"
    size=min(h,w)
    d.rounded_rectangle((w*.055,h*.061,w*.055+size*.63,h*.061+size*.069),int(size*.015),fill=(4,15,34,216))
    letter(img,label,w*.055+size*.315,h*.061+size*.034,size*.59,size*.034,accent)
    if settings.subtitles:
        if w>h:lower(img,line)
        else:
            d.rounded_rectangle((w*.05,h*.70,w*.95,h*.903),size*.025,fill=(5,12,31,215))
            letter(img,line,w*.5,h*.80,w*.82,w*.051,'#fff3df',4)
    d.rectangle((0,h*.985,w*min(1,t/settings.duration),h),fill=accent)
    return img

def facts_ui(st,rt,Settings,movie,profiles):
    historical=st.radio('Tipo de vídeo',['Curiosidade','Fato histórico'],horizontal=True,key='facttype15')=='Fato histórico'
    st.session_state.setdefault("factsec",30)
    seconds=st.slider("Duração em segundos",15,180,key="factsec")
    st.caption("Escreva o que quer contar. O aplicativo narra as informações fornecidas e sugere ilustrações por palavras-chave. Confira os fatos antes de publicar.")
    sample="As pirâmides de Gizé ficam no Egito.\nA maior delas foi construída para o faraó Quéops.\nElas fazem parte de uma antiga necrópole." if historical else "A Lua é o satélite natural da Terra.\nA luz que vemos na Lua vem do Sol.\nEnquanto gira em torno da Terra, ela nos mostra diferentes fases."
    key='historico14' if historical else 'curioso14'
    def example():st.session_state[key]=sample
    st.button("Usar exemplo",on_click=example,disabled=bool(st.session_state.get(key,"")))
    text=st.text_area('Fato histórico' if historical else 'Qual curiosidade você quer contar?',key=key,height=165,max_chars=9000,placeholder=sample)
    if not text.strip():return
    try: lines=phrases(text)
    except ValueError as exc:
        st.warning(str(exc));return
    st.caption(f"{len(lines)} trechos · {rt.clock(seconds)} · Para narrar sem grandes pausas, procure usar cerca de {round(seconds*2)} palavras. Seu texto tem {len(text.split())}.")
    st.subheader("Ilustrações e narração")
    st.caption("As imagens são interpretações visuais. Se o tema não corresponder ao texto, mude a ilustração ou use uma imagem sua.")
    themes=[]
    pics={}
    global_theme=topic(text)
    last_theme=global_theme
    for i,line in enumerate(lines):
        with st.expander(f"{i+1:02}   {line[:62]}",expanded=i==0):
            st.write(line)
            k=key+str(i)+hashlib.sha256(line.encode()).hexdigest()[:14]
            theme=st.selectbox("Ilustração",list(TOPICS),index=list(TOPICS).index(topic(line,last_theme)),key=k)
            last_theme=theme
            themes.append(theme)
            file=st.file_uploader("Imagem própria opcional",type=['jpg','jpeg','png','webp'],key=k+'pic')
            if file:
                if file.size>8*1024**2:st.warning("Use imagens de até 8 MB.");return
                pics[i]=file.getvalue()
    idx=st.selectbox("Ver cena",range(len(lines)),format_func=lambda i:f"{i+1} · {themes[i]}")
    wide=st.session_state['format14'].startswith("YouTube")
    quality=st.selectbox("Qualidade",list(profiles),index=1,format_func=lambda q:q+"p")
    voice=st.selectbox("Voz",range(7),format_func=lambda x:"Narrador" if x==0 else f"Voz {x}")
    auto=st.checkbox("Ler o texto em português",True)
    music=st.checkbox("Trilha instrumental",True)
    captions=st.checkbox("Mostrar legendas",True)
    aa=st.checkbox("Suavizar contornos das ilustrações",True)
    config=Settings(antialias=aa,duration=seconds,quality=quality,wide=wide,music=music,subtitles=captions)
    try:
        preview=fact_frame(replace(config,quality="540"),themes[idx],lines[idx],1,.4,idx,historical,pics.get(idx))
        st.image(preview,width="stretch" if wide else 275)
    except Exception as exc:st.warning(f"Confira a imagem escolhida. {exc}");return
    signature=hashlib.sha256(repr((themes,lines,historical,config,voice,auto,[(i,hashlib.sha256(p).hexdigest()) for i,p in pics.items()])).encode()).hexdigest()
    if st.button("Gerar documentário",type="primary"):
        from pathlib import Path
        import tempfile
        progress=st.progress(0.)
        try:
            with tempfile.TemporaryDirectory() as folder:
                dest=Path(folder)/'documentario.mp4'
                def render(n,t,u,level,k,part):
                    return fact_frame(config,themes[n],lines[n],t,u,part,historical,pics.get(n))
                subs=movie(dest,[("", "Narrador",line) for line in lines],{"Narrador":{"voice":voice}},config,auto=auto,progress=progress.progress,renderer=render)
                st.session_state['doc14']=(signature,dest.read_bytes(),subs)
        except Exception as exc:st.error(str(exc))
    saved,data,srt=st.session_state.get('doc14',(None,None,None))
    if saved==signature:
        st.video(data)
        st.download_button("Baixar vídeo MP4",data,"documentario.mp4","video/mp4")
        st.download_button("Baixar legendas",srt,"documentario.srt","text/plain")
