"""Renderização 3D em OpenGL, sem arquivos de modelos ou serviços externos."""
import math, random, functools
from math import sin, cos, pi
import numpy as np
from PIL import Image, ImageDraw, ImageFont, ImageFilter, ImageChops

def unit(a):
    return a/(np.linalg.norm(a)+1e-10)

def pose(x=0,y=0,z=0,ry=0,rx=0,rz=0):
    a,b,c,d,e,f=cos(ry),sin(ry),cos(rx),sin(rx),cos(rz),sin(rz)
    return np.array([[a*e+b*d*f,-a*f+b*d*e,b*c,x],[c*f,c*e,-d,y],
                     [-b*e+a*d*f,b*f+a*d*e,a*c,z],[0,0,0,1]],'f')

def camera(eye,target,angle):
    f=unit(np.subtract(target,eye))
    s=unit(np.cross(f,[0,1,0]))
    mat=np.eye(4)
    mat[:3,:3]=[s,np.cross(s,f),-f]
    mat[:3,3]=-mat[:3,:3]@eye
    h=1/math.tan(angle*pi/360)
    return np.array([[h*16/9,0,0,0],[0,h,0,0],[0,0,-1.002,-.1],[0,0,-1,0]])@mat

def geometry(kind):
    points=[]
    def triangle(a,b,c,n=None):
        if n is None:
            normal=unit(np.cross(np.subtract(b,a),np.subtract(c,a)))
            n=[normal]*3
        points.extend([(*p,*q) for p,q in zip((a,b,c),n)])
    if kind in ('box','soft'):
        r=.18 if kind=='soft' else 0
        vals=[-1,-.94,-.82,.82,.94,1] if r else [-1,1]
        for axis in range(3):
            for side in (-1,1):
                def corner(u,v):
                    a=np.roll(np.array([side,u,v]),axis)
                    b=np.clip(a,r-1,1-r)
                    normal=unit(a-b) if r else np.roll([side,0,0],axis)
                    return (b+normal*r)*.5,normal
                for i,u in enumerate(vals[1:]):
                    for j,v in enumerate(vals[1:]):
                        q=[corner(vals[i],vals[j]),corner(u,vals[j]),corner(u,v),corner(vals[i],v)]
                        for ids in ((0,1,2),(2,3,0)):
                            triangle(*(q[k][0] for k in ids),[q[k][1] for k in ids])
    else:
        count=8 if kind!='hair' else 6
        rings={'gem':[(0,-.5,0),(.45,-.14,0),(.5,.2,.31),(0,.5,0)],
               'hair':[(.34,-.5,0),(.5,-.23,.18),(.35,.15,.34),(0,.5,.48)],
               'cone':[(.5,-.5,0),(0,.5,0)],
               'drum':[(0,-.5,0),(.5,-.5,0),(.5,.5,0),(0,.5,0)]}[kind]
        def p(row,i):
            r,y,o=row
            a=2*pi*i/count+o
            return (r*cos(a),y,r*sin(a)+(.32*(y+.5)**2 if kind=='hair' else 0))
        for row,end in zip(rings,rings[1:]):
            for i in range(count):
                a,b,c,d=p(row,i),p(end,i),p(end,i+1),p(row,i+1)
                if end[0]: triangle(a,b,c)
                if row[0]: triangle(a,c,d)
    return np.array(points,'f')

VERT="""#version 330
in vec3 point, normal;
in vec4 a,b,c,d,material;
uniform mat4 vp;
out vec3 N,P;
out vec4 M;
void main(){
 mat4 model=mat4(a,b,c,d);
 vec4 w=model*vec4(point,1.);
 P=w.xyz; N=normalize(transpose(inverse(mat3(model)))*normal);
 M=material; gl_Position=vp*w;
}"""
FRAG="""#version 330
in vec3 N,P;
in vec4 M;
out vec4 frag;
uniform vec3 eye,source,tint;
uniform float power;
uniform int scene,depthOnly;
uniform sampler2DShadow atlas;
uniform mat4 sunlight;
float shade(vec3 n){
 vec3 q=(sunlight*vec4(P+.015*n,1.)).xyz*.5+.5;
 if(max(abs(q.x-.5),abs(q.y-.5))>.496)return 1.;
 q.z-=.00065;
 vec2 px=vec2(.72)/vec2(textureSize(atlas,0));
 return .25*(texture(atlas,q+vec3(px,0.))+texture(atlas,q-vec3(px,0.))+
             texture(atlas,q+vec3(px.x,-px.y,0.))+texture(atlas,q+vec3(-px.x,px.y,0.)));
}
void main(){
 if(depthOnly!=0){frag=vec4(1.);return;}
 vec3 n=normalize(N),v=normalize(eye-P),l=normalize(vec3(-.51,.83,.55));
 vec3 q=source-P;
 float diff=max(0.,dot(n,l)),rim=pow(1.-max(0.,dot(n,v)),3.);
 float spec=pow(max(dot(n,normalize(v+l)),0.),30.);
 float lum=power*(.13+max(dot(n,normalize(q)),0.))/(.3+dot(q,q));
 float sun=shade(n);
 vec3 ambient=scene==3?vec3(.32,.31,.55):vec3(.46,.45,.62);
 vec3 key=scene==3?vec3(.60,.46,.68):vec3(.78,.63,.45);
 vec3 col=M.rgb*(ambient+.105*n.y+key*diff*(.29+.71*sun));
 col+=vec3(.54,.22,.058)*pow(max(0.,dot(n,normalize(vec3(.6,.3,-.9)))),2.)*rim;
 if(scene==3)col+=rim*vec3(.06,.18,.38)+vec3(.12,.01,.12)*max(0.,n.x);
 if(P.y<.01){
   vec2 tile=abs(fract(P.xz/1.8+.5)-.5);
   float edge=max(tile.x,tile.y);
   col*=1.-.21*smoothstep(.465,.5,edge);
   col+=vec3(.025,.14,.18)*pow(max(0.,dot(reflect(-v,n),normalize(q))),8.);
   if(scene==3)col+=vec3(.05,.6,.9)*smoothstep(.482,.498,edge);
 }
 col+=spec*.19+rim*(vec3(.11,.1,.23)+tint*.26*power)+tint*lum*.65;
 if(M.a>0.) col=M.rgb*M.a;
 if(M.a<0.){
    float f=pow(1.-abs(dot(n,v)),2.);
    col=mix(vec3(.015,.14,.72),vec3(.06,.89,1.),.5+.48*sin(dot(n,vec3(3.,4.,6.))+P.y*3.));
    col+=f*.85+spec+pow(max(0.,dot(reflect(-v,n),l)),6.);
 }
 float fog=smoothstep(5.,27.,length(P-eye));
 vec3 mist=scene==3?vec3(.35,.15,.72):scene==1?vec3(.93,.65,.45):scene==2?vec3(.32,.77,.94):vec3(.55,.61,.96);
 col=mix(col,mist,fog*.65);
 if(P.y<.04) col*=.50+.50*smoothstep(.15,1.38,length(P.xz-vec2(.0,.17)));
 if(tint.r>.5){
   float flash=exp(-10.*length(vec2(abs(P.x)-.315,P.y-3.3)));
   col+=vec3(.62,.065,1.45)*flash*smoothstep(.45,.65,P.z);
   col+=rim*vec3(.285,.04,.46);
 }
 if(M.a<0.)col+=pow(max(0.,sin(P.y*52.+P.x*36.+P.z*11.)),29.)*.13;

 frag=vec4(max(vec3(0),1.07*col-.023),1.);
}"""

@functools.lru_cache(None)
def rgb(value):
    return tuple(bytes.fromhex(value)[i]/255 for i in range(3))

class Scene:
    def __init__(self):
        self.items={k:[] for k in ('box','soft','gem','cone','hair','drum')}

    def add(self,parent,p,size,color,kind='box',rot=(0,0,0),glow=0):
        m=parent@pose(*p,*rot)
        m[:3,:3]*=size
        self.items[kind].append((*m.T.ravel(),*rgb(color),glow))

    def link(self,parent,a,b,w,col,light=0):
        y=np.subtract(b,a)
        x=unit(np.cross(y,[.17,.33,.98]))
        m=np.eye(4)
        m[:3,3]=np.add(a,b)*.5
        m[:3,:3]=np.array([x*w,y,unit(np.cross(x,y))*w]).T
        self.items['box'].append((*(parent@m).T.ravel(),*rgb(col),light))

    def city(self,theme=0):
        r=random.Random(18)
        root=pose()
        def build(p,s,col,k='box',g=0): self.add(root,p,s,col,k,glow=g)
        for i in range(-5,6):
            for j in range(-5,6):
                build((i*1.8,-.13,j*1.8),(1.78,.25,1.78),r.choice([['666886','8587aa','777997'],['507559','72956e','7c9161'],['92c8e2','becbe9','7ab5d6'],['1a1740','211e4e','271c46']][theme]))
        for i in range(22):
            a=2*pi*i/22
            rad=r.uniform(8,14)
            root=pose(sin(a)*rad,0,cos(a)*rad,a)
            h=r.uniform(3,10)
            if theme==3:
                h=h*1.55
                hue=r.choice(['16ecff','f134b9','9571ff','ff9e38'])
                build((0,h*.5,0),(2.55,h,2.45),'22183e')
                for y in np.arange(.6,h,.74):
                    build((0,y,0),(2.63,.26,2.52),'504178')
                    for x in [-.83,-.28,.28,.83]:
                        if r.random()<.55:build((x,y,-1.27),(.32,.12,.04),hue,g=1.35)
                for side in [-1,1]:
                    build((side*1.19,h/2,-1.24),(.078,h,.09),hue,g=1.4)
                build((0,h,0),(2.7,.14,2.65),hue,g=1.45)
                build((0,h+.8,0),(.06,1.7,.06),'908aa5')
                build((0,h+1.68,0),(.17,.24,.17),'ff3a64','gem',2)
                continue
            if theme==1:
                build((0,h*.35,0),(.64,h*.72,.64),'693846','drum')
                for j in range(3):
                    build((0,h*.62+j*1.37,0),(4.7-j,3.8,4.7-j),['164b50','1d7365','49a973'][j],'cone')
                for j in range(8):
                    x=r.uniform(-1.9,1.9)
                    y=r.uniform(.28,1.37)
                    build((x,y*.5,-1.25),(.05,y,.05),'416949')
                    build((x,y,-1.25),(.42,.65,.42),r.choice(['ff737d','ffe88d','f19eec']),'gem',1.14)
                build((0,h*.5,-1.4),(.62,.96,.62),'ff9440','drum',1.5)
                build((0,h*.5+.51,-1.4),(.72,.21,.72),'8d2535','drum')
                continue
            if theme==2:
                for j in range(5):
                    build((r.uniform(-1,1),.4,-1.6),(.97,r.uniform(1,3),.85),'b4faff','gem',1.07)
                for j in range(3):
                    build((r.uniform(-1,1),h*.52,-j*.57),(2-j*.34,h+2*j,2-j*.34),'8deefa','gem')
                continue
            build((0,h*.5,0),(2.2,h,2.3),'74769a')
            for y in np.arange(1,h,1.45):
                build((0,y-.58,0),(2.38,.13,2.49),'c5b8be')
                for x in [-.64,0,.64]:
                    build((x,y,-1.16),(.34,.65,.08),'ffd68a' if r.random()<.25 else '283c73')
            for x in (-1.08,1.08):
                build((x,h/2,-1.15),(.16,h,.22),'c8b4b6')
            for y in np.arange(1,h,1.45):
                build((0,y-.37,-1.28),(2.08,.09,.27),'deb579')
                if int(y)%2==1:build((0,y,-1.23),(.27,.54,.05),'ffb351',g=1.53)
            build((0,h,0),(2.6,.38,2.6),'eec88c')
            build((0,h+1.54,0),(3.1,3.2,3.1),'334086','cone')
            build((0,h+3.18,0),(.19,.65,.19),'ffbc6a','gem')
        # Candeeiros e arcos na borda da praça, fora do percurso das câmeras.
        for i in range(12):
            a=i*pi/6
            root=pose(7.45*sin(a),0,7.45*cos(a),a)
            hue=['ffc579','ff813c','86edff','e541ff'][theme]
            for y,w,hue2 in [(0.18,.63,'63578b'),(.43,.47,'dfb473'),(3.6,.45,'a27954'),(4.43,.72,'9d778a')]:
                build((0,y,0),(w,.19,w),hue2,'drum')
            build((0,2,0),(.22,3.2,.22),'3a3156','drum')
            build((0,4.06,0),(.54,.79,.54),hue,'drum',1.7)
            build((0,4.76,0),(.91,.61,.91),'4e386c','cone')
            if theme in (0,2):
                for j in range(7):
                    x=(j-3)*.5
                    build((x,5.88-x*x*.32,0),(.53,.23,.36),'ebcd96' if not theme else 'bdffff')
        for i in range(13):
            a=i*2.4
            root=pose(18*sin(a),r.uniform(8,16),18*cos(a))
            self.add(root,(0,0,0),(6,4,6),'554c75','cone',(0,pi,0))
            build((0,2,0),(6,.33,6),'409985','drum')
            for j in range(8):
                x,z=r.uniform(-1.7,1.7),r.uniform(-1.7,1.7)
                build((x,2.7,z),(.77,1.35,.77),'c5b8e8')
                build((x,3.9,z),(1,1.55,1),'434fa2','cone')
        root=pose(0,0,-2)
        for i in range(6):
            build((0,.13+i*.235,0),(3.8-i*.43,.24,3.8-i*.43),'45507b' if i%2 else 'ada9bc','drum')
        for y in [.53,1.21,1.45]:
            build((0,y,0),(2.7 if y<1 else 1.8,.056,2.7 if y<1 else 1.8),'36eaff','drum',2)

    def audience(self,t,u,shot,mouth):
        """Duas fileiras em níveis diferentes, com movimentos defasados."""
        palette=[
            ('eeb38b','b8accb','613c91','ffd16c'),
            ('9c5239','271c32','1a7375','ffd466'),
            ('edac71','833022','aa3743','ffcb66'),
            ('ffc998','352335','35579f','68e4eb'),
            ('a85e46','261833','773764','ffd695'),
            ('eab17e','623a2b','266655','f89850'),
            ('c58154','25203c','924026','ffe9a1'),
            ('ffd6ad','f3e2cf','58429e','ffbc4c')]
        for row in range(2):
            for j in range(6):
                x=(-5.9,-3.85,-1.8,1.8,3.85,5.9)[j]
                z=-5.5+.05*x*x-row*2.36
                if row:x+=.83 if x<0 else -.83
                # Na câmera lateral o ator principal da tomada ocupa o centro.
                i=([4,7,6,5,0,1],[1,3,2,0,4,6])[row][j]
                skin,hair,coat,trim=palette[i]
                phase=j*1.77+row*2.13
                size=(.94,.93,.99,.90,.97,.89,1,.98)[i]
                if row:size*=.92
                root=pose(x,1.04*row,z,-.112*x)
                root[:3,:3]*=size
                speaks=(shot==6 and j==4 or shot==7 and j==1) and not row
                reaction=u if shot in (6,7,8) else (1 if shot in (4,5) else .05)
                lift=min(1,max(0,(reaction-.055*(j%4))*3))
                lift=lift*lift*(3-2*lift)*(.91+.09*sin(t*4+phase))
                if row:
                    self.add(pose(),(x,.49,z),(1.92,1.04,1.81),'626283')
                    self.add(pose(),(x,1.02,z),(1.98,.08,1.84),'af9eb6')
                def part(p,s,color,k='box',rot=(0,0,0),glow=0):
                    self.add(base,p,s,color,k,rot,glow)
                base=root
                part((0,.005,0),(1.43,.018,1.03),'39394e','drum')
                for side in (-1,1):
                    part((side*.266,.55,0),(.483,1.04,.58),'222242')
                    part((side*.266,.152,.051),(.51,.284,.753),'271d30','soft')
                    part((side*.266,.12,.426),(.45,.05,.026),trim)
                torso=root@pose(0,.026*sin(t*3.4+phase),0,.045*sin(t*2+phase))
                base=torso
                part((0,1.558,0),(1.117,1.21,.69),coat,'soft')
                part((0,1.1,0),(1.13,.122,.71),'362339')
                part((0,1.1,.37),(.19,.114,.055),trim)
                part((0,1.635,.351),(.044,.93,.023),trim)
                for side in (-1,1):
                    part((side*.223,2.023,.36),(.49,.14,.07),trim,'soft',(0,0,side*.44))
                    part((side*.55,2.115,0),(.354,.13,.78),trim,'soft')
                for a in range(3):
                    part((.088,1.72-.18*a,.371),(.073,.074,.038),trim,'gem')
                for side in (-1,1):
                    amount=lift*(.88 if (i+side)%3 else .22)*(.32 if row and j%2 else 1)
                    if i in (0,5):amount=lift*1.06
                    if i==7:amount=lift*(.94 if side==1 else .13)
                    base=torso@pose(side*.766,2.00,0,0,-.15-.048*sin(3*t+phase)-amount*.74,side*.1)
                    part((0,-.25,0),(.39,.723,.58),coat,'soft')
                    base=base@pose(0,-.55,0,0,-.18-amount*1.66,-side*amount*.47)
                    part((0,-.24,0),(.39,.57,.55),coat,'soft')
                    part((0,-.41,0),(.407,.101,.574),trim,'soft')
                    part((0,-.623,0),(.346,.32,.437),skin,'soft')
                    part((-side*.16,-.58,.109),(.139,.18,.225),skin,'soft')
                base=torso@pose(0,2.661,0,.09*sin(1.8*t+phase)+(.1 if x>0 else -.1),
                                 -.08-.095*lift+.047*sin(3*t+phase),.036*sin(2.13*t+phase))
                part((0,0,0),(1.105,1.063,1.009),skin,'soft')
                part((0,.175,-.39),(1.172,.87,.44),hair,'soft')
                part((0,.463,0),(1.216,.35,1.15),hair,'soft')
                blink=(t+phase)%3.61<.126
                for side in (-1,1):
                    part((side*.546,.002,0),(.178,.294,.18),skin,'soft')
                    part((side*.531,.226,.128),(.142,.476,.533),hair,'soft')
                    if i in (0,3,6):
                        part((side*.564,-.085,-.066),(.197,1.16,.713),hair,'soft')
                        part((side*.603,-.277,.314),(.11,.205,.09),trim,'gem')
                    px=side*.253
                    part((px,.19+.076*lift,.521),(.281,.049,.039),'301929','soft',(0,0,-side*(.07+lift*.2)))
                    if blink:
                        part((px,.017,.516),(.167,.025,.027),'23162a')
                    else:
                        part((px,.008,.512),(.157,.188,.027),'fff4d4','soft')
                        part((px-.029*(1 if x>0 else -1),.01,.536),(.103,.156,.031),'28162c','soft')
                        part((px-.027,.057,.558),(.039,.042,.02),'ffffff')
                    if i in (0,4):
                        for q in range(12):
                            a=q*pi/6
                            b=(q+1)*pi/6
                            self.link(base,(px+.198*cos(a),.01+.2*sin(a),.574),
                                      (px+.198*cos(b),.01+.2*sin(b),.574),.022,'34223a')
                        part((0,.04,.571),(.122,.026,.039),'34223a')
                gap=(mouth*.16+.031 if speaks else .029+.109*lift)
                part((0,-.239,.516),(.174,gap,.024),'44182c','soft')
                if gap>.097: part((0,-.239-gap*.26,.53),(.094,.027,.015),'fc807c')
                if i in (1,5):
                    for a in range(10):
                        part((.49*cos(a*.628),.553+.07*sin(4*a),.427*sin(a*.628)),(.394,.41,.38),hair,'soft',(a,.4,.26))
                    part((0,.732,0),(.77,.48,.74),hair,'soft')
                    part((0,.459,0),(1.25,.081,1.22),trim,'soft')
                elif i==7:
                    part((0,.622,0),(1.86,.147,1.75),coat,'drum')
                    part((0,1.19,0),(1.32,1.30,1.29),coat,'cone',(0,0,-.189))
                    part((0,.753,0),(1.19,.145,1.16),trim,'drum')
                    part((0,.755,.71),(.251,.36,.112),'41ebff','gem',glow=1.28)
                    part((0,-.605,.391),(.89,.823,.412),hair,'hair',(0,pi,0))
                    for side in (-1,1):
                        part((side*.217,-.18,.553),(.406,.095,.125),hair,'soft',(0,0,-side*.25))
                else:
                    for a in range(6):
                        part((-.489+a*.194,.466+.081*sin(3*a+i),.493),(.321,.563,.227),hair,'hair',(0,2.61,.46*sin(a+phase)))
                    if i==0:
                        part((.452,.41,.56),(.148,.224,.084),trim,'gem')
                    if i in (2,4):
                        for a in range(8):
                            part((.456*cos(a*pi/4),.68,.38*sin(a*pi/4)),(.481,.71,.44),hair,'hair',(pi/2-a*pi/4,.86,.05))

    def hero(self,t,u,shot,mouth,shirt,scarf):
        surge=shot in (4,5)
        yaw=pi if shot in (0,2) else -.17+.18*u
        body=pose(-.82*(1-u*.3) if shot==0 else 0,.04*sin(3*t),-.36 if shot==2 else .17,yaw)
        stride=sin(u*6*pi) if shot==9 else 0
        jump=max(0,1-((u-.5)*2.55)**2) if shot==10 else 0
        if shot==9: body=pose(-1.6+3.2*u,.09*abs(stride),.17,1.14)
        if shot==10: body=pose(.5-u,1.25*jump,.17,yaw)
        if shot==11:
            for j in range(7):
                a=j*2*pi/7+t*2
                self.add(body,(2*cos(a),.75+3*u+.34*sin(3*a),2*sin(a)),(.32,.68,.32),'66ffff','gem',(0,a,.15),1.6)
        skin='f5b389'
        def part(p,s,col,k='soft',rot=(0,0,0),glow=0):
            self.add(body,p,s,col,k,rot,glow)
        for sign in (-1,1):
            leg=body@pose(sign*.335,1.23,0,0,sign*.59*stride+.45*jump)
            self.add(leg,(0,-.63,0),(.645,1.25,.66),'172344','soft')
            self.add(leg,(0,-1.09,.07),(.66,.3,.86),'141324','soft')
        part((0,1.86,0),(1.39,1.48,.78),shirt)
        part((0,1.89,.402),(.045,1.26,.02),'121532')
        for s in (-1,1):
            arm=body@pose(s*1.01,2.39,0,-.51 if shot==2 and s==1 else 0,-1.71*min(1,u*1.72) if shot==2 and s==1 else -.08,s*(.09+(.41+.12*sin(4*t) if surge else .05)))
            if shot in (9,10,11):
                lift=1.8*jump if shot==10 else 1.58*sin(pi*u) if shot==11 else .06
                arm=body@pose(s*1.01,2.39,0,0,-s*.6*stride,s*(.14+lift))
            self.add(arm,(0,-.53,0),(.625,1.47,.76),shirt,'soft')
            for y in (-.65,-.83): self.add(arm,(0,y,0),(.635,.092,.77),'dddaf5','soft')
            self.add(arm,(0,-1.37,0),(.59,.36,.67),skin,'soft')
            self.link(body,(s*.39,2.53,.44),(0,2.04,.47),.025,'f2b753')
        part((0,2.01,.49),(.23,.33,.14),'ffb73c','gem',glow=1.24)
        part((0,2.01,.556),(.12,.19,.062),'6fffff','gem',glow=1.5)
        for i in range(3):
            part((0,2.52+.1*i,.02),(1.64-i*.04,.24,1.14),scarf,'soft',(0,.025,.055*(-1)**i))
        for j in range(12):
            q=j/11
            part((.36+q*(.51+.39*sin(t*3+q*3)),2.65-q*1.52,-.55-q*.52),(.47,.22,.135),scarf,'soft',(0,.3,-.28))
        body=body@pose(0,3.28,0,.1*sin(t*2),(.32*(1-u) if shot==5 else .06*sin(t*2))-.065)
        part((0,0,0),(1.41,1.29,1.28),skin)
        for s in (-1,1):
            part((s*.315,.014,.643),(.115,.203 if (t+.3)%3>.09 else .025,.043),'130f1b')
            if surge: part((s*.315,.018,.677),(.108,.171,.025),'ed77ff',glow=2.3)
            elif (t+.3)%3>.09: part((s*.315-.02,.072,.667),(.028,.032,.012),'ffffff')
            part((s*.326,.171,.666),(.37,.07,.041),'231626','soft',(0,0,s*.36))
        part((0,-.283,.646),(.255,.033+.087*mouth,.022),'4f2829')
        part((0,.565,-.04),(1.59,.6,1.56),'170f20')
        part((0,.18,-.56),(1.48,1.06,.31),'201524')
        for s in (-1,1): part((s*.689,.18,-.19),(.19,.88,1.03),'211525')
        for i in range(15):
            a=i*2*pi/15
            part((.64*cos(a),.71+.12*sin(7*a),.59*sin(a)),(.49,.98,.55),
                  ['190f22','28182e','231931'][i%3],'hair',(pi/2-a,.94+.34*sin(4*a),0))
        for i in range(6):
            part((-.695+i*.26,.49+.08*sin(i),.64),(.45,.79+.29*sin(i*3),.31),
                  ['160f21','21152d'][i%2],'hair',(0,2.49,.26*sin(i*2)-.21))

    def magic(self,t,u,shot):
        root=pose(0,2.7+.11*sin(t*3),-2,t*1.3)
        self.add(root,(0,0,0),(1.24,2.25,1.24),'33caff','gem',glow=-1)
        for i in range(8):
            a=i*pi/4
            v=(.62*cos(a+.31),.45,.62*sin(a+.31))
            for point in [(0,1.125,0),(.558*cos(a),-.315,.558*sin(a))]:
                self.link(root,v,point,.014,'7ceeff',2)
            self.link(root,(.558*cos(a),-.315,.558*sin(a)),(0,-1.125,0),.014,'7ceeff',2)
        r=random.Random(75)
        center=pose(0,2.82,.17 if shot in (4,5) else -2)
        for i in range(74):
            a=i*2.4+t*.8
            radius=r.uniform(1.5,3.3) if shot in (4,5) else r.uniform(.72,1.8)
            y=(r.random()*5+t*.91)%5-2.5
            k=r.uniform(.012,.055)
            dark=shot in (4,5) and i%4==0
            if shot in (4,5) and cos(a)>0 and abs(radius*sin(a))<1.42: continue
            if dark:k*=5
            self.add(center,(radius*sin(a),y,radius*cos(a)),(k,k*1.54,k),'382748' if dark else 'beeaff','box',(a,t,i),0 if dark else 1.6)
        if shot==3:
            for j in range(5):
                a=pi*2*j/5
                last=(0,0,-.64)
                for i in range(int(12*u)+1):
                    p=((i*.042)*cos(a)+.026*sin(i*13+j),i*.065*sin(a),-.65)
                    self.link(center,last,p,.023,'d3ffff',2)
                    last=p
        if shot<3: return
        for i in range(3 if shot==3 else 6):
            last=None
            for j in range(44):
                a=j*.115+t*2+i*1.75
                radius=(1.9 if shot in (4,5) else .86)+.16*sin(j*2+i+t*16)
                p=(radius*cos(a),radius*sin(a)+.083*sin(t*23+j),(.65 if shot==3 else -.72)+.28*sin(a*3+i))
                if last is not None:
                    self.link(center,last,p,.012,'9740ff' if shot in (4,5) else '33aaff',2.3)
                    if j%4:
                        self.link(center,last,p,.008,'eeeaff',1.8)
                last=p

SHOTS=['Praça flutuante','Retrato','O toque','Cristal','Despertar','Olhar final','A inventora','O guardião','Plateia','Travessia','Salto','Invocação']
LINES=['Todos esperavam um sinal.','Ninguém apostou em mim.','Toquei o cristal.','A cidade inteira tremeu.','O céu se abriu!','Agora é a minha vez.']

def _graphics_context(gl):
    """EGL sem X11 no Linux, inclusive em contêineres sem GPU."""
    import ctypes
    import os
    import sys

    if not sys.platform.startswith("linux"):
        return gl.create_standalone_context(require=330)
    if not os.path.exists("/dev/dri"):
        os.environ.setdefault("LIBGL_ALWAYS_SOFTWARE","1")
    os.environ.setdefault("EGL_PLATFORM","surfaceless")
    # Os nomes de execução funcionam sem os links dos pacotes de desenvolvimento.
    libraries={"libgl":"libGL.so.1","libegl":"libEGL.so.1"}
    for name in libraries.values():
        try:
            ctypes.CDLL(name)
        except OSError as exc:
            raise RuntimeError(
                f"Não foi possível carregar {name}. Confira se packages.txt está "
                "na raiz do projeto e se libgl1 e libegl1 foram instalados no servidor. "
                f"Detalhes: {exc}"
            ) from exc
    try:
        return gl.create_standalone_context(backend="egl",require=330,**libraries)
    except Exception as exc:
        raise RuntimeError(
            "Falha ao iniciar EGL sem tela. Confira libegl-mesa0 e libgl1-mesa-dri "
            f"no registro de instalação do Streamlit. Detalhes: {exc}"
        ) from exc


class Film:
    def __init__(self,w,h,quality=True):
        import moderngl as gl
        self.w,self.h=w,h
        ctx=_graphics_context(gl)
        self.ctx=ctx
        self.fb=ctx.simple_framebuffer((w,h),components=4)
        self.draw=self.fb
        if quality and ctx.max_samples>=4:
            try:self.draw=ctx.simple_framebuffer((w,h),components=4,samples=4)
            except gl.Error:self.draw=self.fb
        # Projeção ortográfica da luz, compartilhada pelas duas passagens.
        light=unit(np.array([-.51,.83,.55]))
        right=unit(np.cross([0,1,0],light))
        sun=np.eye(4)
        sun[:3,:3]=[right/12,np.cross(light,right)/12,-light/32]
        sun[:3,3]=-sun[:3,:3]@np.array([0,2,0])
        self.sun=sun.T.astype('f').tobytes()
        side=1536 if quality else 768
        self.depth=ctx.depth_texture((side,side))
        self.depth.repeat_x=self.depth.repeat_y=False
        self.shadow=ctx.framebuffer(depth_attachment=self.depth)
        self.draw.use()
        ctx.enable(gl.DEPTH_TEST)
        self.program=ctx.program(vertex_shader=VERT,fragment_shader=FRAG)
        self.objects={}
        self.town=Scene()
        self.town.city()
        self.sets={0:self.town}
        for kind in self.town.items:
            mesh=ctx.buffer(geometry(kind).tobytes())
            buf=ctx.buffer(reserve=80*8192)
            va=ctx.vertex_array(self.program,[(mesh,'3f 3f','point','normal'),(buf,'4f 4f 4f 4f 4f /i','a','b','c','d','material')])
            self.objects[kind]=buf,va
        sky=Image.new('RGB',(1,h))
        for j in range(h):
            k=min(1,j/h*1.74)
            sky.putpixel((0,j),(int(41+157*k),int(79+137*k),int(204+51*k)))
        self.sky=sky.resize((w,h))
        rng=random.Random(80)
        mist=Image.new("L",(180,320))
        d=ImageDraw.Draw(mist)
        for i in range(135):
            x,y=rng.choice([-20,110])+rng.randrange(84),rng.randrange(12,115)
            a=rng.randint(6,35)
            d.ellipse((x-a,y-a*.5,x+a,y+a*.5),rng.randint(55,170))
        self.sky.paste((255,226,233),mask=mist.filter(ImageFilter.GaussianBlur(4)).resize((w,h)))

    def close(self):
        self.ctx.release()

    def render(self,shot,t,u,mouth=0,shirt='18377e',scarf='c91632',theme=0):
        if theme not in self.sets:
            town=Scene()
            town.city(theme)
            self.sets[theme]=town
        self.town=self.sets[theme]
        world=Scene()
        world.hero(t,u,shot,mouth,shirt,scarf)
        world.magic(t,u,shot if shot<6 else 1)
        world.audience(t,u,shot,mouth)
        eye,target,angle=[
            ((2.65-.76*u,3.9+u*1.25,6.12),(0,2.48,-.85),69),
            ((1.01-u*.68,2.35,4.26-.46*u),(0,3.05,.2),55),
            ((-3.3+.25*u,3.07,.31-u*.63),(-.55,2.68,-1.08),62),
            ((1.07-1.9*u,2.95,-3.97),(0,2.7,-2),85),
            ((1.4-u*2,2.4,6.25-u*.78),(0,2.6,0),61),
            ((-.7+u*.97,2.06+.28*u,4.23-u*.64),(0,3.13,0),60),
            ((2.32+.32*u,2.19,-1.25-.53*u),(3.85,2.36,-4.76),54),
            ((-2.14-.31*u,2.09,-.91-.38*u),(-3.85,2.73,-4.76),60),
            ((1.65+u*.57,2.95,.55),(3.66,2.31,-4.55),89),
            ((1,2.4,5.8),(-1+2*u,1.75,0),64),
            ((1-u,1.55,5.9),(0,2.3,0),68),
            ((2-4*u,3.6,5.85),(0,1.94,0),75)
        ][shot]
        vp=camera(eye,target,angle)
        if self.w>self.h:vp[0]*=(9/16)**2
        pr=self.program
        pr['vp'].write(vp.T.astype('f').tobytes())
        pr['eye'].value=eye
        pr['source'].value=(0,3.18,1.16) if shot in (4,5) else (0,2.8,-2)
        pr['tint'].value=(.58,.045,1.) if shot in (4,5) else (.02,.62,1.)
        pr['power'].value=.23 if shot in (4,5) else .68
        pr['scene'].value=theme
        pr['sunlight'].write(self.sun)
        pr['atlas'].value=1
        batches=[]
        for kind,items in world.items.items():
            batch=self.town.items[kind]+items
            if not batch:continue
            buf,va=self.objects[kind]
            buf.write(np.asarray(batch,'f').tobytes())
            batches.append((va,len(batch)))
        self.shadow.use()
        self.shadow.clear(depth=1.)
        pr['depthOnly'].value=1
        pr['vp'].write(self.sun)
        for va,n in batches:va.render(instances=n)
        self.draw.use()
        self.draw.clear(0,0,0,0)
        pr['depthOnly'].value=0
        self.depth.use(1)
        pr['vp'].write(vp.T.astype('f').tobytes())
        for va,n in batches:va.render(instances=n)
        if self.draw is not self.fb:self.ctx.copy_framebuffer(self.fb,self.draw)
        im=Image.frombytes('RGBA',(self.w,self.h),self.fb.read(components=4,alignment=1)).transpose(Image.Transpose.FLIP_TOP_BOTTOM)
        if not hasattr(self,"skies"):self.skies={0:self.sky}
        if theme not in self.skies:
            colors=[(),('#51339a','#ffac67'),('#19217c','#76edff'),('#0b072d','#a731a9')][theme]
            ramp=Image.new("RGB",(1,2))
            ramp.putdata([tuple(int(255*a) for a in rgb(v[1:])) for v in colors])
            sky=ramp.resize((self.w,self.h),Image.Resampling.BILINEAR)
            d=ImageDraw.Draw(sky)
            rng=random.Random(731)
            for i in range(320):
                x=rng.randrange(self.w); y=rng.randrange(self.h//2)
                d.ellipse((x,y,x+i%2,y+i%2),fill='#e5edff')
            self.skies[theme]=sky
        back=self.skies[theme]
        out=ImageChops.add(im.convert("RGB"),Image.composite(Image.new("RGB",im.size),back,im.getchannel("A")))
        small=out.resize((self.w//5,self.h//5),Image.Resampling.BILINEAR)
        high=small.point([max(0,int((i-190)*1.48)) for i in range(256)]*3)
        bloom=high.filter(ImageFilter.GaussianBlur(self.w/110)).resize(out.size,Image.Resampling.BILINEAR)
        out=ImageChops.screen(out,bloom)
        if shot in (4,5):
            halo=Image.new('RGB',(self.w//3,self.h//3))
            draw=ImageDraw.Draw(halo)
            root=pose(0,.04*sin(3*t),.17,-.17+.18*u)@pose(0,3.28,0,.1*sin(t*2),(.32*(1-u) if shot==5 else .06*sin(t*2))-.065)
            for sign in (-1,1):
                a,b,_,z=vp@root@[sign*.315,.018,.69,1]
                x,y=(1+a/z)*self.w/6,(1-b/z)*self.h/6
                radius=self.w*.055
                for j in range(24,0,-1):
                    r=radius*j/24
                    col=int(219*(1-j/24)**2)
                    draw.ellipse((x-r,y-r,x+r,y+r),(col//2,col//15,col))
                draw.line((x-radius,y,x+radius,y),fill=(105,12,159),width=1)
            out=ImageChops.screen(out,halo.resize(out.size,Image.Resampling.BILINEAR))
        return out

@functools.lru_cache(4)
def shade(w,h):
    mask=Image.new('L',(90,160))
    for j in range(160):
        for i in range(90):
            d=((i-45)/52)**2+((j-74)/93)**2
            mask.putpixel((i,j),int(min(198,72*d**1.85+115*math.exp(-((j-131)/20)**2))))
    return mask.resize((w,h),Image.Resampling.BILINEAR)

def finish(img,text,u,shot):
    w,h=img.size
    img.paste((11,6,33),mask=shade(w,h))
    if shot in (3,4,5):
        layer=Image.new('RGB',(w//3,h//3))
        d=ImageDraw.Draw(layer)
        for i in range(5):
            a=i*1.256+u*1.5
            points=[]
            for j in range(48):
                q=a+.027*j
                r=.62+.08*sin(j*.34+u*7)+.035*sin(31*j+i+13*u)
                points.append((w/3*(.5+r*cos(q)),h/3*(.42+.58*r*sin(q))))
            d.line(points,fill=(43,159,255) if shot==3 else (139,44,255),width=4)
            d.line(points,fill=(235,208,255),width=1)
        rng=random.Random(73)
        for i in range(90):
            a=i*2.4
            r=.23+.51*((rng.random()+u*.84)%1)
            dx,dy=cos(a)*w/3,sin(a)*w/3
            x,y=w/6+r*dx,h*.14+r*dy
            k=.006+.085*rng.random()**4
            d.line((x,y,x+k*dx,y+k*dy),fill=(236,159,255) if i%3 else (255,224,134),width=1)
        layer=ImageChops.add(layer,layer.filter(ImageFilter.GaussianBlur(6)),scale=.84)
        img=ImageChops.screen(img,layer.resize(img.size,Image.Resampling.BILINEAR))
    if shot==3 and u>.88:
        img=Image.blend(img,Image.new('RGB',img.size,'#cfeeff'),.85*((u-.88)/.12)**2)
    if not text: return img
    if w>h:
        from cinema import lower
        return lower(img,text)
    d=ImageDraw.Draw(img)
    words=text.strip().upper().split()
    if not words:return img
    split=min(range(1,len(words)),key=lambda i:abs(len(' '.join(words[:i]))-len(' '.join(words[i:]))),default=1)
    lines=[' '.join(words[:split]),' '.join(words[split:])]
    for i,line in enumerate(lines):
        if not line:continue
        size=int(w*(.085+.011*i))
        while size>10:
            try: f=ImageFont.truetype('LiberationSans-BoldItalic.ttf',size)
            except OSError:
                try: f=ImageFont.truetype('DejaVuSans-Bold.ttf',size)
                except OSError:f=ImageFont.load_default(size=size)
            if d.textlength(line,font=f)<w*.88:break
            size-=2
        col='white' if i==0 else ('#ff4827' if shot==5 else '#ffcf27')
        d.text((w*.494,h*(.772+i*.056)),line,font=f,anchor='mm',fill=col,
               stroke_width=max(2,w//145),stroke_fill='#0e0617')
    return img
