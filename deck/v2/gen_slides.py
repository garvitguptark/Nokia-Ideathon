import json, sys, os
from xml.sax.saxutils import escape as esc
OUT = sys.argv[1]
BG='#0B1F33'; BG2='#12304D'; PRI='#7FB8E6'; ACC='#FF7A1A'; CY='#2CE0F0'; TX='#E8F1FA'; TX2='#9DB4CB'; DIV='#2A4B6B'
SERIF='Cambria, serif'; SANS='Arial, sans-serif'; MONO='Consolas, monospace'

import textwrap
def wrap(t,n): return textwrap.wrap(t,n)
def T(x,y,lines,size=20,fam=SANS,fill=TX,weight=None,anchor=None,lh=1.3,italic=False,ls=None):
    if isinstance(lines,str): lines=[lines]
    a=f' font-family="{fam}" font-size="{size}" fill="{fill}"'
    if weight: a+=f' font-weight="{weight}"'
    if anchor: a+=f' text-anchor="{anchor}"'
    if italic: a+=' font-style="italic"'
    if ls is not None: a+=f' letter-spacing="{ls}"'
    s=f'<text x="{x}" y="{y}"{a}>'
    for i,l in enumerate(lines):
        if isinstance(l,tuple):  # runs
            inner=''.join(f'<tspan fill="{c}"{" font-weight=\"bold\"" if b else ""}>{esc(t)}</tspan>' for t,c,b in l)
        else: inner=esc(l)
        s+=f'<tspan x="{x}" dy="{0 if i==0 else round(size*lh,1)}">{inner}</tspan>' if i else f'<tspan x="{x}">{inner}</tspan>'
    return s+'</text>'

def G(id,b,*kids,role=None):
    r=f' data-pptx-role="{role}"' if role else ''
    return f'<g id="{id}" data-pptx-bounds="{b[0]} {b[1]} {b[2]} {b[3]}"{r}>'+''.join(kids)+'</g>'

def icon(name,x,y,s=32,fill=PRI):
    return f'<use data-icon="tabler-outline/{name}" x="{x}" y="{y}" width="{s}" height="{s}" fill="{fill}" stroke-width="2"/>'

def R(x,y,w,h,fill='none',stroke=None,sw=1,rx=0,fo=None,dash=None,filt=None):
    s=f'<rect x="{x}" y="{y}" width="{w}" height="{h}" fill="{fill}"'
    if fo is not None: s+=f' fill-opacity="{fo}"'
    if stroke: s+=f' stroke="{stroke}" stroke-width="{sw}"'
    if dash: s+=f' stroke-dasharray="{dash}"'
    if rx: s+=f' rx="{rx}" ry="{rx}"'
    if filt: s+=f' filter="url(#{filt})"'
    return s+'/>'

def L(x1,y1,x2,y2,c=DIV,w=1,dash=None):
    return f'<line x1="{x1}" y1="{y1}" x2="{x2}" y2="{y2}" stroke="{c}" stroke-width="{w}"'+(f' stroke-dasharray="{dash}"' if dash else '')+'/>'

def P(d,fill='none',stroke=None,sw=1,fo=None,dash=None):
    s=f'<path d="{d}" fill="{fill}"'
    if fo is not None: s+=f' fill-opacity="{fo}"'
    if stroke: s+=f' stroke="{stroke}" stroke-width="{sw}" stroke-linejoin="round" stroke-linecap="round"'
    if dash: s+=f' stroke-dasharray="{dash}"'
    return s+'/>'

def C(cx,cy,r,fill='none',stroke=None,sw=1,fo=None,so=None):
    s=f'<circle cx="{cx}" cy="{cy}" r="{r}" fill="{fill}"'
    if fo is not None: s+=f' fill-opacity="{fo}"'
    if stroke: s+=f' stroke="{stroke}" stroke-width="{sw}"'
    if so is not None: s+=f' stroke-opacity="{so}"'
    return s+'/>'

DEFS=f'''<defs>
<pattern id="grid" data-pptx-pattern="smGrid" patternUnits="userSpaceOnUse" width="32" height="32"><rect width="32" height="32" fill="{BG}"/><path d="M 32 0 L 0 0 L 0 32" fill="none" stroke="#163A5C" stroke-width="1"/></pattern>
<filter id="glow"><feDropShadow dx="0" dy="0" stdDeviation="4" flood-color="{CY}" flood-opacity="0.9"/></filter>
<filter id="glowO"><feDropShadow dx="0" dy="0" stdDeviation="5" flood-color="{ACC}" flood-opacity="0.8"/></filter>
</defs>'''

def page(n,role,body,title=None,kicker=None,stand=None,chrome=True):
    s=f'<svg xmlns="http://www.w3.org/2000/svg" xmlns:xlink="http://www.w3.org/1999/xlink" viewBox="0 0 1280 720" width="1280" height="720" data-pptx-page-role="{role}">'
    s+=DEFS
    s+=f'<rect id="bg" x="0" y="0" width="1280" height="720" fill="url(#grid)" data-pptx-role="background"/>'
    if kicker: s+=G('kicker',(64,46,900,28),T(64,64,kicker,15,MONO,CY,ls=2))
    if title: s+=G('title',(64,80,1152,58),T(64,118,title,36,SERIF,TX))
    if stand: s+=G('standfirst',(64,138,1152,30),T(64,162,stand,20,SANS,TX2))
    if chrome:
        s+=G('footer',(64,672,1152,36),L(64,676,1216,676,DIV),
             T(64,700,'TUNNELLIFELINE  ·  TEAM BACKSCATTER  ·  NOKIA IDEATHON 2026',12,MONO,TX2,ls=1),
             T(1216,700,f'SHEET {n:02d} / 12',12,MONO,TX2,anchor='end',ls=1),role='footer')
    return s+body+'</svg>'

def worker(x,floor,h=46,c=TX):
    hd=floor-h
    return (C(x,hd+6,6,stroke=c,sw=2)+P(f'M {x} {hd+12} L {x} {floor-18}',stroke=c,sw=2)+
            P(f'M {x} {floor-18} L {x-7} {floor} M {x} {floor-18} L {x+7} {floor}',stroke=c,sw=2)+
            P(f'M {x-10} {hd+22} L {x} {hd+16} L {x+10} {hd+22}',stroke=c,sw=2)+
            P(f'M {x-7} {hd+2} L {x+7} {hd+2}',stroke=ACC,sw=3))

def tunnel(x0,y0,w,h,idp,dim='412 m',labels=True):
    # bore from portal px to right edge
    px=x0+int(w*0.14); top=y0+int(h*0.28); floor=y0+int(h*0.80); right=x0+w
    c0=x0+int(w*0.62); c1=x0+int(w*0.70); pipe=floor-14
    k=[]
    # ground surface & rock hatch
    k.append(P(f'M {x0} {y0+int(h*0.12)} L {px} {y0+int(h*0.12)} L {px+60} {y0+4} L {right} {y0+4}',stroke=PRI,sw=1.5))
    # bore outline
    k.append(P(f'M {px} {floor} L {px} {top+20} Q {px} {top} {px+20} {top} L {right} {top}',stroke=PRI,sw=2))
    k.append(L(px,floor,right,floor,PRI,2))
    k.append(L(x0,floor,px,floor,PRI,1.5))
    # tunnel lights (lit before collapse, dead after)
    for lx in range(px+50,right-10,70):
        lit = lx<c0
        k.append(C(lx,top+10,4,fill=('#FFD27A' if lit else DIV)))
    # interrogator box outside portal
    bx=x0; bw=int(w*0.11)
    k.append(R(bx,floor-58,bw,46,BG2,PRI,1.5,rx=4))
    k.append(T(bx+bw//2,floor-38,'DAS +',12,MONO,TX,anchor='middle'))
    k.append(T(bx+bw//2,floor-22,'EDGE AI',12,MONO,TX,anchor='middle'))
    # pipe
    k.append(R(px-20,pipe,right-px+20-6,8,BG2,TX2,1))
    # fibre (glowing) — runs from box to the collapse, then continues faint beyond
    k.append(R(bx+bw,pipe-7,c0-bx-bw,3,CY,filt='glow'))
    k.append(R(c1,pipe-7,right-c1-8,3,CY,fo=0.55))
    # rubble
    rb=f'M {c0-10} {floor} L {c0} {top+10} L {c0+25} {top+4} L {c0+40} {top+30} L {c1-6} {top+12} L {c1+12} {floor} Z'
    k.append(P(rb,fill='#3A4E63',stroke=TX2,sw=1))
    for d in [f'M {c0+10} {top+20} L {c0+22} {top+48} L {c0+14} {top+70}',
              f'M {c0+38} {top+34} L {c0+30} {top+60} L {c0+44} {floor-30}',
              f'M {c0+4} {floor-24} L {c0+20} {floor-40}']:
        k.append(P(d,stroke=ACC,sw=2))
    # crack in roof above collapse
    k.append(P(f'M {c0+20} {top} L {c0+30} {top-18} L {c0+22} {top-34} L {c0+36} {y0+14}',stroke=ACC,sw=1.5,dash='4,4'))
    # workers beyond
    ws=[c1+int(w*0.05),c1+int(w*0.10),c1+int(w*0.15)]
    for wx in ws: k.append(worker(wx,floor))
    # knock rings near first worker on pipe
    kx=ws[0]-14
    for r,o in [(10,0.9),(20,0.6),(30,0.35)]:
        k.append(C(kx,pipe+4,r,stroke=ACC,sw=1.5,so=o))
    # dimension line
    dy=floor+22
    k.append(L(px,dy-6,px,dy+6,TX2,1)); k.append(L(c0,dy-6,c0,dy+6,TX2,1))
    k.append(L(px,dy,c0,dy,TX2,1))
    k.append(R((px+c0)//2-72,dy-10,144,20,BG))
    k.append(T((px+c0)//2,dy+5,dim+' FROM PORTAL',12,MONO,ACC,anchor='middle'))
    out=[G(idp+'-drawing',(x0,y0,w,floor+36-y0),*k)]
    if labels:
        lab=[]
        lx=px+int(w*0.18)
        lab.append(L(lx,pipe-6,lx,top+44,TX2,1,'2,2'))
        lab.append(T(lx+6,top+40,'COMMS FIBRE ON UTILITY PIPE',12,MONO,CY))
        lab.append(L(c0+20,top-4,c0+20,y0+30,TX2,1,'2,2') if False else '')
        lab.append(T(c0-8,top-14,'COLLAPSE FACE',12,MONO,ACC,anchor='end'))
        lab.append(T(ws[0]-20,top+30,'TRAPPED CREW · KNOCK CODE',12,MONO,TX))
        out.append(G(idp+'-labels',(px,top-26,right-px,70),*lab))
    return ''.join(out)

pages={}
def card(id,x,y,w,h,*kids,fill=BG2):
    return G(id,(x,y,w,h),R(x,y,w,h,fill,DIV,1,fo=0.9),*kids)

# ---------- P01 cover
b=G('cover-title',(64,90,820,118),T(64,170,'TunnelLifeline',84,SERIF,TX))
b+=G('cover-hook',(64,200,820,74),T(64,228,['The fibre already inside every tunnel','can save the people trapped in it.'],26,SERIF,CY,italic=True))
b+=G('cover-standfirst',(64,292,800,50),T(64,310,['Distributed Acoustic Sensing + edge AI turns a tunnel’s communication fibre','into a collapse-warning, collapse-locating and survivor-communication system.'],18,SANS,TX2))
b+=G('title-block',(912,48,304,120),R(912,48,304,120,BG,PRI,1),L(912,80,1216,80,PRI,1),L(912,136,1216,136,PRI,1),
     T(924,69,'TEAM BACKSCATTER',15,MONO,TX,ls=1),
     T(924,102,['SRM Institute of Science and Technology','Kattankulathur · Dept. of ECE'],13,SANS,TX2,lh=1.35),
     T(924,157,'FIBRE SENSING + AI · SHEET 01/12',12,MONO,TX2))
b+=tunnel(64,380,1152,300,'cover')
pages['01_cover']=page(1,'cover',b,kicker='NOKIA IDEATHON 2026  ·  FIBRE SENSING + AI',chrome=False)

# ---------- P02
b=''
facts=[('41','workers trapped','Silkyara tunnel, Uttarakhand','NOV 2023',ACC),
       ('17','days underground','before all 41 were brought out','SILKYARA',PRI),
       ('8','workers trapped','SLBC tunnel, Telangana','FEB 2025',PRI)]
for i,(num,lab,src,dt,c) in enumerate(facts):
    x=64+i*392; tx=x+len(num)*50+18
    b+=G(f'fact-{i+1}',(x,196,360,130),T(x,290,num,96,SERIF,c),T(tx,246,lab,22,SANS,TX,weight='bold'),
         T(tx,272,src,16,SANS,TX2),T(tx,294,dt,13,MONO,TX2,ls=1),L(x,320,x+350,320,DIV))
gaps=[('eye-off','No warning','The roof gives way without an alarm. Nobody is told to get out in time.'),
      ('map-pin','No location','Rescuers cannot tell exactly where it fell, or how many people are behind it.'),
      ('volume-off','No voice','Radios die in rock. At Silkyara, all contact depended on one 4-inch pipe.')]
b+=G('gaps-label',(64,356,600,24),T(64,374,'THE SAME THREE GAPS, BOTH TIMES',15,MONO,ACC,ls=2))
for i,(ic,h,t) in enumerate(gaps):
    x=64+i*392
    b+=card(f'gap-{i+1}',x,396,360,252,icon(ic,x+28,420,40,ACC),T(x+28,500,h,28,SERIF,TX),T(x+28,540,wrap(t,32),19,SANS,TX2,lh=1.4))
pages['02_rescuers_blind']=page(2,'content',b,'When a tunnel collapses, rescuers work blind','01 · THE STAKES',
    'Two Indian tunnel collapses in two years exposed the same three gaps.')

# ---------- P03 breathing
b=G('questions',(64,200,1152,190),T(64,262,'“Where is the collapse?”',56,SERIF,TX),T(64,350,'“Is anyone alive behind it?”',56,SERIF,TX))
b+=G('answer-rule',(64,410,120,4),R(64,410,120,4,ACC))
b+=G('answer',(64,440,1100,92),T(64,476,'TunnelLifeline answers both within seconds —',28,SANS,CY),
     T(64,514,'from one box outside the tunnel, using fibre that is already there.',28,SANS,TX))
b+=G('today-note',(64,570,800,24),T(64,588,'TODAY THESE ANSWERS TAKE HOURS, SOMETIMES DAYS.',15,MONO,TX2,ls=2))
pages['03_two_questions']=page(3,'content',b,'Every rescue starts with two questions','01 · THE STAKES')

# ---------- P04 three jobs
b=''
b+=G('lifeline',(64,214,1152,40),R(140,232,1000,3,CY,filt='glow'),
     *[C(140+i*500,233,9,BG,CY,2) for i in range(3)])
jobs=[('bell-ringing','BEFORE','Warn','Hears micro-cracking in the rock. A rising crack rate triggers evacuation before the roof falls.',PRI),
      ('map-pin','DURING','Locate','Pinpoints the collapse to about 10 m within seconds, so rescue starts at the right spot.',PRI),
      ('ear','AFTER','Listen','Trapped workers knock a code on pipe or rock. The AI reads it: “4 alive, need water”.',ACC)]
for i,(ic,when,h,t,c) in enumerate(jobs):
    x=64+i*392
    b+=card(f'job-{i+1}',x,272,360,320,icon(ic,x+28,300,44,c),T(x+88,316,when,15,MONO,c,ls=2),
            T(x+88,362,h,36,SERIF,TX),L(x+28,386,x+332,386,DIV),T(x+28,422,wrap(t,31),20,SANS,TX2,lh=1.45))
b+=G('new-tag',(946,600,270,24),T(1216,618,'THE THIRD JOB IS THE NEW ONE',13,MONO,ACC,anchor='end',ls=1))
b+=G('no-power',(64,600,870,60),T(64,632,[( ('No powered devices inside the tunnel — ',TX,True),('only the fibre already laid for communications.',TX2,False) )],20,SANS,TX))
pages['04_three_jobs']=page(4,'content',b,'One fibre does three jobs across a tunnel’s life','02 · THE IDEA',
    'Warn before a collapse, locate it during, and listen to survivors after.')

# ---------- P05 how it works
b=tunnel(64,196,1152,270,'how')
steps=[('1','Laser pulses run down the fibre. Every metre reflects a little light back (Rayleigh backscatter).'),
       ('2','A crack, collapse or knock shakes the fibre and changes that echo at an exact distance.'),
       ('3','Edge AI names the event and where it is, then alerts the site office and rescuers.')]
for i,(n,t) in enumerate(steps):
    x=64+i*392
    b+=G(f'step-{n}',(x,500,360,150),C(x+22,524,22,BG,CY,2),T(x+22,532,n,22,SERIF,CY,anchor='middle'),
         T(x+60,528,wrap(t,30),19,SANS,TX,lh=1.4))
pages['05_how_it_works']=page(5,'content',b,'Every metre of the cable becomes a microphone','02 · THE IDEA',
    'Distributed Acoustic Sensing reads vibration along the whole fibre from one box outside the tunnel.')

# ---------- P06 survive
rs=[('cpu','Brains stay outside','The interrogator and AI sit at the portal, never under the rubble.'),
    ('route','Fibre rides on the pipe','At Silkyara the pipe survived. Knocks on steel carry a long way.'),
    ('link','Even a cut fibre helps','The exact break point marks the collapse face for the rescuers.'),
    ('ear','The intact fibre keeps listening','Knocks travel through rock and pipe to the fibre at the debris.')]
b=''
for i,(ic,h,t) in enumerate(rs):
    x=64+(i%2)*584; y=200+(i//2)*226
    b+=card(f'reason-{i+1}',x,y,568,206,T(x+28,y+48,f'0{i+1}',15,MONO,CY,ls=2),icon(ic,x+500,y+24,40,PRI),
            T(x+28,y+92,h,28,SERIF,TX),T(x+28,y+134,wrap(t,48),20,SANS,TX2,lh=1.45))
pages['06_built_to_survive']=page(6,'content',b,'The system keeps working after the roof falls','02 · THE IDEA',
    'The electronics stay outside, and the fibre rides on the pipe that survives.')

# ---------- P07 knock code
def knocks(x,y,groups,fast=False):
    s=''; cx=x
    for g in groups:
        for _ in range(g):
            s+=C(cx,y,7 if not fast else 6,ACC); cx+= 18 if not fast else 13
        cx+=16
    return s
codes=[([1,1,1,1],'N knocks','N people alive  (4 knocks = 4 alive)'),
       ([3,3,3],'3 · 3 · 3','Injured — need medical help'),
       ([2,2],'2 · 2','Need air or water'),
       ([5],'5 fast','We hear you')]
b=G('code-card',(64,196,600,420),R(64,196,600,420,BG2,ACC,1.5,fo=0.9),
    T(92,234,'KNOCK CODE CARD',15,MONO,ACC,ls=2),L(92,252,636,252,DIV))
for i,(g,lab,mean) in enumerate(codes):
    y=300+i*78
    b+=G(f'code-{i+1}',(92,y-30,544,64),knocks(100,y-6,[1]*4 if i==0 else g,fast=(i==3)),
         T(92,y+26,lab,14,MONO,TX2),T(330,y+2,wrap(mean,26),20,SANS,TX),L(92,y+42,636,y+42,DIV) if i<3 else '')
ai=['Separates human knocks from drilling, blasting and rockfall',
    'Groups knocks by rhythm, so the count is reliable',
    'Confirms only when the message repeats — no false hope',
    'Rescuers reply by hammering back on the pipe']
b+=G('ai-label',(712,196,504,24),T(712,214,'WHAT THE AI DOES',15,MONO,CY,ls=2))
for i,t in enumerate(ai):
    y=244+i*86
    b+=G(f'ai-{i+1}',(712,y,504,72),icon('check',712,y,28,CY),T(756,y+22,wrap(t,38),20,SANS,TX,lh=1.4))
b+=G('drill-note',(64,628,1152,30),T(64,650,'The card goes up at every work face and into safety induction — like a fire drill.',18,SANS,TX2,italic=True))
pages['07_knock_code']=page(7,'content',b,'Trapped workers talk by knocking — no device, no battery','02 · THE IDEA',
    'A simple knock code, decoded by AI, turns any spanner and pipe into a radio.')

# ---------- P08 AI
stg=[('Raw fibre signal','vibration vs distance'),('Spectrogram','time × frequency'),('Lightweight CNN','on the edge box'),('Event + location','what, where, how sure')]
b=''
for i,(h,s) in enumerate(stg):
    x=64+i*292; w=256
    b+=G(f'stage-{i+1}',(x,196,w,96),R(x,196,w,96,BG2,ACC if i==3 else PRI,1.5,rx=6),T(x+20,236,h,22,SERIF,TX),T(x+20,266,s,15,MONO,TX2))
    if i<3: b+=G(f'arrow-{i+1}',(x+w+4,236,28,16),P(f'M {x+w+6} 244 L {x+w+30} 244 M {x+w+22} 237 L {x+w+30} 244 L {x+w+22} 251',stroke=CY,sw=2))
outs=[('WARN','Crack rate rising','Amber, then red: evacuate.',PRI),
      ('LOCATE','Burst or signal break','“Collapse at 412 m from the portal.”',ACC),
      ('DECODE','Knock sequence','“3 alive · need medical help.”',CY)]
for i,(k,h,t,c) in enumerate(outs):
    x=64+i*392
    b+=card(f'out-{i+1}',x,324,360,180,R(x,324,6,180,c),T(x+28,360,k,15,MONO,c,ls=2),T(x+28,396,h,24,SERIF,TX),T(x+28,436,wrap(t,30),20,SANS,TX2,lh=1.4))
cls=['rock crack','machinery','blasting','vehicle','footsteps','human knock']
b+=G('classes-label',(64,530,300,20),T(64,546,'EVENT CLASSES IT LEARNS',13,MONO,TX2,ls=2))
xx=64; kids=[]
for c in cls:
    w=len(c)*10+36
    kids+= [R(xx,562,w,36,'none',ACC if c=='human knock' else DIV,1.2,rx=18),T(xx+w//2,586,c,17,SANS,ACC if c=='human knock' else TX,anchor='middle')]
    xx+=w+12
b+=G('classes',(64,562,xx-64,36),*kids)
b+=G('offline',(64,618,1152,30),icon('plug',64,616,26,PRI),T(100,638,'Runs offline at the portal — keeps working if the network is down.',19,SANS,TX))
pages['08_the_ai']=page(8,'content',b,'A small on-site model turns vibration into decisions','02 · THE IDEA',
    'The AI runs at the tunnel portal and produces three kinds of event: warn, locate and decode.')

# ---------- P09 table
cols=['Capability','Geophones','Radio','CCTV','TunnelLifeline']
rows=[['Early warning','Partly','No','No','Yes'],
      ['Locates the collapse','Partly','No','Partly','Yes'],
      ['Talks to survivors','Partly','Partly','No','Yes'],
      ['Survives the collapse','No','No','No','Yes'],
      ['Powered devices inside','Many','Many','Many','None']]
cw=[330,190,190,190,252]; tx0=64; ty0=190; hh=44; rh=46
def cc(v,j):
    if j==4: return CY
    return {'Partly':PRI,'No':'#6F87A0','Many':'#6F87A0'}.get(v,TX)
fb=[]
fb.append(R(tx0+sum(cw[:4]),ty0,cw[4],hh+rh*5,ACC,fo=0.10))
fb.append(L(tx0,ty0+hh,tx0+sum(cw),ty0+hh,PRI,1.5))
for j,c in enumerate(cols):
    x=tx0+sum(cw[:j])
    fb.append(T(x+16 if j==0 else x+cw[j]//2,ty0+29,c,17,MONO if j<4 else MONO,ACC if j==4 else TX2,weight='bold' if j==4 else None,anchor=None if j==0 else 'middle'))
for i,r in enumerate(rows):
    y=ty0+hh+i*rh
    if i: fb.append(L(tx0,y,tx0+sum(cw),y,DIV,1))
    for j,v in enumerate(r):
        x=tx0+sum(cw[:j])
        fb.append(T(x+16 if j==0 else x+cw[j]//2,y+30,v,19,SANS,TX if j==0 else cc(v,j),weight='bold' if j==4 else None,anchor=None if j==0 else 'middle'))
fb.append(L(tx0,ty0+hh+rh*5,tx0+sum(cw),ty0+hh+rh*5,PRI,1.5))
def cell(v,j,hdr=False):
    d={'text':v,'align':'l' if j==0 else 'ctr','color':(ACC if (hdr and j==4) else TX2) if hdr else (TX if j==0 else cc(v,j))}
    if j==4: d['bold']=True; d['fill']=ACC; d['fill_opacity']=0.10
    if hdr: d['font_size']=17
    return d
bd={'style':'solid','color':DIV,'width':1}
meta={'schema':'ppt-master.semantic-table.v2','name':'feature-matrix','x':tx0,'y':ty0,'width':sum(cw),'height':hh+rh*5,
      'column_widths':cw,'row_heights':[hh]+[rh]*5,
      'style':{'header_font_size':17,'body_fill':BG,'header_fill':BG,'header_text':TX2,'body_text':TX,'valign':'middle'},
      'defaults':{'cell':{'font_size':19,'borders':{'left':{'style':'none'},'right':{'style':'none'},'top':bd,'bottom':bd}}},
      'columns':[cell(c,j,True) for j,c in enumerate(cols)],
      'rows':[[cell(v,j) for j,v in enumerate(r)] for r in rows]}
b=f'<g id="feature-matrix" data-pptx-replace-with="table" data-pptx-bounds="{tx0} {ty0} {sum(cw)} {hh+rh*5}"><metadata type="application/json">{esc(json.dumps(meta,ensure_ascii=False))}</metadata>'+''.join(fb)+'</g>'
b+=card('prior-art',64,500,560,160,T(92,534,'ALREADY EXISTS',15,MONO,TX2,ls=2),
        T(92,568,['· Fibre sensing for micro-seismics in mines','· Knock-based miner location (research)','· Gajraj: rail fibre that detects elephants'],19,SANS,TX2,lh=1.45))
b+=card('whats-new',656,500,560,160,R(656,500,6,160,ACC),T(684,534,'WHAT’S NEW',15,MONO,ACC,ls=2),
        T(684,568,['· One fibre that warns, locates and listens','· A simple knock code anyone can use','· A pipe-coupled design built to survive'],19,SANS,TX,lh=1.45))
pages['09_why_new']=page(9,'content',b,'No existing approach warns, locates and listens','03 · THE CASE',
    'The pieces exist. Nobody combines all three on one passive fibre.')

# ---------- P10 prototype
parts=[('1550 nm laser','fibre-coupled'),('1 km fibre spool','+ couplers, dual Mach-Zehnder'),('Photodetector','+ fast ADC'),('Raspberry Pi 5','runs the AI')]
b=''
for i,(h,s) in enumerate(parts):
    x=64+i*230; w=200
    b+=G(f'part-{i+1}',(x,196,w,92),R(x,196,w,92,BG2,PRI,1.5,rx=6),T(x+16,232,h,19,SANS,TX,weight='bold'),T(x+16,258,wrap(s,20),14,MONO,TX2,lh=1.3))
    if i<3: b+=G(f'link-{i+1}',(x+w,240,30,4),R(x+w+2,241,26,3,CY,filt='glow'))
b+=G('test-rig',(64,300,890,26),T(64,318,'Under test: steel pipe + rock blocks, knocked by hand and tools.',17,SANS,TX2,italic=True))
b+=G('cost',(984,196,232,130),R(984,196,232,130,BG,ACC,1.5,rx=6),T(1100,252,'₹20–25k',38,SERIF,ACC,anchor='middle'),
     T(1100,282,'ESTIMATED RIG COST',12,MONO,TX2,anchor='middle',ls=1),T(1100,306,'at scale: commercial φ-OTDR',13,SANS,TX2,anchor='middle'))
wk=[('WEEK 1','Build','Fibre on a steel pipe and rock blocks; first knock signals.'),
    ('WEEK 2','Record','Dataset of knocks, drilling, hammering and footsteps.'),
    ('WEEK 3','Train','CNN + knock decoder; tune out false alarms.'),
    ('WEEK 4','Demo','Knock a code → dashboard shows “3 alive · medical · 230 m”.')]
b+=G('timeline',(64,366,1152,4),L(64,368,1216,368,DIV,2))
for i,(w,h,t) in enumerate(wk):
    x=64+i*296
    c=ACC if i==3 else CY
    b+=G(f'week-{i+1}',(x,356,272,290),C(x+10,368,8,BG,c,2),T(x,412,w,14,MONO,c,ls=2),T(x,450,h,28,SERIF,TX),T(x,490,wrap(t,27),19,SANS,TX2,lh=1.45))
pages['10_prototype']=page(10,'content',b,'A ₹20–25k lab rig can prove it in four weeks','03 · THE CASE',
    'Off-the-shelf parts and a four-week plan end in a live knock-to-dashboard demo.')

# ---------- P11 impact + team
places=[('road','Road'),('train','Rail'),('building-tunnel','Metro'),('droplet','Hydro & irrigation'),('mountain','Mines'),('plug','Utility tunnels')]
kids=[T(64,198,'WHERE IT GOES',13,MONO,TX2,ls=2)]
for i,(ic,t) in enumerate(places):
    x=64+(i%2)*200; y=216+(i//2)*46
    kids+=[icon(ic,x,y,26,PRI),T(x+36,y+20,t,18,SANS,TX)]
b=G('places',(64,184,400,170),*kids)
b+=G('stats',(488,184,300,190),T(488,198,'SCALE',13,MONO,TX2,ls=2),T(488,262,'~40 km',56,SERIF,CY),T(488,296,'of fibre per interrogator',15,SANS,TX2),
     T(488,340,'1 cable',36,SERIF,TX),T(488,364,'for warning, location and rescue',15,SANS,TX2))
b+=card('fiberguard',812,184,404,170,R(812,184,6,170,ACC),T(838,214,'SAME BOX, MORE USES',13,MONO,ACC,ls=2),
        T(838,246,wrap('Stays on as permanent tunnel-health monitoring.',38),17,SANS,TX,lh=1.35),
        T(838,292,wrap('On telecom routes it becomes FiberGuard: catching digging before a fibre cut, for Nokia’s operator customers.',40),15,SANS,TX2,lh=1.35))
b+=G('team-label',(64,388,1152,24),T(64,404,'TEAM BACKSCATTER  ·  SRM IST KATTANKULATHUR  ·  DEPT. OF ECE',15,MONO,CY,ls=2),L(64,418,1216,418,DIV))
team=[('Garvit Gupta','RA2411004010487','Team lead · system & AI'),('Venkat Karthik','RA2411004010437','Optics & hardware'),('Naman Gautam','RA2411004010454','Signal processing & dashboard')]
for i,(n,r,role) in enumerate(team):
    x=64+i*392
    b+=card(f'member-{i+1}',x,436,360,150,icon('helmet',x+24,460,34,ACC if i==0 else PRI),T(x+72,484,n,26,SERIF,TX),
            T(x+24,530,r,15,MONO,TX2,ls=1),T(x+24,560,role,18,SANS,TX2))
b+=G('contact',(64,604,1152,30),T(64,626,'Team lead: garvit.gupta.rk@gmail.com',17,MONO,TX2))
pages['11_impact_team']=page(11,'content',b,'Every tunnel already needs a fibre. Let’s make it a lifeline.','03 · THE CASE')

# ---------- P12 thank you
b=G('ty-fibre',(64,330,1152,90),R(64,374,980,3,CY,filt='glow'),C(1044,375,7,ACC),
    *[C(1044,375,r,stroke=ACC,sw=1.5,so=o) for r,o in [(18,0.9),(32,0.6),(46,0.35)]])
b+=G('ty-title',(64,170,900,124),T(64,256,'Thank you',96,SERIF,TX))
b+=G('ty-line',(64,446,1000,40),T(64,476,'Every tunnel already needs a fibre. Let’s make it a lifeline.',26,SERIF,CY,italic=True))
b+=G('ty-questions',(64,520,700,30),T(64,544,'We’d be glad to take your questions.',20,SANS,TX2))
b+=G('ty-contact',(64,580,1152,60),T(64,600,'TEAM BACKSCATTER  ·  GARVIT GUPTA · VENKAT KARTHIK · NAMAN GAUTAM',13,MONO,TX2,ls=1),
     T(64,628,'garvit.gupta.rk@gmail.com  ·  SRM IST Kattankulathur, Dept. of ECE',15,MONO,TX))
pages['12_thank_you']=page(12,'ending',b,kicker='TUNNELLIFELINE  ·  NOKIA IDEATHON 2026')

os.makedirs(OUT,exist_ok=True)
for k,v in pages.items():
    open(os.path.join(OUT,k+'.svg'),'w').write(v)
print(len(pages))
