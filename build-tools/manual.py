# Builds the branded manual PDF from the online manual's text (manual.md)
import markdown,re,io,base64,math,sys
from playwright.sync_api import sync_playwright
from pypdf import PdfReader,PdfWriter
sys.path.insert(0,'/tmp')
from brand import bridge,bridge_bg,wave_bg,river,NAVY,BR
MD=open('/tmp/man/manual.md',encoding='utf8').read(); logo=open('/tmp/g/logo.txt').read(); G='file:///tmp/g/'; M='file:///tmp/man/'

ver=re.search(r'Version (\d+\.\d+\.\d+)',MD)[1]; date='December 29, 2026' if 'Dec 29, 2026' in MD else re.search(r'· ([A-Z][a-z]+ \d+, \d+)',MD)[1]
pt=lambda y,a:' '.join(f'{"M" if x==0 else "L"}{x} {y+a*math.sin(x/13):.1f}' for x in range(0,817,3))
sea=f'<svg class="sea" viewBox="0 0 816 72" preserveAspectRatio="none"><path d="{pt(9,6)} L816 72 L0 72Z" fill="#25a9e0"/><path d="{pt(22,6)}" fill="none" stroke="#fff" stroke-width="3"/></svg>'
FONT='Inter,"Segoe UI",system-ui,sans-serif'
# ---- the text
MD=MD[MD.index('## 1. '):].replace('\\|','&#124;')
MD=re.sub(r'(?m)^(?:[^\n]*\\\n){5,}[^\n]*\n','@@DIAGRAM@@\n',MD) if 'Service Dashboard · Screen 3' in MD else MD
MD=re.sub(r'(?m)^The dashboard controls three things, and vMix feeds.*\n','',MD)
MD=re.sub(r'(?m)^[*_]?\*?(?:Image|Diagram): .*\n','',MD)
secs=re.split(r'(?m)^## ',MD)[1:]; S=[]
im=lambda f,cap,c='shot':f'<figure class="{c}"><img src="{f}"><figcaption>{cap}</figcaption></figure>'
PIC={6:im(M+'home.jpg','The home screen, with the welcome light, Add a sermon and a tile for each app'),8:im(M+'stream.jpg','The Stream screen during a song, live. People online see only the number and title'),13:im(M+'mixer.jpg','The Mixer app: a button for each mic, and the volume of each room'),16:im(M+'signs.jpg','A set of VBS signs being edited'),14:im(M+'handouts.jpg','The first page of Hand Outs: what is done and what is left')+im(M+'pamphlet.jpg','One question at a time, with the paper updating beside it'),15:im(M+'schedule.jpg','A finished month, with example names'),
 10:'<div class="grid3">'+''.join(im(G+f'{f}.png',c,'slide') for f,c in(('welcome','Welcome'),('study','Bible Study'),('prayer','Opening Prayer'),('rd1','Scripture Reading'),('ann','Announcements'),('comm','Communion')) )+'</div>'}
box=lambda x,y,w,h,a,b,m=0:f'<g><rect x="{x}" y="{y}" width="{w}" height="{h}" rx="10" fill="{"#25a9e0" if m else "#eef7fc"}" stroke="{"#0c4f8f" if m else "#25a9e0"}" stroke-width="{2 if m else 1.5}"/><text x="{x+w/2}" y="{y+h/2-3}" text-anchor="middle" font-weight="700" font-size="15" fill="#08222f">{a}</text><text x="{x+w/2}" y="{y+h/2+16}" text-anchor="middle" font-size="12" fill="{"#08222f" if m else "#55585c"}">{b}</text></g>'
dia=f'''<figure class="dia"><svg viewBox="0 0 760 392" font-family='{FONT}'><defs><marker id="a" viewBox="0 0 10 10" refX="9" refY="5" markerWidth="7" markerHeight="7" orient="auto-start-reverse"><path d="M0 0L10 5L0 10z" fill="#0f7fb0"/></marker></defs><g fill="none" stroke="#0f7fb0" stroke-width="1.6"><path d="M380 72V98H122V122" marker-end="url(#a)"/><path d="M380 72V122" marker-end="url(#a)"/><path d="M380 72V98H638V122" marker-end="url(#a)"/><path d="M122 190V300" marker-end="url(#a)"/><path d="M242 156H266" marker-end="url(#a)"/><path d="M518 156H494" marker-end="url(#a)"/><path d="M340 190V300" marker-end="url(#a)"/><path d="M440 190V244H492V300" marker-end="url(#a)"/><path d="M658 190V300" marker-end="url(#a)"/></g>{box(240,4,280,68,"Service Dashboard","Screen 3, the desk",1)}{box(2,122,240,68,"PowerPoint","Songs, sermon and slides")}{box(268,122,224,68,"vMix","Three cameras, slides, sound")}{box(520,122,238,68,"Yamaha TF1 mixer","Mics and rooms")}{box(2,302,236,74,"Projector","Screen 1, copied to the preacher’s TV")}{box(256,302,160,74,"Hall TV","Screen 4")}{box(424,302,140,74,"YouTube","Services, not Bible study")}{box(580,302,178,74,"Speakers","Auditorium and hall")}<text x="505" y="212" text-anchor="middle" font-size="12" fill="#55585c">AUX 2</text></svg><figcaption>How the equipment connects. The slides reach the stream because vMix copies the projector’s picture.</figcaption></figure>'''
for s in secs:
    head,body=s.split('\n',1); n,title=re.match(r'(\d+)\. (.*)',head).groups(); n=int(n); title=title.strip()
    if n==3: body=body.replace('@@DIAGRAM@@','').replace('The slides reach the stream because vMix copies the projector’s picture.','')
    h=markdown.markdown(body,extensions=['tables','sane_lists'])
    h=re.sub(r'<ul>(\s*<li>\s*(?:<p>)?\[ \])',r'<ul class="check">\1',h); h=re.sub(r'(<li>\s*(?:<p>)?)\[ \]\s*',r'\1',h); h=h.replace('<ol>','<ol class="flow">')
    if n==3: h=re.sub(r'</p>','</p>'+dia,h,count=1)
    if n in PIC: h=re.sub(r'</p>',lambda m:'</p>'+PIC[n],h,count=1)
    if n==7: i=h.index('Change something later'); i=h.rindex('<h3',0,i); h=h[:i]+im(M+'songs.jpg','The songs step: search by number or title, or add a PowerPoint from somewhere else')+h[i:]; k=h.index('Where song slides come from'); k=h.rindex('<h3',0,k); h=h[:k]+im(M+'reports.jpg','Song reports, with made-up songs')+h[k:]
    if n==14: i=h.index('Old pamphlets'); i=h.rindex('<h3',0,i); h=h[:i]+'<div class="grid2">'+im(G+'pam-1.png','Outside','slide')+im(G+'pam-2.png','Inside','slide')+'</div>'+h[i:]
    h=re.sub(r'<table>(.*?)</table>',lambda m:('<table class="keep">' if m[1].count('<tr>')<=11 else '<table>')+m[1]+'</table>',h,flags=re.S)
    if n==21: h=h.replace('<table class="keep">','<table class="keep nw">')
    if n!=8: h=h.replace('<figure class="shot">','<figure class="shot half">')
    S.append((n,title,h))
CSS=f'''@page{{size:8.5in 11in;margin:1.02in .7in 1in}}*{{box-sizing:border-box}}body{{margin:0;font:10.8pt/1.47 {FONT};color:#36383b;-webkit-print-color-adjust:exact}}
section{{margin-top:.5in}}.toc{{margin-top:0}}.s1,.s2,.s3,.s13,.s16,.s18,.s19,.s20{{break-before:page;margin-top:0}}h2{{break-after:avoid;break-inside:avoid;display:flex;align-items:center;gap:.18in;font-size:23pt;line-height:1.1;letter-spacing:-.01em;margin:0 0 .19in;padding:.17in .24in .27in;color:#fff;border-radius:12px;background:{wave_bg} 0 100%/100% 11px no-repeat,{bridge_bg} right -.2in bottom 9px/3.1in auto no-repeat,{NAVY}}}h2 i{{font-style:normal;flex:none;min-width:.5in;height:.5in;border-radius:50%;background:#25a9e0;color:#08222f;font-size:15pt;display:grid;place-items:center;letter-spacing:0}}
h3{{font-size:13.5pt;margin:.23in 0 .06in;color:#0f7fb0;break-after:avoid}}p{{margin:0 0 .11in;orphans:3;widows:3}}strong{{color:#1f2124}}
table{{border-collapse:separate;border-spacing:0;width:100%;margin:.09in 0 .17in;font-size:10.2pt;border:1px solid #cfe3ee;border-radius:8px}}thead{{display:table-header-group}}tr{{break-inside:avoid}}table.keep{{break-inside:avoid}}th{{background:#25a9e0;color:#08222f;text-align:left;padding:.07in .12in}}th:first-child{{border-top-left-radius:7px}}th:last-child{{border-top-right-radius:7px}}td{{padding:.068in .12in;vertical-align:top;border-top:1px solid #dbe8ef}}tbody tr:nth-child(even) td{{background:#f3f9fc}}td:first-child{{font-weight:600;color:#1f2124}}td:first-child strong{{font-weight:700}}
ul,ol{{margin:.05in 0 .13in;padding-left:.24in}}li{{margin:.045in 0;break-inside:avoid}}li p{{margin:0}}ul>li::marker{{color:#25a9e0}}.flow{{padding:0;list-style:none;counter-reset:n}}.flow li{{counter-increment:n;position:relative;padding-left:.38in;margin:.075in 0}}.flow li::before{{content:counter(n);position:absolute;left:0;top:0;width:.25in;height:.25in;border-radius:50%;background:#25a9e0;color:#08222f;font-weight:700;font-size:9.5pt;display:grid;place-items:center}}
.check{{list-style:none;padding:0}}.check li{{padding-left:.3in;position:relative;margin:.07in 0}}.check li::before{{content:"";position:absolute;left:0;top:.03in;width:.15in;height:.15in;border:1.6px solid #0f7fb0;border-radius:3px}}
figure{{margin:.1in 0 .17in;break-inside:avoid}}figure img{{width:100%;display:block}}figcaption{{font-size:9.5pt;color:#55585c;margin-top:5px}}.shot img{{border-radius:9px}}.slide{{margin:0}}.slide img{{border:1px solid #cfd6da;border-radius:4px}}.grid3{{display:grid;grid-template-columns:repeat(3,1fr);gap:.14in .16in;margin:.1in 0 .18in;break-inside:avoid}}.grid2{{display:grid;grid-template-columns:1fr 1fr;gap:.2in;margin:.18in 0;break-inside:avoid}}.dia svg{{width:100%;display:block}}
.s2{{font-size:10.5pt;line-height:1.42}}.s2 h2{{margin-bottom:.09in;padding:.1in .24in .2in}}.s2 h3{{margin:.11in 0 .02in;font-size:12.5pt}}.s2 p{{margin:0 0 .05in}}.s2 .flow{{margin:.02in 0 .04in}}.s2 .flow li{{margin:.036in 0;padding-left:.32in}}.s2 .flow li::before{{width:.21in;height:.21in;font-size:8.5pt}}.s2 table{{margin:.04in 0 0;font-size:10pt}}.s2 td,.s2 th{{padding:.045in .1in}}.half{{width:80%;margin-left:auto;margin-right:auto}}.nw td:nth-child(2){{white-space:nowrap}}
.toc h2{{margin-bottom:.12in}}.toc a{{display:flex;align-items:center;gap:.13in;color:#2b2d30;text-decoration:none;padding:.05in 0;border-bottom:1px solid #dbe8ef;font-size:11.4pt;font-weight:600}}.toc a i{{font-style:normal;width:.27in;height:.27in;border-radius:50%;background:#e3f3fb;color:#0c4f8f;font-size:10pt;display:grid;place-items:center}}.toc a b{{margin-left:auto;color:#0f7fb0}}'''
def body(pg):
    toc='<section class="toc"><h2>Contents</h2>'+''.join(f'<a href="#s{n}"><i>{n}</i>{t}<b>{pg.get(n,"00")}</b></a>' for n,t,_ in S)+'</section>'
    return f'<!doctype html><html lang="en"><meta charset="utf-8"><title>Service Dashboard manual</title><style>{CSS}</style>{toc}'+''.join(f'<section class="s{n}" id="s{n}"><h2><i>{n}</i>{t}</h2>{h}</section>' for n,t,h in S)+'</html>'
cover=f'''<!doctype html><meta charset="utf-8"><style>@page{{size:8.5in 11in;margin:0}}*{{box-sizing:border-box}}body{{margin:0;font:12pt/1.4 {FONT};color:#fff;-webkit-print-color-adjust:exact}}div.c{{width:8.5in;height:11in;position:relative;overflow:hidden;text-align:center;padding:.62in .7in;background:radial-gradient(circle at 50% 22%,#256483,#1b4a62 26%,#17303d 60%,#121d23)}}div.c>*{{position:relative}}.big{{width:2.05in;height:2.05in;border-radius:50%;background:#fff;box-shadow:0 0 0 6px #ffffff2e}}h1{{font-size:46pt;line-height:1.02;letter-spacing:-.02em;margin:.26in 0 .06in}}h1 span{{display:block;color:#5cc0ee;font-size:24pt;letter-spacing:0;margin-top:.1in}}.lead{{font-size:13.5pt;max-width:5.6in;margin:.1in auto .32in;color:#d5e5ed}}.sh{{width:6.5in;border-radius:12px;display:block;margin:0 auto;border:3px solid #ffffff2e}}div.c .bridge{{position:absolute;left:-.4in;width:9.3in;bottom:1.32in;opacity:.2}}div.c .sea{{position:absolute;left:0;bottom:0;width:8.5in;height:1.62in}}div.c .by{{position:absolute;left:0;right:0;bottom:.36in;display:flex;gap:.34in;align-items:center;justify-content:center;text-align:center;color:#08222f}}.by .pl{{background:#fff;border-radius:12px;padding:.07in .16in;display:grid}}.by img{{width:1.15in}}.by p{{margin:0;font-weight:600;line-height:1.38}}.by p b{{font-size:14pt}}</style><div class="c">{bridge()}{sea}<img class="big" src="{logo}"><h1>Service Dashboard<span>The complete manual</span></h1><p class="lead">Running the projector, the cameras, the sound and the live stream at George Street Church of Christ</p><img class="sh" src="{M}stream.jpg"><div class="by"><p><b>Version {ver}</b><br>{date}</p></div></div>'''

def frame(n,t): return f'<div class="p"><header><img src="{logo}"><span>George Street <b>Church of Christ</b></span><em>{t}</em></header>{sea}<footer><span>Service Dashboard manual</span><span>{n}</span></footer></div>'
FCSS=f'@page{{size:8.5in 11in;margin:0}}*{{box-sizing:border-box}}body{{margin:0;font:10.5pt {FONT};color:#36383b;-webkit-print-color-adjust:exact}}.p{{width:8.5in;height:11in;position:relative;overflow:hidden;break-after:page}}header{{position:absolute;left:.7in;right:.7in;top:.38in;display:flex;align-items:center;gap:10px;font-weight:600}}header img{{width:36px}}header b{{color:#0f7fb0}}header em{{margin-left:auto;font-style:normal;font-weight:400;color:#66696d}}.sea{{position:absolute;left:0;bottom:0;width:8.5in;height:.72in}}footer{{position:absolute;left:.7in;right:.7in;bottom:.1in;display:flex;justify-content:space-between;z-index:2;color:#08222f;font-weight:600;font-size:10pt}}'
OUT='/home/claude/Service Dashboard manual.pdf'
with sync_playwright() as p:
    b=p.chromium.launch(); g=b.new_page()
    def pdf(h,**k): open('/tmp/man/x.html','w',encoding='utf8').write(h); g.goto('file:///tmp/man/x.html'); g.wait_for_timeout(900); return PdfReader(io.BytesIO(g.pdf(prefer_css_page_size=True,print_background=True,**k)))
    def pages(r):
        d={}
        def walk(o):
            for x in o:
                if isinstance(x,list): walk(x)
                else:
                    m=re.match(r'(\d+)\s*(.*)',x.title.replace('\n',' ').strip())
                    if m and int(m[1])<=len(S) and S[int(m[1])-1][1][:8] in x.title: d[int(m[1])]=r.get_destination_page_number(x)+2
        walk(r.outline); return d
    k=dict(outline=True,tagged=True); r=pdf(body({}),**k); pg=pages(r); assert len(pg)==len(S),pg; r=pdf(body(pg),**k); assert pages(r)==pg
    N=len(r.pages); who=[]; cur='Contents'
    for i in range(N):
        for n,t,_ in S:
            if pg[n]==i+2: cur=t
        who.append(cur)
    f=pdf(f'<!doctype html><meta charset="utf-8"><style>{FCSS}</style>'+''.join(frame(i+2,t) for i,t in enumerate(who))); assert len(f.pages)>=N
    w=PdfWriter(); w.append(pdf(cover)); assert len(w.pages)==1; w.append(r)
    for i in range(N): w.pages[i+1].merge_page(f.pages[i],over=False)
    w.add_metadata({'/Title':'Service Dashboard manual','/Author':'George Street Church of Christ'}); w.compress_identical_objects(remove_duplicates=True,remove_unreferenced=True); w.write(OUT); print('pages',N+1,pg)
