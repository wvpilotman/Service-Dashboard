import re,math,sys
from playwright.sync_api import sync_playwright
A='/home/claude/Church Stream Dashboard/app/'; h=open(A+'index.html',encoding='utf8').read()
m=re.search(r'logoImg[^\n]{0,200}',h); br=re.search(r'<svg id="bridge"[^>]*>(.*?)</svg>',open(A+'home.html',encoding='utf8').read(),re.S).group(1)
def q(p0,p1,p2,t): return tuple((1-t)**2*a+2*t*(1-t)*b+t*t*c for a,b,c in zip(p0,p1,p2))
DK,TP=622,494; span=[((-60,DK-16),(330,DK-26),(560,TP+8)),((560,TP+8),(960,DK+68),(1360,TP+8)),((1360,TP+8),(1590,DK-26),(1980,DK-16))]
bridge=f'<path d="M0 {DK}H1920" stroke-width="16"/>'+''.join(f'<path d="M{a[0]} {a[1]}Q{b[0]} {b[1]} {c[0]} {c[1]}" stroke-width="10"/>' for a,b,c in span)
for sp in span:
    n=9 if sp is span[1] else 7
    for i in range(1,n+1): x,y=q(*sp,i/(n+1)); bridge+=f'<path d="M{x:.0f} {y:.0f}V{DK}" stroke-width="6"/>'
bridge+=''.join(f'<path d="M{x} {TP}V700" stroke-width="30"/>' for x in(560,1360))
def wave(y,a,per,ph=0,close=True):
    p=' '.join(f'{"L" if i else "M"}{i} {y+a*math.sin(i/per+ph):.1f}' for i in range(0,1926,6)); return p+(' L1920 1080 L0 1080Z' if close else '')
T=[('Sunday Morning','10:15','AM','Bible Study at 9:30 AM'),('Sunday Evening','6:00','PM','Worship service'),('Wednesday Evening','6:00','PM','Bible Study')]
cols=''.join(f'<div><h3>{a}</h3><p>{b}<small>{c}</small></p><em>{d}</em></div>' for a,b,c,d in T)
html=f'''<style>*{{margin:0;box-sizing:border-box}}body{{width:1920px;height:1080px;overflow:hidden;position:relative;font-family:Bahnschrift,"Inter Display",Inter,sans-serif;background:linear-gradient(#fff 0,#fff 26%,#d9f0fb 62%)}}
svg{{position:absolute;left:0;top:0}}#t{{position:absolute;left:110px;top:84px}}h1{{font-weight:700;font-size:268px;line-height:1;letter-spacing:-3px;color:#3f4144;margin-left:-14px}}h2{{font-weight:600;font-size:62px;color:#0c74a5;margin-top:14px;letter-spacing:-.5px}}
#logo{{position:absolute;right:112px;top:52px;width:410px;height:410px;border-radius:50%;background:#fff;box-shadow:0 14px 50px rgba(12,79,120,.22)}}
#s{{position:absolute;left:110px;right:110px;bottom:52px;display:grid;grid-template-columns:1fr 1fr 1fr;color:#fff}}#s>div{{padding:0 0 0 48px;border-left:4px solid rgba(255,255,255,.45)}}
#s h3{{font-weight:600;font-size:44px}}#s p{{font-weight:700;font-size:126px;line-height:1.08;letter-spacing:-1px}}#s small{{font-size:54px;letter-spacing:0;margin-left:14px;font-weight:600}}#s em{{font-style:normal;font-weight:500;font-size:40px;color:#e3f5fd}}</style>
<svg width="1920" height="1080"><defs><linearGradient id="w" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#1389bf"/><stop offset="1" stop-color="#084f78"/></linearGradient></defs>
<g fill="none" stroke="#b4def2">{bridge}</g>
<path d="{wave(652,15,40)}" fill="#7fcdf0"/><path d="{wave(678,15,40,1.6)}" fill="#25a9e0"/><path d="{wave(712,15,40,3)}" fill="url(#w)"/></svg>
<div id="t"><h1>Welcome</h1><h2>to the George Street Church of Christ</h2></div><img id="logo"><div id="s">{cols}</div>'''
with sync_playwright() as p:
    b=p.chromium.launch(); g=b.new_page(viewport={'width':1366,'height':768}); g.goto('file://'+A+'index.html'); g.wait_for_timeout(1500); src=g.evaluate('logoImg.src'); k=b.new_page(viewport={'width':1920,'height':1080}); k.set_content(html); k.evaluate("s=>new Promise(ok=>{const i=document.getElementById('logo');i.onload=ok;i.src=s})",src); k.wait_for_timeout(400); k.screenshot(path='/tmp/wel.jpg',type='jpeg',quality=93)
