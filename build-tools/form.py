# The paper for bugs and ideas. It prints, and its boxes can also be typed in.
import sys; sys.path.insert(0,'/tmp')
from brand import *
from playwright.sync_api import sync_playwright
import pymupdf as fitz
F=lambda n,h,lab,lines=1,w='':f'<label class="f" style="{w}"><span>{lab}</span><i data-t="{n}" style="height:{h}in" class="{"ln" if lines>1 else ""}"></i></label>'
C=lambda n,o:'<div class="cs">'+''.join(f'<span class="c"><i data-c="{n} {x}"></i>{x}</span>' for x in o)+'</div>'
css=PAGE+'''.in{padding-top:0}h2{font-size:13pt;margin:.13in 0 .05in;color:#0b6c98}.lead{margin:0 0 .02in;font-size:11.5pt}.row{display:flex;gap:.18in}.f{flex:1;display:block}.f span{display:block;font-size:10.5pt;font-weight:600;margin-bottom:3px}.f i{display:block;border:1.4px solid #7fb9d6;border-radius:7px;background:#fff}.f i.ln{background:linear-gradient(#fff 95.5%,#c3dcea 95.5%) 0 0/100% .305in}
.cs{display:flex;flex-wrap:wrap;gap:.07in .2in}.c{display:flex;align-items:center;gap:.08in;font-size:11.6pt}.c i{width:.2in;height:.2in;border:1.7px solid #0f7fb0;border-radius:4px;background:#fff}
.kind{display:grid;grid-template-columns:1fr 1fr;gap:.16in}.kind .c{border:2px solid #25a9e0;border-radius:11px;padding:.09in .14in;align-items:flex-start;line-height:1.25}.kind b{display:block;font-size:14pt}.kind small{font-size:10.5pt}.kind .c i{width:.26in;height:.26in;margin-top:.02in;flex:none}
.sent{margin-top:.15in;background:#17303d;color:#fff;border-radius:11px;padding:.09in .18in;font-size:11.5pt}.sent b{color:#8ad3f5}'''
body=f'''<section>{band('Bugs and ideas',' · Service Dashboard')}<div class="in">
<p class="lead">Tell us what broke or what would make this easier. Short is fine.</p>
<div class="row" style="margin:.06in 0 .13in">{F('Name',.36,'Your name')}{F('Date',.36,'Date',w='flex:.55')}{F('Phone or email',.36,'Phone or email')}</div>
<div class="kind"><span class="c"><i data-c="Something went wrong"></i><span><b>Something went wrong</b><small>It broke, froze, or did the wrong thing</small></span></span><span class="c"><i data-c="I have an idea"></i><span><b>I have an idea</b><small>Something to add, change or make easier</small></span></span></div>
<h2>Where were you?</h2>{C('Where',['Home screen','Stream','Mixer','Pamphlet','Signs','Printing','Other'])}
<h2>When?</h2>{C('When',['Sunday morning','Sunday evening','Wednesday','Setting up','Other'])}
<h2>What happened, or what is your idea?</h2>{F('What happened',1.525,'If something broke: what you pressed, and what it did',5)}
<div class="row" style="margin-top:.11in">{F('Words on the screen',.61,'Any words in a red or yellow bar',2)}{F('Better',.61,'What should it have done?',2)}</div>
<h2>If something went wrong</h2><div class="row"><div style="flex:1.25"><p class="lead" style="font-weight:600;margin-bottom:.05in">Did people in church or online notice?</p>{C('Noticed',['No','Yes','Not sure'])}</div><div style="flex:1"><p class="lead" style="font-weight:600;margin-bottom:.05in">Has it happened before?</p>{C('Before',['No','Yes'])}</div></div>
<div style="margin-top:.11in">{F('How fixed',.36,'How did you get past it?')}</div>
<div class="sent"><b>When you are done:</b> leave this by the dashboard computer, or send a photo of it to <b>contactus@blueridgecom.com</b>. A photo of the screen helps too.</div>
<i class="end"></i></div>{sea}<footer><span>Built by Blue Ridge Communications</span><span>Thank you for helping</span></footer></section>'''
OUT='/home/claude/George Street feedback form.pdf'
open('/tmp/g/form.html','w',encoding='utf8').write(f'<!doctype html><html lang="en"><meta charset="utf-8"><title>Service Dashboard bugs and ideas</title><style>{css}</style>{body}</html>')
with sync_playwright() as p:
    g=p.chromium.launch().new_page(viewport={'width':816,'height':1056}); g.goto('file:///tmp/g/form.html'); g.wait_for_timeout(700)
    left=g.evaluate("document.querySelector('.sea').getBoundingClientRect().top-document.querySelector('.end').getBoundingClientRect().top"); print('form room left',round(left)); assert left>0
    bx=g.evaluate("[...document.querySelectorAll('[data-t],[data-c]')].map(e=>{const r=e.getBoundingClientRect();return [e.dataset.t||'',e.dataset.c||'',r.x,r.y,r.right,r.bottom,e.classList.contains('ln')]})")
    g.pdf(path='/tmp/g/form.pdf',prefer_css_page_size=True,print_background=True)
d=fitz.open('/tmp/g/form.pdf'); assert len(d)==1; pg=d[0]; k=.75
for t,c,x,y,r,b,m in bx:
    w=fitz.Widget(); w.field_name=t or c; w.field_label=t or c; w.rect=fitz.Rect(x*k+2,y*k+2,r*k-2,b*k-2) if t else fitz.Rect(x*k,y*k,r*k,b*k); w.border_width=0; w.text_color=(.05,.14,.2)
    if t: w.field_type=fitz.PDF_WIDGET_TYPE_TEXT; w.text_fontsize=11 if 'happened' in t else 9; w.field_flags=fitz.PDF_TX_FIELD_IS_MULTILINE if m else 0
    else: w.field_type=fitz.PDF_WIDGET_TYPE_CHECKBOX; w.field_value=False
    pg.add_widget(w)
d.set_metadata({'title':'Service Dashboard bugs and ideas','author':'Blue Ridge Communications'}); d.save(OUT,garbage=4,deflate=True); print('fields',len(bx))
import shutil; shutil.copy(OUT,'/home/claude/Church Stream Dashboard/Feedback form.pdf')
