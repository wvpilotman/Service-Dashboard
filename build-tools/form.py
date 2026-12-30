# The sheet by the computer for bugs and ideas, one line each. It prints, and its boxes can also be typed in.
import sys,shutil; sys.path.insert(0,'/tmp')
from brand import *
from playwright.sync_api import sync_playwright
import pymupdf as fitz
ROWS=12
css=PAGE+'''.in{padding-top:0}.lead{margin:0 0 .09in;font-size:12pt}table{border-collapse:separate;border-spacing:0;width:100%;border:1.5px solid #25a9e0;border-radius:10px;overflow:hidden;table-layout:fixed}th{background:#25a9e0;color:#08222f;text-align:left;font-size:11pt;padding:.055in .09in}td{height:.65in;border-top:1px solid #a9d2e6;border-left:1px solid #d3e4ed;padding:0;vertical-align:middle}td:first-child{border-left:0}tr:nth-child(even) td{background:#f3f9fc}
td.k{padding:0 .09in}td.k span{display:flex;align-items:center;gap:.06in;font-size:10.5pt;line-height:1.75}.b{width:.155in;height:.155in;border:1.5px solid #0f7fb0;border-radius:3px;background:#fff;flex:none;display:block}td.x .b{margin:auto;width:.2in;height:.2in}th.x{text-align:center;padding-left:0;padding-right:0}'''
row=lambda i:f'<tr><td data-t="Date {i}"></td><td data-t="Name {i}"></td><td class="k"><span><i class="b" data-c="Bug {i}"></i>Bug</span><span><i class="b" data-c="Idea {i}"></i>Idea</span></td><td data-t="What {i}"></td><td class="x"><i class="b" data-c="Done {i}"></i></td></tr>'
body=f'''<section>{band('Bugs and ideas',' · Service Dashboard')}<div class="in"><p class="lead">Did something break, or could something be easier? Write it here, one on each line.</p>
<table><colgroup><col style="width:.78in"><col style="width:1.12in"><col style="width:.74in"><col><col style="width:.6in"></colgroup><thead><tr><th>Date</th><th>Name</th><th>Which</th><th>What happened, or your idea</th><th class="x">Done</th></tr></thead><tbody>{''.join(row(i+1) for i in range(ROWS))}</tbody></table><i class="end"></i></div>{sea}<footer><span>George Street Church of Christ</span><span>Please leave this by the computer</span></footer></section>'''
OUT='/home/claude/George Street feedback form.pdf'
open('/tmp/g/form.html','w',encoding='utf8').write(f'<!doctype html><html lang="en"><meta charset="utf-8"><title>Service Dashboard bugs and ideas</title><style>{css}</style>{body}</html>')
with sync_playwright() as p:
    g=p.chromium.launch().new_page(viewport={'width':816,'height':1056}); g.goto('file:///tmp/g/form.html'); g.wait_for_timeout(700)
    left=g.evaluate("document.querySelector('.sea').getBoundingClientRect().top-document.querySelector('table').getBoundingClientRect().bottom"); print('form room left',round(left)); assert left>0
    bx=g.evaluate("[...document.querySelectorAll('[data-t],[data-c]')].map(e=>{const r=e.getBoundingClientRect();return [e.dataset.t||'',e.dataset.c||'',r.x,r.y,r.right,r.bottom]})")
    g.pdf(path='/tmp/g/form.pdf',prefer_css_page_size=True,print_background=True)
d=fitz.open('/tmp/g/form.pdf'); assert len(d)==1; pg=d[0]; k=.75
for t,c,x,y,r,b in bx:
    w=fitz.Widget(); w.field_name=w.field_label=t or c; w.rect=fitz.Rect(x*k+2,y*k+2,r*k-2,b*k-2) if t else fitz.Rect(x*k,y*k,r*k,b*k); w.border_width=0; w.text_color=(.05,.14,.2)
    if t: w.field_type=fitz.PDF_WIDGET_TYPE_TEXT; w.text_fontsize=9.5; w.field_flags=fitz.PDF_TX_FIELD_IS_MULTILINE
    else: w.field_type=fitz.PDF_WIDGET_TYPE_CHECKBOX; w.field_value=False
    pg.add_widget(w)
d.set_metadata({'title':'Service Dashboard bugs and ideas','author':'George Street Church of Christ'}); d.save(OUT,garbage=4,deflate=True); print('fields',len(bx))
shutil.copy(OUT,'/home/claude/Church Stream Dashboard/Feedback form.pdf')
