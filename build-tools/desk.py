import re,subprocess
from playwright.sync_api import sync_playwright
src=open('/tmp/g/desk.html',encoding='utf8').read(); logo=re.search(r'<header><img src="([^"]+)"',src).group(1)
css='''@page{size:8.5in 11in;margin:0}*{box-sizing:border-box}body{margin:0;font:13pt/1.34 Inter,"Segoe UI",system-ui,sans-serif;color:#1f2326;-webkit-print-color-adjust:exact}
section{width:8.5in;height:11in;padding:.42in .6in;position:relative;overflow:hidden;break-after:page}section:last-child{break-after:auto}
header{display:flex;align-items:center;gap:.16in}header img{width:.8in}h1{font-size:28pt;line-height:1.05;margin:0;letter-spacing:-.01em}header p{margin:3px 0 0;font-size:12pt;font-weight:600}header p b{color:#0f7fb0}.wv{display:block;width:100%;height:9px;margin:.09in 0 .13in}
h2{font-size:16.5pt;margin:.15in 0 .04in;color:#0b6c98}p{margin:0}
ol{list-style:none;margin:0;padding:0;counter-reset:n}li{counter-increment:n;position:relative;padding-left:.46in;margin:.068in 0}li::before{content:counter(n);position:absolute;left:0;top:.005in;width:.31in;height:.31in;border-radius:50%;background:#25a9e0;color:#08222f;font-weight:700;font-size:12pt;display:grid;place-items:center}
.live{background:#fdeceb;border-radius:8px;padding:.06in .12in .06in .46in}.live::before{background:#c62f26;color:#fff;left:.07in;top:.06in}
.min{background:#eef7fc;border:2px solid #25a9e0;border-radius:12px;padding:.1in .2in}.min h2{margin:0 0 .02in}.min li{margin:.05in 0}
table{border-collapse:separate;border-spacing:0;width:100%;border:1px solid #bfdcea;border-radius:9px;overflow:hidden}td{padding:.048in .12in;border-top:1px solid #d3e4ed;vertical-align:top}tr:first-child td{border-top:0}tr:nth-child(odd) td{background:#f1f8fc}td:first-child{font-weight:700;width:2.45in}
.s1{font-size:16pt}.s1 h2{font-size:18.5pt;margin-top:.17in}.s1 .min h2{margin-top:0}.s1 li{margin:.075in 0}.s1 li::before{top:.02in}.s1 .live::before{top:.08in}.s2{font-size:12.3pt;line-height:1.3}.s2 h2{margin:.12in 0 .05in;font-size:15.5pt}
.sea{position:absolute;left:0;bottom:0;width:8.5in;height:.66in}footer{position:absolute;left:.6in;right:.6in;bottom:.09in;font-size:10.5pt;font-weight:600;color:#08222f;display:flex;justify-content:space-between;z-index:2}'''
import math
pt=lambda y,a:' '.join(f'{"M" if x==0 else "L"}{x} {y+a*math.sin(x/13):.1f}' for x in range(0,817,3))
sea=f'<svg class="sea" viewBox="0 0 816 72" preserveAspectRatio="none"><path d="{pt(9,6)} L816 72 L0 72Z" fill="#25a9e0"/><path d="{pt(22,6)}" fill="none" stroke="#fff" stroke-width="3"/></svg>'
wv=f'<svg class="wv" viewBox="0 0 816 14" preserveAspectRatio="none"><path d="{pt(7,4)}" fill="none" stroke="#25a9e0" stroke-width="4"/></svg>'
def side(t,body,n): return f'<section class="s{n[5]}"><header><img src="{logo}"><div><h1>{t}</h1><p>George Street <b>Church of Christ</b></p></div></header>{wv}{body}<i class="end"></i>{sea}<footer><span>Built by Blue Ridge Communications</span><span>Side {n[5:]}</span></footer></section>'
def rows(r): return '<table>'+''.join(f'<tr><td>{a}</td><td>{b}</td></tr>' for a,b in r)+'</table>'
a=side('Running a service','''<div class="min"><h2>Minister</h2><ol><li>Open <b>Service Dashboard</b> and press <b>Add a sermon</b>.</li><li>Choose your PowerPoint, type the sermon name, and press <b>Add sermon</b>.</li><li>Leave the dashboard open.</li></ol></div>
<h2>Before</h2><ol><li>Turn on the projector, hall TV and mixer. Open <b>vMix</b> and <b>Service Dashboard</b> if they are not already up.</li><li>Click <b>Stream</b>, press <b>Set it up</b>, and answer the questions.</li><li>About 20 minutes before, press <b>Check everything</b> and fix what it finds.</li></ol>
<h2>During</h2><ol><li>Press the <b>big button at the bottom</b> for each new part.</li><li>Press <b>Next slide</b> to move through a song. The minister’s clicker moves the sermon.</li><li class="live"><b>At the sermon</b>, the button turns red. <b>Press it again to go live.</b></li><li class="live"><b>After the closing prayer</b>, press it twice to <b>end the live stream</b>.</li></ol>
<h2>After</h2><ol><li>In the <b>Finish up</b> window, press <b>Close the dashboard</b>.</li><li>Put the mics in their chargers and turn off the projector.</li></ol>
<p style="margin-top:.1in"><b>Sunday morning and evening are streamed. Wednesday is not.</b></p>''','Side 1 of 2')
b=side('Changes and problems','<h2 style="margin-top:0">Changes</h2>'+rows([
('A song has no PowerPoint','Search for it, then press <b>Skip PowerPoint</b>.'),('Songs are not known yet','Press <b>The songs are not known yet</b>.'),('Different song order','Tap the song in the service order.'),('You tapped the wrong part','Press <b>Undo</b>, or tap the right one.'),('Someone else is serving','Press <b>Names</b>, beside the service order.'),
('Baptism','Press <b>Baptism</b>. After, press <b>Baptism is over</b>.')])+'<h2>Problems</h2>'+rows([
('A red or yellow bar','Read it, then press the button in the bar.'),
('Picture or sound fails','Press <b>Technical difficulties</b>. Press again when fixed.'),
('Projector shows desktop','Press <b>Put them back</b> in the red bar.'),
('Sermon does not open','Choose it, or press <b>Go on without slides</b>.'),
('Clicker does nothing','Click anywhere on the dashboard.'),
('Cameras are missing','Press <b>Open vMix</b>. It takes about a minute.'),
('Hall TV is not on','Press <b>Turn it on</b> in the bar, then check the TV.'),
('No sound on the stream','Press <b>Sound</b> in the bar. Check that Everything and Line in are not muted.'),
('The stream stops','Press <b>Go live again</b> in the red bar.'),
('A mic is dead','Press <b>Mixer</b> and turn it on. Then check its battery.'),
('Dashboard freezes','Close it, open it again and click <b>Stream</b>. The live stream keeps going.'),
('Settings were changed','Home screen, <b>Settings</b>, <b>Put something back</b>.'),
('It will not open','Run vMix and PowerPoint by hand.')])+'<h2>Learning and testing</h2><p>On the home screen, <b>Tutorial</b> teaches the buttons. <b>Test</b> uses the real screens without streaming. Press <b>End test</b> before a service.</p>','Side 2 of 2')
open('/tmp/g/desk2.html','w',encoding='utf8').write(f'<!doctype html><html lang="en"><meta charset="utf-8"><title>Service Dashboard desk sheet</title><style>{css}</style>{a}{b}</html>')
with sync_playwright() as p:
    br=p.chromium.launch(); g=br.new_page(viewport={'width':816,'height':1056}); g.goto('file:///tmp/g/desk2.html'); g.wait_for_timeout(700)
    print('room left px',g.evaluate("[...document.querySelectorAll('section')].map(s=>Math.round(s.querySelector('.sea').getBoundingClientRect().top-s.querySelector('.end').getBoundingClientRect().top))"))
    g.pdf(path='/home/claude/George Street desk sheet.pdf',prefer_css_page_size=True,print_background=True)
