import re,subprocess
from playwright.sync_api import sync_playwright
src=open('/tmp/g/desk.html',encoding='utf8').read(); logo=re.search(r'<header><img src="([^"]+)"',src).group(1)
css='''@page{size:8.5in 11in;margin:0}*{box-sizing:border-box}body{margin:0;font:14pt/1.36 Inter,"Segoe UI",system-ui,sans-serif;color:#1f2326;-webkit-print-color-adjust:exact}
section{width:8.5in;height:11in;padding:.5in .6in;position:relative;overflow:hidden;break-after:page}section:last-child{break-after:auto}
header{display:flex;align-items:center;gap:.16in;border-bottom:4px solid #25a9e0;padding-bottom:.12in}header img{width:.72in}h1{font-size:28pt;line-height:1.05;margin:0;letter-spacing:-.01em}header p{margin:3px 0 0;font-size:11.5pt;color:#0f7fb0;font-weight:600}
h2{font-size:17pt;margin:.2in 0 .07in;color:#0b6c98}p{margin:0}
ol{list-style:none;margin:0;padding:0;counter-reset:n}li{counter-increment:n;position:relative;padding-left:.48in;margin:.095in 0}li::before{content:counter(n);position:absolute;left:0;top:.005in;width:.32in;height:.32in;border-radius:50%;background:#25a9e0;color:#08222f;font-weight:700;font-size:12.5pt;display:grid;place-items:center}
.live{background:#fdeceb;border-radius:8px;padding:.07in .12in .07in .48in}.live::before{background:#c62f26;color:#fff;left:.08in;top:.075in}
.min{border:2.5px solid #25a9e0;border-radius:12px;padding:.13in .2in .12in;margin-top:.17in}.min h2{margin:0 0 .04in}.min li{margin:.06in 0}
table{border-collapse:collapse;width:100%}td{padding:.052in .1in .052in 0;border-bottom:1px solid #b9c2c8;vertical-align:top}tr:last-child td{border:0}td:first-child{font-weight:600;width:2.5in}
.s1{font-size:16pt}.s1 h2{font-size:19pt;margin-top:.24in}.s1 li{margin:.1in 0}.s1 li::before{top:.025in}.s1 .live::before{top:.095in}.s1 .min h2{margin-top:0}
.s2{font-size:13.5pt}.s2 h2{font-size:16pt;margin:.15in 0 .05in}
footer{position:absolute;left:.6in;right:.6in;bottom:.42in;font-size:10.5pt;color:#4d5357;display:flex;justify-content:space-between}'''
def side(t,sub,body,n): return f'<section class="s{n[5]}"><header><img src="{logo}"><div><h1>{t}</h1><p>{sub}</p></div></header>{body}<footer><span>Built by Blue Ridge Communications</span><span>{n}</span></footer></section>'
def rows(r): return '<table>'+''.join(f'<tr><td>{a}</td><td>{b}</td></tr>' for a,b in r)+'</table>'
a=side('Running a service','George Street Church of Christ','''<div class="min"><h2>Minister</h2><ol><li>Open <b>Service Dashboard</b> and press <b>Add a sermon</b>.</li><li>Choose your PowerPoint, type the sermon name, and press <b>Add sermon</b>.</li><li>Leave the dashboard open.</li></ol></div>
<h2>Before the service</h2><ol><li>Open <b>vMix</b>, then <b>Service Dashboard</b>, and click <b>Stream</b>.</li><li>Press <b>Set it up</b> and answer the questions: speaker, who is serving and songs.</li><li>About 20 minutes before, press <b>Check everything</b> and fix what it finds.</li></ol>
<h2>During the service</h2><ol><li>Press the <b>big button at the bottom</b> for each new part. It changes the projector and the cameras.</li><li>Press <b>Next slide</b> to move through a song. The minister’s clicker moves the sermon.</li><li class="live"><b>At the sermon</b>, the button turns red. <b>Press it again to go live.</b></li><li class="live"><b>After the closing prayer</b>, press it twice to <b>end the live stream</b>.</li></ol>
<p style="margin-top:.12in">Sunday morning and evening are streamed. Wednesday is not.</p>''','Side 1 of 2')
b=side('Changes and problems','George Street Church of Christ','<h2>Changes</h2>'+rows([
('A song has no PowerPoint','Search for it, then press <b>Skip PowerPoint</b>.'),('Different song order','Tap the song in the service order.'),('A part is not finished','Tap its check to clear it.'),('Someone else is serving','Press <b>Names</b>, beside the service order.'),
('Baptism','Press <b>Baptism</b>. When it is done, press <b>Baptism is over</b>.')])+'<h2>Problems</h2>'+rows([
('Picture or sound fails','Press <b>Technical difficulties</b>. Fix it, then press <b>Back to the service</b>.'),
('A red or yellow bar','Read it, then press the button in the bar.'),
('Sermon does not open','Choose the PowerPoint, or press <b>Go on without slides</b>.'),
('Clicker does nothing','Click anywhere on the dashboard.'),
('No sound on the stream','Open <b>Sound</b>. Check that Everything and Line in are not muted.'),
('The stream stops','Press <b>Go live again</b> in the red bar.'),
('A mic is dead','Press <b>Mixer</b> and turn it on. Then check its battery.'),
('Dashboard freezes','Close it, open it again and click <b>Stream</b>. The live stream keeps going.'),
('Settings were changed','<b>Settings</b>, <b>Safe copy</b>, <b>Put it back</b>.'),
('It will not open','Run vMix and PowerPoint by hand.')])+'<h2>Learning and testing</h2><p>On the home screen, <b>Tutorial</b> teaches you the buttons. <b>Test</b> uses the real screens without streaming. Press <b>End test</b> before a service.</p>','Side 2 of 2')
open('/tmp/g/desk2.html','w',encoding='utf8').write(f'<!doctype html><html lang="en"><meta charset="utf-8"><title>Service Dashboard desk sheet</title><style>{css}</style>{a}{b}</html>')
with sync_playwright() as p:
    br=p.chromium.launch(); g=br.new_page(viewport={'width':816,'height':1056}); g.goto('file:///tmp/g/desk2.html'); g.wait_for_timeout(700)
    print('room left px',g.evaluate("[...document.querySelectorAll('section')].map(s=>Math.round(s.querySelector('footer').getBoundingClientRect().top-s.querySelector('footer').previousElementSibling.getBoundingClientRect().bottom))"))
    g.pdf(path='/home/claude/George Street desk sheet.pdf',prefer_css_page_size=True,print_background=True)
