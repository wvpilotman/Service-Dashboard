import re,sys; sys.path.insert(0,'/tmp')
from brand import *
from playwright.sync_api import sync_playwright
B=lambda t:f'<kbd>{t}</kbd>'
R=lambda t:f'<kbd class="r">{t}</kbd>'
css=PAGE+'''kbd{font:600 .93em/1.1 inherit;font-family:inherit;background:#12394d;color:#fff;border-radius:6px;padding:.1em .5em .14em;white-space:nowrap;display:inline-block}kbd.r{background:#c62f26}
.ph{display:grid;grid-template-columns:1.02in 1fr;margin-top:.13in;break-inside:avoid}.tag{background:#25a9e0;color:#08222f;border-radius:12px 0 0 12px;font-weight:700;font-size:13.5pt;display:grid;place-items:center;text-align:center;padding:.05in}.card{border:2px solid #25a9e0;border-left:0;border-radius:0 12px 12px 0;padding:.09in .18in}
.mn .tag{background:#17303d;color:#fff}.mn .card{border-color:#17303d;background:#eef5f9}
ol{list-style:none;margin:0;padding:0;counter-reset:n}li{counter-increment:n;position:relative;padding-left:.45in;margin:.072in 0;font-size:15pt;line-height:1.36}li::before{content:counter(n);position:absolute;left:0;top:.025in;width:.3in;height:.3in;border-radius:50%;background:#25a9e0;color:#08222f;font-weight:700;font-size:11.5pt;display:grid;place-items:center}
.live{background:#fdeceb;border-radius:9px;padding:.065in .1in .065in .45in;margin-left:-.07in;padding-left:.52in}.live::before{background:#c62f26;color:#fff;left:.07in;top:.09in}
.note{margin:.14in 0 0;text-align:center;font-weight:700;font-size:13.5pt;color:#0c4f8f}
h2{font-size:13.5pt;margin:.085in 0 .03in;color:#0b6c98}table{border-collapse:separate;border-spacing:0;width:100%;border:1px solid #bfdcea;border-radius:9px;overflow:hidden;font-size:11.7pt;line-height:1.28}td{padding:.016in .12in;border-top:1px solid #d3e4ed;vertical-align:middle}tr:first-child td{border-top:0}tr:nth-child(odd) td{background:#f1f8fc}td:first-child{font-weight:700;width:2.35in}'''
side=lambda t,tag,body:f'<section>{band(t,"",tag)}<div class="in">{body}<i class="end"></i></div>{sea}<footer><span>George Street Church of Christ</span><span>Service Dashboard</span></footer></section>'
ph=lambda t,l,c='':f'<div class="ph {c}"><div class="tag">{t}</div><div class="card"><ol>{"".join(l)}</ol></div></div>'
li=lambda t,c='':f'<li class="{c}">{t}</li>'
rows=lambda h,r:f'<h2>{h}</h2><table>'+''.join(f'<tr><td>{a}</td><td>{b}</td></tr>' for a,b in r)+'</table>'
a=side('Running a service','Side 1',
 ph('Minister',[li(f'Open Service Dashboard and press {B("Add a sermon")}'),li(f'Pick the PowerPoint, type the name, press {B("Add sermon")}'),li('Leave the dashboard open')],'mn')
+ph('Before',[li('Turn on the projector, hall TV and mixer'),li(f'Open {B("vMix")} and wait for the cameras'),li(f'Open {B("Stream")}, press {B("Set it up")} and answer the questions'),li(f'20 minutes before, press {B("Check everything")}')])
+ph('During',[li('Press the <b>big button at the bottom</b> for each new part'),li(f'Press {B("Next slide")} during songs. The clicker moves the sermon. Test it in Check everything'),li(f'<b>After the welcome slide</b>, press it twice to {R("go live")}','live'),li(f'<b>After the closing prayer</b>, press it twice to {R("end the stream")}','live')])
+ph('After',[li(f'When it ends, press {B("Go to the home screen")}'),li('Mics in their chargers, projector off')])
+'<p class="note">Sunday morning and evening are streamed. Wednesday is not.</p>')
b=side('Changes and problems','Side 2',
 rows('Changes',[('Song has no PowerPoint',f'Search for it, then {B("Skip PowerPoint")}'),('Songs not known yet',f'Press {B("The songs are not known yet")}'),('A song nobody planned',f'{B("Find a song")} above the service order'),('Tapped the wrong part',f'{B("Undo")} or tap the right one'),('Someone else is serving',f'{B("Names")} beside the service order'),('A DVD',f'Put it in the drive, press {B("DVD")}, then {B("Play it on the screens")}'),('Anthony’s script',f'Follows his clicker, or press {B("Start moving")}'),('Baptism',f'{B("Baptism")} shows and records it. Then {B("Baptism is over")}')])
+rows('Sound',[('Room too loud or quiet',f'{B("−")} or {B("+")} by the big button. 7 is normal'),('A mic is dead',f'{B("Mixer")} and turn it on. Then check the battery'),('A mic is not listed',f'{B("Mixer")} then {B("Show all mics")}'),('No sound on the stream',f'{B("Sound")} in the bar. Everything and Line in must be on')])
+rows('Screens and stream',[('A red or yellow bar','Read it, then press the button in it'),('Picture or sound fails',f'{B("Technical difficulties")}. Press again when fixed'),('Projector shows desktop',f'{B("Put them back")} in the red bar'),('Sermon does not open',f'Choose it, or {B("Go on without slides")}'),('Cameras are missing',f'{B("Open vMix")}. It takes about a minute'),('The stream stops',f'{B("Go live again")} in the red bar'),('Tell the preacher something',f'{B("Alert preacher")} above the slide picture'),('Dashboard freezes',f'Close it, open it, click {B("Stream")}. The live stream keeps going'),('Shut down the PC',f'{B("Turn off")} on the home screen'),('Stream will not work',f'{B("PowerPoint only")} on the home screen'),('Nothing opens','Run vMix and PowerPoint by hand')])
+'<p class="note" style="font-size:12pt;margin-top:.06in">Something broke, or could be easier? Write it on the Bugs and ideas sheet.</p>')
html=f'<!doctype html><html lang="en"><meta charset="utf-8"><title>Service Dashboard desk sheet</title><style>{css}</style>{a}{b}</html>'
if __name__=='__main__':
    open('/tmp/g/desk2.html','w',encoding='utf8').write(html)
    with sync_playwright() as p:
        g=p.chromium.launch().new_page(viewport={'width':816,'height':1056}); g.goto('file:///tmp/g/desk2.html'); g.wait_for_timeout(700)
        left=g.evaluate("[...document.querySelectorAll('section')].map(s=>Math.round(s.querySelector('.sea').getBoundingClientRect().top-s.querySelector('.end').getBoundingClientRect().top))"); print('room left px',left); assert min(left)>0
        g.pdf(path='/home/claude/George Street desk sheet.pdf',prefer_css_page_size=True,print_background=True)
import shutil; shutil.copy('/home/claude/George Street desk sheet.pdf','/home/claude/Church Stream Dashboard/Desk sheet.pdf')
