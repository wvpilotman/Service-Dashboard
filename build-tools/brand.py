# The look shared by the printed papers: the app's navy header, the Vets bridge line art and the river
import math,re,urllib.parse
FONT='Inter,"Segoe UI",system-ui,sans-serif'
logo=open('/tmp/g/logo.txt').read()
BR='<path d="M0 84H620" stroke-width="6"/><path d="M0 80Q130 74 180 10Q310 122 440 10Q490 74 620 80" stroke-width="4"/><path d="M180 6V96M440 6V96" stroke-width="13"/><path d="M60 72V84M90 63V84M120 49V84M150 29V84M215 34V84M247 52V84M279 63V84M310 66V84M341 63V84M373 52V84M405 34V84M470 29V84M500 49V84M530 63V84M560 72V84" stroke-width="3"/>'
pt=lambda y,a,w=816:' '.join(f'{"M" if x==0 else "L"}{x} {y+a*math.sin(x/13):.1f}' for x in range(0,w+3,3))
bridge=lambda c='#6fb0ff':f'<svg class="bridge" viewBox="0 0 620 96" fill="none" stroke="{c}">{BR}</svg>'
sea=f'<svg class="sea" viewBox="0 0 816 72" preserveAspectRatio="none"><path d="{pt(9,6)} L816 72 L0 72Z" fill="#25a9e0"/><path d="{pt(22,6)}" fill="none" stroke="#fff" stroke-width="3"/></svg>'
# river that closes a navy band: blue wave, then white paper
river=f'<svg class="river" viewBox="0 0 816 40" preserveAspectRatio="none"><path d="{pt(10,6)} L816 40 L0 40Z" fill="#25a9e0"/><path d="{pt(24,6)} L816 41 L0 41Z" fill="#fff"/></svg>'
uri=lambda s:"url('data:image/svg+xml,"+urllib.parse.quote(s)+"')"
bridge_bg=uri(f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 620 96" fill="none" stroke="#6fb0ff" stroke-opacity=".3">{BR}</svg>')
wave_bg=uri(f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 816 14" preserveAspectRatio="none"><path d="{pt(7,4)}" fill="none" stroke="#25a9e0" stroke-width="5"/></svg>')
NAVY='linear-gradient(100deg,#000d28,#0a1a3e 45%,#10265a)'
BAND=f'''.band{{position:relative;background:{NAVY};color:#fff;padding:.3in .6in .56in;display:flex;align-items:center;gap:.2in;overflow:hidden}}.band .logo{{width:.92in;height:.92in;border-radius:50%;background:#fff;box-shadow:0 0 0 3px #ffffff30;flex:none}}.band h1{{font-size:29pt;line-height:1.05;margin:0;letter-spacing:-.01em;color:#fff}}.band p{{margin:4px 0 0;font-size:12pt;font-weight:600;color:#fff}}.band p b{{color:#6fb0ff}}.band .bridge{{position:absolute;right:-.25in;bottom:.26in;width:4.3in;opacity:.26}}.band .river{{position:absolute;left:0;bottom:-1px;width:100%;height:.36in}}.band>div{{position:relative;z-index:1}}.band aside{{margin-left:auto;font-size:11pt;font-weight:600;align-self:flex-start;position:relative;z-index:1;background:#ffffff1c;border-radius:20px;padding:4px 12px}}'''
band=lambda t,sub='',tag='':f'<div class="band">{bridge()}{river}<img class="logo" src="{logo}"><div><h1>{t}</h1><p>George Street <b>Church of Christ</b>{sub}</p></div>{f"<aside>{tag}</aside>" if tag else ""}</div>'
PAGE=f'''@page{{size:8.5in 11in;margin:0}}*{{box-sizing:border-box}}body{{margin:0;font:12.5pt/1.32 {FONT};color:#1f2326;-webkit-print-color-adjust:exact}}section{{width:8.5in;height:11in;position:relative;overflow:hidden;break-after:page}}section:last-child{{break-after:auto}}.in{{padding:.06in .6in 0}}.sea{{position:absolute;left:0;bottom:0;width:8.5in;height:.6in}}footer{{position:absolute;left:.6in;right:.6in;bottom:.08in;font-size:10pt;font-weight:600;color:#08222f;display:flex;justify-content:space-between;z-index:2}}{BAND}'''

import json as _j; edify=_j.load(open('/home/claude/brand/web.json'))['logo']
