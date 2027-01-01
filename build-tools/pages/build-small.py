# builds the three small pages
import re,json
A='/home/claude/Church Stream Dashboard/app/'; W=json.load(open('/home/claude/brand/web.json')); hl=re.search(r'id="logo"[^>]*src="(data:image[^"]+)"',open(A+'home.html',encoding='utf8').read())[1]
for n in ('present','dvd','songs'):
    s=open(f'/tmp/{n}.src.html',encoding='utf8').read().replace('HEAD_LOGO',hl).replace('EDIFY_ICON',W['icon']).replace('EDIFY_SMALL',W['small']); open(A+n+'.html','w',encoding='utf8').write(s)
print('small pages built')
