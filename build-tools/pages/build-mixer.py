import re
R='/home/claude/Church Stream Dashboard/app/'
hl=re.search(r'id="logo"[^>]*src="(data:image[^"]+)"',open(R+'home.html',encoding='utf8').read())[1]
s=open('/tmp/mx/mixer.src.html',encoding='utf8').read().replace('HEAD_LOGO',hl); open(R+'mixer.html','w',encoding='utf8').write(s); print(len(s))
