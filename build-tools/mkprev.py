import base64
h=open('/home/claude/Church Stream Dashboard/app/home.html',encoding='utf8').read(); i=open('/home/claude/Church Stream Dashboard/app/index.html','rb').read()
q=open('/home/claude/Church Stream Dashboard/app/pamphlet.html','rb').read(); c="const PAMPHLET_PREVIEW = '';"; assert h.count(c)==1; h=h.replace(c,"const PAMPHLET_PREVIEW = '"+base64.b64encode(q).decode()+"';")
q=open('/home/claude/Church Stream Dashboard/app/signs.html','rb').read(); c="const SIGNS_PREVIEW = '';"; assert h.count(c)==1; h=h.replace(c,"const SIGNS_PREVIEW = '"+base64.b64encode(q).decode()+"';")
q=open('/home/claude/Church Stream Dashboard/app/mixer.html','rb').read(); c="const MIXER_PREVIEW = '';"; assert h.count(c)==1; h=h.replace(c,"const MIXER_PREVIEW = '"+base64.b64encode(q).decode()+"';")
q=open('/home/claude/Church Stream Dashboard/app/present.html','rb').read(); c="const POWERPOINT_PREVIEW = '';"; assert h.count(c)==1; h=h.replace(c,"const POWERPOINT_PREVIEW = '"+base64.b64encode(q).decode()+"';")
q=open('/home/claude/Church Stream Dashboard/app/dvd.html','rb').read(); c="const DVD_PREVIEW = '';"; assert h.count(c)==1; h=h.replace(c,"const DVD_PREVIEW = '"+base64.b64encode(q).decode()+"';")
q=open('/home/claude/Church Stream Dashboard/app/songs.html','rb').read(); c="const SONGS_PREVIEW = '';"; assert h.count(c)==1; h=h.replace(c,"const SONGS_PREVIEW = '"+base64.b64encode(q).decode()+"';")
import json
c="const NEWS_PREVIEW = '';"; assert h.count(c)==1; h=h.replace(c,'const NEWS_PREVIEW = '+json.dumps(open('/home/claude/Church Stream Dashboard/Version history.txt',encoding='utf8').read().replace('\r\n','\n')[:6000]).replace('</','<\\/')+';')
a="const STREAM_PREVIEW = '';"; assert h.count(a)==1
open('/home/claude/Dashboard preview.html','w',encoding='utf8').write(h.replace(a,"const STREAM_PREVIEW = '"+base64.b64encode(i).decode()+"';"))
