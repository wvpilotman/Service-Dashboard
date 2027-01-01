# Sizes the official Edify pictures for each place they are used. They are only cropped to their margin and scaled, never redrawn.
import io,base64,struct,json
from PIL import Image
B='/home/claude/brand/'; I='/home/claude/installer/'
icon=Image.open(B+'Edify icon.png').convert('RGB'); logo=Image.open(B+'Edify logo.png').convert('RGB')
white=lambda im:im.point(lambda v:255 if v>=250 else v)   # the scan's near-white becomes the page's white, so no edge shows
icon,logo=white(icon),white(logo)
mark=icon.crop((72,90,1156,1174)) ; assert mark.size==(1084,1084)   # small sizes lose some of the empty margin, so the mark stays readable
def ic(n): return (mark if n<=48 else icon).resize((n,n),Image.LANCZOS)
def png(im): o=io.BytesIO(); im.save(o,'PNG',optimize=True); return o.getvalue()
sizes=[16,20,24,32,40,48,64,96,128,256]; p=[png(ic(n)) for n in sizes]; off=6+16*len(p); h=struct.pack('<HHH',0,1,len(p)); d=b''
def bmp(n):   # Windows' older places want plain pictures at the small sizes
    im=ic(n).convert('RGBA'); px=im.transpose(Image.FLIP_TOP_BOTTOM).tobytes('raw','BGRA'); row=((n+31)//32)*4
    return struct.pack('<IiiHHIIiiII',40,n,n*2,1,32,0,len(px)+row*n,0,0,0,0)+px+b'\0'*(row*n)
for n,b in zip(sizes,p):
    if n<256: b=bmp(n)
    h+=struct.pack('<BBBBHHII',n%256,n%256,0,0,1,32,len(b),off); off+=len(b); d+=b
open(I+'edify.ico','wb').write(h+d)
full=logo.crop((190,130,2012,614))   # the whole logo with an even margin
def uri(im,q=None):
    if q: o=io.BytesIO(); im.save(o,'WEBP',quality=q,method=6); return 'data:image/webp;base64,'+base64.b64encode(o.getvalue()).decode()
    return 'data:image/png;base64,'+base64.b64encode(png(im)).decode()
w=900; L=full.resize((w,round(w*full.height/full.width)),Image.LANCZOS)
json.dump({'logo':uri(L,92),'icon':uri(ic(128)),'small':uri(ic(48)),'w':L.width,'h':L.height},open('/home/claude/brand/web.json','w'))
L.save(B+'logo-900.png'); ic(256).save(B+'icon-256.png')
print('ico',len(h+d),'logo',L.size,{k:len(v) for k,v in json.load(open('/home/claude/brand/web.json')).items() if isinstance(v,str)})
