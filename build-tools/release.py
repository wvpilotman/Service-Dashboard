# python3 release.py <setup.exe> <version> <base url of the file> <out.json>
# Writes the signed details that the Update button reads. The private key stays off GitHub.
import sys,os,re,json,base64,hashlib,subprocess,datetime
exe,ver,url,out=sys.argv[1:5]; KEY=os.environ.get('UPDATE_KEY','/home/claude/keys/update-key.pem')
hist=open(os.environ.get('HISTORY','/home/claude/Church Stream Dashboard/Version history.txt'),encoding='utf8').read().replace('\r','')
notes=''.join(re.split(r'(?m)^(?=VERSION \d)',hist)[1:9]); b=open(exe,'rb').read()
data=json.dumps(dict(version=ver,size=len(b),sha256=hashlib.sha256(b).hexdigest(),url=url,date=str(datetime.date.today()),notes=notes)).encode()
sig=subprocess.run(['openssl','dgst','-sha256','-sign',KEY],input=data,capture_output=True,check=True).stdout
json.dump(dict(data=base64.b64encode(data).decode(),sig=base64.b64encode(sig).decode()),open(out,'w'))
