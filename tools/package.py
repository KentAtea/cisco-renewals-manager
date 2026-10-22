"""Byg en opdateringspakke (ZIP) til Indstillinger -> Opdatér programmet.
Brug: python tools/package.py . 1.19.0   (skriver release/Cisco_Renewals_Manager_v<version>.zip)
Tests, testdata, databaser, logs og backups kommer aldrig med i pakken."""
import hashlib, json, os, sys, zipfile, shutil
src,ver=sys.argv[1],sys.argv[2]; root='Cisco_Renewals_Manager_v'+ver
SKIP_DIRS={'__pycache__','backups','.git','tests','testdata','tools','release','tdb','shots','kamtest','.github'}
SKIP_FILES={'renewals.db','renewals.db-wal','renewals.db-shm','manifest.json','.gitignore','.gitattributes','update_status.json','OPDATERING_FEJLEDE_LÆS_MIG.txt'}
for junk in ('__pycache__',):
    pth=os.path.join(src,junk)
    if os.path.isdir(pth): shutil.rmtree(pth)
files=[]
for d,dirs,names in os.walk(src):
    dirs[:]=[x for x in dirs if x not in SKIP_DIRS]
    for n in names:
        rel=os.path.relpath(os.path.join(d,n),src).replace(os.sep,'/')
        if rel in SKIP_FILES or n.endswith(('.log','.pyc','.db')) or (d==src and n.endswith('.png') and n not in ('atea-logo.png','cisco-logo.png')): continue
        files.append(rel)
files.sort()
man={'version':ver,'files':{f:hashlib.sha256(open(os.path.join(src,f),'rb').read()).hexdigest() for f in files}}
open(os.path.join(src,'manifest.json'),'w',encoding='utf-8').write(json.dumps(man,indent=2)+'\n')
os.makedirs('release',exist_ok=True);out='release/'+root+'.zip'
with zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED) as z:
    for f in files+['manifest.json']: z.write(os.path.join(src,f),root+'/'+f)
print(out,os.path.getsize(out),'bytes,',len(files)+1,'filer, heraf i undermapper:',sum('/' in f for f in files))
