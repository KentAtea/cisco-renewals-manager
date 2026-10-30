"""Byg en opdateringspakke (ZIP) til Indstillinger -> Opdatér programmet.
Brug: python tools/package.py . 1.19.0   (skriver release/Cisco_Renewals_Manager_v<version>.zip)
Tests, testdata, databaser, logs og backups kommer aldrig med i pakken."""
import hashlib, json, os, sys, zipfile, shutil, time
src,ver=sys.argv[1],sys.argv[2]; root='Cisco_Renewals_Manager_v'+ver
SKIP_DIRS={'__pycache__','backups','.git','tests','testdata','tools','release','tdb','shots','kamtest','.github','.venv'}
# #183 (v1.40.0): værktøjet til glemt administratorkode skal findes på brugerens pc – de øvrige værktøjer kommer ikke med
INCLUDE_TOOLS={'tools/nulstil_admin.py'}
SKIP_FILES={'requirements-dev.txt','renewals.db','renewals.db-wal','renewals.db-shm','manifest.json','.gitignore','.gitattributes','update_status.json','OPDATERING_FEJLEDE_LÆS_MIG.txt'}
for junk in ('__pycache__',):
    pth=os.path.join(src,junk)
    if os.path.isdir(pth): shutil.rmtree(pth)
files=[]
for d,dirs,names in os.walk(src):
    dirs[:]=[x for x in dirs if x not in SKIP_DIRS or (d==src and x=='tools')]   # #183: kun tools/nulstil_admin.py (se nedenfor)
    for n in names:
        rel=os.path.relpath(os.path.join(d,n),src).replace(os.sep,'/')
        if rel.startswith('tools/') and rel not in INCLUDE_TOOLS: continue
        if rel in SKIP_FILES or n.endswith(('.log','.pyc','.db')) or (d==src and n.endswith('.png') and n not in ('atea-logo.png','cisco-logo.png')): continue
        files.append(rel)
files.sort()
def data(f):
    # v1.29.0 (#52): Mac-startfiler skal have Unix-linjeskift (ellers kan de ikke køres), også hvis pakken bygges på Windows
    b=open(os.path.join(src,f),'rb').read()
    return b.replace(b'\r\n',b'\n') if f.endswith('.command') else b
man={'version':ver,'files':{f:hashlib.sha256(data(f)).hexdigest() for f in files}}
open(os.path.join(src,'manifest.json'),'w',encoding='utf-8').write(json.dumps(man,indent=2)+'\n')
os.makedirs('release',exist_ok=True);out='release/'+root+'.zip'
with zipfile.ZipFile(out,'w',zipfile.ZIP_DEFLATED) as z:
    for f in files+['manifest.json']:
        info=zipfile.ZipInfo(root+'/'+f,date_time=time.localtime(os.path.getmtime(os.path.join(src,f)))[:6])
        info.compress_type=zipfile.ZIP_DEFLATED
        # Rettighederne nedenfor er Unix-rettigheder. Uden "Unix" som oprindelsessystem (3) ignorerer Mac'ens udpakning dem –
        # og Pythons zipfile sætter selv "MS-DOS" (0), når pakken bygges på Windows (review af PR #53).
        info.create_system=3
        # Mac: .command-filer pakkes som eksekverbare (rwxr-xr-x), øvrige som almindelige filer. Windows ignorerer det.
        info.external_attr=((0o100755 if f.endswith('.command') else 0o100644)<<16)
        z.writestr(info,data(f) if f!='manifest.json' else open(os.path.join(src,f),'rb').read())
print(out,os.path.getsize(out),'bytes,',len(files)+1,'filer, heraf i undermapper:',sum('/' in f for f in files))
