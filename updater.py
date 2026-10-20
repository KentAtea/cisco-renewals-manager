"""Manual local updater. Data files never included in or overwritten by update."""
from pathlib import Path
import io,zipfile,json,hashlib,tempfile,shutil,os,sys,time,subprocess
MAX_TOTAL=40_000_000
PROTECTED={'renewals.db','renewals.db-wal','renewals.db-shm'}
def validate_package(data,current):
 with zipfile.ZipFile(io.BytesIO(data)) as z:
  files=[i for i in z.infolist() if not i.is_dir()]
  if not files or sum(i.file_size for i in files)>MAX_TOTAL:raise ValueError('Ugyldig pakkestørrelse')
  names=[i.filename for i in files]
  if any('..' in Path(n).parts or n.startswith('/') or '\\' in n for n in names):raise ValueError('Ugyldige filstier')
  roots={n.split('/')[0] for n in names}
  if len(roots)!=1:raise ValueError('Ugyldig pakkestruktur')
  root=next(iter(roots));manifest=json.loads(z.read(root+'/manifest.json'))
  version=manifest['version']
  def parts(v):return tuple(map(int,v.split('.')))
  if parts(version)<=parts(current):raise ValueError('Pakken skal være nyere end v'+current)
  expected=manifest['files']
  actual={n[len(root)+1:] for n in names if n!=root+'/manifest.json'}
  if set(expected)!=actual or any(Path(n).name in PROTECTED for n in actual):raise ValueError('Manglende eller uventede programfiler')
  for name,digest in expected.items():
   if hashlib.sha256(z.read(root+'/'+name)).hexdigest()!=digest:raise ValueError('Pakkekontrol fejlede: '+name)
  return version

def stage_update(data,app_root,version):
 folder=Path(tempfile.mkdtemp(prefix='renewals_update_'))
 with zipfile.ZipFile(io.BytesIO(data)) as z:
  root=z.namelist()[0].split('/')[0]
  for entry in z.infolist():
   if entry.is_dir():continue
   relative=entry.filename[len(root)+1:]
   if not relative:continue
   target=folder/'new'/relative;target.parent.mkdir(parents=True,exist_ok=True);target.write_bytes(z.read(entry))
 # Script is outside application directory so it can replace app.py safely.
 runner=folder/'run_update.py'
 runner.write_text("from pathlib import Path\nimport os,sys,time,shutil,subprocess,traceback\nfolder=Path(__file__).parent\napp=Path(sys.argv[1])\nbackup=app.parent/(app.name+'_backup_'+time.strftime('%Y%m%d_%H%M%S'))\ntime.sleep(2)\ntry:\n backup.mkdir(exist_ok=False)\n for src in (folder/'new').iterdir():\n  if src.name=='manifest.json':continue\n  dst=app/src.name\n  if dst.exists():\n   if dst.is_dir():shutil.copytree(dst,backup/src.name)\n   else:shutil.copy2(dst,backup/src.name)\n  if src.is_dir():\n   if dst.exists():shutil.rmtree(dst)\n   shutil.copytree(src,dst)\n  else:shutil.copy2(src,dst)\n for db_name in ('renewals.db','renewals.db-wal','renewals.db-shm'):\n  if (app/db_name).exists():shutil.copy2(app/db_name,backup/db_name)\n (folder/'update_result.txt').write_text('OK. Backup: '+str(backup))\n subprocess.Popen([sys.executable,str(app/'app.py')],cwd=str(app),creationflags=getattr(subprocess,'CREATE_NEW_PROCESS_GROUP',0))\nexcept Exception:\n (folder/'update_result.txt').write_text(traceback.format_exc())\n for src in backup.glob('*'):\n  if src.name.startswith('renewals.db'):continue\n  dst=app/src.name\n  if src.is_dir():\n   if dst.exists():shutil.rmtree(dst)\n   shutil.copytree(src,dst)\n  else:shutil.copy2(src,dst)\n subprocess.Popen([sys.executable,str(app/'app.py')],cwd=str(app),creationflags=getattr(subprocess,'CREATE_NEW_PROCESS_GROUP',0))\n")
 return runner
