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
   # v1.28.0 (#52): bevar Mac-/Linux-filrettigheder fra pakken (fx eksekverbar START_MAC.command). Ingen virkning på Windows.
   mode=(entry.external_attr>>16)&0o777
   if mode and os.name!='nt':
    try:target.chmod(mode|0o600)
    except OSError:pass
 # Scriptet ligger uden for programmappen, så app.py kan udskiftes. Fejlrettelse 22-10-2026: selve forløbet ligger i
 # update_runner.py (forhåndskontrol, sikkerhedskopi, ingen sletning af mapper, gentagne forsøg ved lås og en gendannelse,
 # der aldrig giver op ved første fejl).
 runner=folder/'run_update.py'
 runner.write_text((Path(__file__).parent/'update_runner.py').read_text(encoding='utf-8'),encoding='utf-8')
 return runner
