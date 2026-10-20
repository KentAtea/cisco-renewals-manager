import sys, sqlite3, tempfile, os
sys.path.insert(0, sys.argv[1]); import subscriptions as S
T='testdata/'
def run(order):
    db=tempfile.mktemp(suffix='.db'); S.setup(db)
    for f in order:
        b=open(T+f,'rb').read(); S.save(db,f,S.parse_file(b,f))
    with sqlite3.connect(db) as c: r=c.execute("SELECT agent,status,notice FROM sub_rows WHERE sub_id='Sub900001'").fetchone()
    os.remove(db); return r
W='synth_workbench.xlsx'; I='synth_internt_subscriptions.xlsx'
print('Kode:',sys.argv[1].split('/')[-1])
print('  Internt ark først, så Workbench :',run([I,W]))
print('  Workbench først, så internt ark :',run([W,I]))
print('  Workbench, internt, Workbench   :',run([W,I,W]))
