import sys, sqlite3, tempfile
sys.path.insert(0, sys.argv[1]); import subscriptions as S
T='testdata/'; db=tempfile.mktemp(suffix='.db'); S.setup(db)
imp=lambda f:S.save(db,f,S.parse_file(open(T+f,'rb').read(),f))
imp('synth_workbench.xlsx'); imp('synth_internt_subscriptions.xlsx')
S.edit(db,'Sub900001','notice','Manuel note i værktøjet')
imp('synth_internt_subscriptions.xlsx'); imp('synth_workbench.xlsx')
with sqlite3.connect(db) as c: print('Manuel note bevares efter genimport:',c.execute("SELECT agent,status,notice FROM sub_rows WHERE sub_id='Sub900001'").fetchone())
