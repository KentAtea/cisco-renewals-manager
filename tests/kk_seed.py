"""#295 PR A2: testhjælper – Kundekartoteket bygger på Navision-debitorer, så en test uden QS-fil har ingen kundekort.
place(db, {debitor: (navn, [Cisco-konto, …])}) registrerer opdigtede debitorer (som QS-importen gør) og placerer Cisco-
kontiene på dem (som "Placér på debitor…" i fanen Uden debitor, E7). Overblikket bygges om ved næste kald til
/api/renewal (kk_meta.rev indgår i kontrolnøglen). Kun opdigtede data."""
import datetime
import os
import sqlite3
import sys

sys.path.insert(0, os.path.abspath('.'))   # programmets moduler (testene køres fra repo-roden)


def place(db, mapping):
    now = datetime.datetime.now().isoformat(timespec='seconds')
    import kundekort
    with sqlite3.connect(db, timeout=30) as c:
        kundekort.setup(c)
        for no, (name, accounts) in mapping.items():
            c.execute("INSERT OR IGNORE INTO kk_debitors(debitor_no,name,first_seen,updated) VALUES(?,?,?,?)", (no, name, now, now))
            for cid in accounts:
                c.execute("INSERT INTO kk_acc_places(customer_id,debitor_no,source,op,added,actor) VALUES(?,?,'user','test',?,'test')", (cid, no, now))
        c.execute("INSERT INTO kk_meta(k,v) VALUES('rev','1') ON CONFLICT(k) DO UPDATE SET v=CAST(CAST(v AS INTEGER)+1 AS TEXT)")
