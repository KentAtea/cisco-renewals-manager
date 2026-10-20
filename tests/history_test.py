import sys,os,io,sqlite3,openpyxl
build=os.path.abspath(sys.argv[1] if len(sys.argv)>1 else '.');asset=os.path.abspath('testdata/synth_ccwr_services.xlsx');sys.path.insert(0,build);os.chdir(build)
import ccwr_lines,history
os.makedirs('tdb',exist_ok=True);db=os.path.abspath('tdb/h.db')
if os.path.exists(db):os.remove(db)
ccwr_lines.setup(db)
hdr=next([c for c in r] for r in openpyxl.load_workbook(asset,read_only=True).active.iter_rows(values_only=True) if r and 'Product /Offer Name' in r)
def xl(rows):
    wb=openpyxl.Workbook();ws=wb.active;ws.append(['Report']);ws.append([]);ws.append(['Date','19-Oct-2026']);ws.append([]);ws.append(hdr)
    for r in rows:ws.append([r.get(h,'') for h in hdr])
    b=io.BytesIO();wb.save(b);return b.getvalue()
def line(i,**kw):
    d={'Product /Offer Name':'C9300-48P','Subscription ID/Contract Number':'9000%d'%i,'Status':'ACTIVE','End Date':'01-Jan-2027','PAK/Serial Number':'FOC%05d'%i,'Instance Number':str(1000+i),'Service SKU':'CON-SNT-C9300','Service Level/Offer Type':'SNT','End Customer ID':str(100+i%5),'End Customer Name':'Kunde','Item Type':'CHASSIS'};d.update(kw);return d
def imp(rows,name):
    p=ccwr_lines.preview(db,xl(rows),name);return ccwr_lines.confirm(db,p['token'],name,'','service')
r1=imp([line(i) for i in range(20)],'f1.xlsx');print('1. import',r1['history'])
rows=[line(i) for i in range(20) if i!=19]
rows[0]=line(0,**{'End Date':'01-Jan-2028','Subscription ID/Contract Number':'95550'})   # renewed: new contract + later date
rows[1]=line(1,Status='SIGNED')
rows.append(line(30))
r2=imp(rows,'f2.xlsx');print('2. import',r2['history'])
c=sqlite3.connect(db);print(c.execute("select field,old,new from ccwr_history order by id").fetchall())
print(history.summary(db)['imports'][0])
h=r2['history'];assert h['end_forward']==1 and h['status']==1 and h['contract']==1 and h['new']==1 and h['gone']==1,h
print('OK')
