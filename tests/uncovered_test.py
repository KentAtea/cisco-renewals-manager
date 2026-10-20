import sys,os,sqlite3,openpyxl,io
build=sys.argv[1] if len(sys.argv)>1 else '.';asset=os.path.abspath(sys.argv[2] if len(sys.argv)>2 else 'testdata/synth_ccwr_services.xlsx')
build=os.path.abspath(build);asset=os.path.abspath(asset);sys.path.insert(0,build);os.chdir(build)
import ccwr_lines,finder
os.makedirs('tdb',exist_ok=True);db=os.path.abspath('tdb/u.db');ccwr_lines.setup(db)
hdr=next([c for c in r] for r in openpyxl.load_workbook(asset,read_only=True).active.iter_rows(values_only=True) if r and 'Product /Offer Name' in r)
def xl(rows):
    wb=openpyxl.Workbook();ws=wb.active;ws.append(['Report']);ws.append([]);ws.append(['Date','19-Oct-2026']);ws.append([]);ws.append(hdr)
    for r in rows:ws.append([r.get(h,'') for h in hdr])
    b=io.BytesIO();wb.save(b);return b.getvalue()
def line(i,cust,**kw):
    d={'Product /Offer Name':'C9300-48P','Subscription ID/Contract Number':'9000%d'%i,'Status':'ACTIVE','End Date':'01-Jan-2027','PAK/Serial Number':'FOC%05d'%i,'Instance Number':str(1000+i),'Service SKU':'CON-SNT-C9300','Service Level/Offer Type':'SNT','End Customer ID':cust,'End Customer Name':'Kunde '+cust,'Item Type':'CHASSIS'};d.update(kw);return d
full=[line(i,str(100+i%10)) for i in range(40)]
p=ccwr_lines.preview(db,xl(full),'full.xlsx');print('full preview',p['counts']['service'],p['suggested'],p['partial'])
print('confirm',ccwr_lines.confirm(db,p['token'],'full.xlsx','',p['suggested'] if p['suggested']!='auto' else '')['counts'])
# asset export for ONE customer: 2 covered + 2 never covered
part=[line(1,'101'),line(11,'101'),line(90,'101',**{'Subscription ID/Contract Number':'','Status':'NEVER COVERED','End Date':'','Service SKU':'','Service Level/Offer Type':'','PAK/Serial Number':'Q2MW-TEST-0001'}),
      line(91,'101',**{'Subscription ID/Contract Number':'','Status':'NEVER COVERED','End Date':'','Service SKU':'','Service Level/Offer Type':'','PAK/Serial Number':'Q2MW-TEST-0002'})]
p=ccwr_lines.preview(db,xl(part),'assets.xlsx');print('part preview',p['counts'],p['suggested'],p['partial'])
r=ccwr_lines.confirm(db,p['token'],'assets.xlsx','','service');print('part confirm',r['counts'],r['partial'],r['not_in_latest'])
c=sqlite3.connect(db)
print('service in_latest',c.execute("select count(*) from ccwr_lines where category='service' and in_latest=1").fetchone()[0],'of 40')
print('uncovered',c.execute("select count(*) from ccwr_lines where category='uncovered'").fetchone()[0])
f=finder.find(db,'Q2MWTEST0001');print('find',f['total'],[(x['view'],x['why']) for x in f['ccwr']])
assert c.execute("select count(*) from ccwr_lines where category='service' and in_latest=1").fetchone()[0]==40,'service lines must stay'
# v1.20.1: Term Software export with "Minor Lines": software minor lines without contract (NEVER COVERED) are licence parts
sw=dict(**{'Subscription ID/Contract Number':'','Status':'NEVER COVERED','End Date':'','Service SKU':'','Service Level/Offer Type':'','Item Type':'SOFTWARE','Major/Minor':'Minor','Parent Instance Number':'1001'})
row=lambda **kw:{k:kw.get(v,'') for k,v in ccwr_lines.FIELDS.items()}
assert ccwr_lines.classify(row(**sw))=='license','software minor NEVER COVERED must be a licence line, not an uncovered device'
assert ccwr_lines.classify(row(**dict(sw,**{'Item Type':'CHASSIS','Major/Minor':'Major'})))=='uncovered','hardware NEVER COVERED stays uncovered'
assert ccwr_lines.classify(row(**dict(sw,**{'Major/Minor':'Major'})))=='uncovered','software major NEVER COVERED unchanged'
p=ccwr_lines.preview(db,xl([line(200,'105',**sw)]),'CCWR_Licenser.xlsx');print('software minor preview',p['counts'])
assert p['counts'].get('uncovered',0)==0 and p['counts'].get('license')==1
ccwr_lines.cancel(db,p['token'])
print('OK')
