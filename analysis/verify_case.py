"""Independent verification from the raw CSV. Does not import the workbook generator."""
import csv, sqlite3, pathlib, math, json, sys, argparse
import openpyxl
ROOT=pathlib.Path(__file__).resolve().parents[1]
a=argparse.ArgumentParser();a.add_argument('--workbook',default=str(ROOT/'Retail_Profitability_Returns.xlsx'));a.add_argument('--output',default=str(ROOT/'analysis/qa_results.json'));args=a.parse_args()
db=sqlite3.connect(':memory:');db.row_factory=sqlite3.Row
db.execute('CREATE TABLE raw(seq INT,id TEXT,d TEXT,r TEXT,c TEXT,ch TEXT,u INT,p REAL,disc REAL,cost REAL,ret INT,out REAL,handle REAL)')
with (ROOT/'data/raw_orders.csv').open() as f:
 for i,x in enumerate(csv.reader(f)):
  if i==0:continue
  db.execute('INSERT INTO raw VALUES(?,?,?,?,?,?,?,?,?,?,?,?,?)',[i,*x])
db.executescript("""
CREATE VIEW normalized AS SELECT seq,id,d,substr(d,1,7) m,
 upper(substr(trim(r),1,1))||lower(substr(trim(r),2)) r,
 upper(substr(trim(c),1,1))||lower(substr(trim(c),2)) c,
 ch,u,p,disc,cost,ret,out,handle FROM raw;
CREATE VIEW eligible AS SELECT * FROM normalized WHERE r IN ('Central','East','North','South','West')
 AND c IN ('Apparel','Electronics','Home','Sports') AND u>0 AND ret>=0 AND ret<=u AND disc>=0 AND disc<1
 AND p>=0 AND cost>=0 AND out>=0 AND handle>=0;
CREATE VIEW valid AS SELECT e.* FROM eligible e JOIN (SELECT id,min(seq) seq FROM eligible GROUP BY id) f USING(id,seq);
CREATE VIEW metrics AS SELECT *,round(u*p*(1-disc),2) gross,round(ret*p*(1-disc),2) refund,
 round(u*p*(1-disc),2)-round(ret*p*(1-disc),2) net,
 round((u-ret)*cost,2) cogs,round(ret*handle,2) handling,
 round(u*p*(1-disc),2)-round(ret*p*(1-disc),2)-round((u-ret)*cost,2)-out-round(ret*handle,2) profit FROM valid;
""")
def query(r='All',c='All',m='All'):
 q=db.execute("SELECT coalesce(sum(gross),0),coalesce(sum(refund),0),coalesce(sum(net),0),coalesce(sum(profit),0),coalesce(sum(u),0),coalesce(sum(ret),0) FROM metrics WHERE (?='All' OR r=?) AND (?='All' OR c=?) AND (?='All' OR m=?)",(r,r,c,c,m,m)).fetchone()
 x=list(q);x+=[x[5]/x[4] if x[4] else 0,x[3]/x[2] if x[2] else 0];return x
f=openpyxl.load_workbook(args.workbook,data_only=False);v=openpyxl.load_workbook(args.workbook,data_only=True)
assert db.execute('SELECT count(*) FROM raw').fetchone()[0]==1216
assert db.execute('SELECT count(*) FROM valid').fetchone()[0]==1200
assert db.execute('SELECT count(*) FROM eligible').fetchone()[0]==1212
assert v['Raw'].max_row==1217 and v['Clean'].max_row==1201
checks=0
def eq(a,b):
 global checks
 assert math.isclose(float(a),float(b),abs_tol=1e-7,rel_tol=1e-10),(a,b)
 checks+=1
manual=list(db.execute('SELECT id,m,gross,refund,net,cogs,handling,profit,u-ret kept FROM metrics ORDER BY seq'))
for i,z in enumerate(manual,2):
 assert z['id']==v['Clean'].cell(i,1).value
 assert z['m']==v['Clean'].cell(i,13).value
 for col,name in zip(range(14,21),['gross','refund','net','cogs','handling','profit','kept']):
  eq(v['Clean'].cell(i,col).value,z[name]);assert f['Clean'].cell(i,col).data_type=='f'
 assert f['Clean'].cell(i,13).data_type=='f'
sel=[v['Dashboard'][f'B{i}'].value for i in range(4,7)]
assert all(x is not None for x in sel)
def verify_table(rows,dim):
 for row in rows:
  s=list(sel)
  if dim is not None:s[dim]=v['Summary'].cell(row,1).value
  expected=query(*s)
  for col,x in enumerate(expected,2):
   assert f['Summary'].cell(row,col).data_type=='f'
   eq(v['Summary'].cell(row,col).value,x)
verify_table([3],None);verify_table(range(8,20),2);verify_table(range(24,29),0);verify_table(range(33,37),1)
s=query(*sel)
for addr,num in zip(['A9','E9','I9','M9'],[s[2],s[3],s[6],s[7]]):eq(v['Dashboard'][addr].value,num);assert f['Dashboard'][addr].data_type=='f'
assert len(f['Dashboard']._charts)==3
# Check real workbook formula ranges and dropdowns; no mistakes hidden behind formula errors.
assert len(f['Dashboard'].data_validations.dataValidation)==3
assert all(c.data_type!='e' for sh in v for row in sh for c in row)
assert '(1-H2)' in f['Clean']['N2'].value and 'SUMIFS(Clean!$P$2:$P$1201' in f['Summary']['D3'].value
def breakdown(dim,labels):
 return {x:query(*(['All']*dim+[x]+['All']*(2-dim))) for x in labels}
allstats={'overall':query(),'region':breakdown(0,['Central','East','North','South','West']),'category':breakdown(1,['Apparel','Electronics','Home','Sports']),'month':breakdown(2,[f'2025-{i:02}' for i in range(1,13)])}
out={'status':'PASS','raw_rows':1216,'eligible_before_dedup':1212,'accepted_lines':1200,'duplicates_excluded':12,'invalid_excluded':4,'cached_numeric_cells_verified':checks,'selection':sel,'metrics_order':['gross','refund','net','profit','units','returned_units','return_rate','contribution_margin'],'metrics':allstats,'selected':s,'note':'Independent SQLite transformation from raw CSV; compared each clean formula cache and each summary and dashboard KPI cache; checked 3 charts, 3 validations, formula presence and cached error absence. Excel engine recalc not claimed by this test.'}
pathlib.Path(args.output).write_text(json.dumps(out,indent=2));print(json.dumps({k:v for k,v in out.items() if k!='metrics'},indent=2))
