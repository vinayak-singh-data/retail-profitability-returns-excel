"""Synthetic retail case, deterministic data & Excel with cached formula results."""
from pathlib import Path
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
import csv, random, collections, json, argparse
import xlsxwriter
ROOT=Path(__file__).resolve().parents[1]
REGIONS=['Central','East','North','South','West']
CATS=['Apparel','Electronics','Home','Sports']
MONTHS=[f'2025-{m:02}' for m in range(1,13)]
HEAD=['Line ID','Order date','Region','Category','Channel','Units','Unit price','Discount rate','Unit cost','Returned units','Outbound cost','Return handling / unit']
D=Decimal
def money(x):return D(str(x)).quantize(D('.01'),rounding=ROUND_HALF_UP)
def csvwrite(path, rows, headers):
 with path.open('w',newline='',encoding='utf8') as f:
  wr=csv.writer(f);wr.writerow(headers);wr.writerows(rows)
def generate():
 rng=random.Random(271828);raw=[]
 for i in range(1,1201):
  month=(i-1)//100+1
  cat=rng.choices(CATS,weights=[32,22,26,20])[0];region=rng.choices(REGIONS,weights=[14,24,19,20,23])[0]
  channel=rng.choice(['Online','Store']);u=rng.randint(1,5)
  p={'Apparel':(25,75),'Electronics':(100,300),'Home':(30,120),'Sports':(25,110)}[cat]
  price=D(rng.randrange(p[0],p[1]+1));disc=D(rng.choice([0,0,5,10,15,20,25]))/100
  cost=money(price*D(str({'Apparel':.43,'Electronics':.72,'Home':.54,'Sports':.48}[cat]))+D(rng.randint(-5,5)))
  prob={'Apparel':.24,'Electronics':.12,'Home':.09,'Sports':.07}[cat]+(.06 if channel=='Online' else 0)
  ret=rng.randint(1,u) if rng.random()<prob else 0
  outbound=D(rng.randrange(4,12)) if channel=='Online' else D(1)
  handle=D(8 if cat=='Electronics' else 4)
  r=region.lower()+' ' if i%17==0 else region; c=' '+cat.upper() if i%23==0 else cat
  raw.append([f'L{i:05}',f'2025-{month:02}-{rng.randint(1,28):02}',r,c,channel,u,price,disc,cost,ret,outbound,handle])
 raw += [list(raw[i]) for i in range(0,1200,100)]
 # Explicit malformed source rows. No personal data, one unique reason each.
 for ident,changes in [('BAD01',{5:0}),('BAD02',{9:8,5:2}),('BAD03',{2:'Unknown'}),('BAD04',{7:D('1.50')})]:
  item=list(raw[0]);item[0]=ident
  for k,v in changes.items():item[k]=v
  raw.append(item)
 csvwrite(ROOT/'data/raw_orders.csv',raw,HEAD)
 clean=[];audit=[];seen=set()
 for n,row in enumerate(raw,2):
  x=list(row);x[2]=str(x[2]).strip().title();x[3]=str(x[3]).strip().title()
  ident=x[0]
  reason=''
  if ident in seen:reason='Duplicate line ID (exact duplicate in this dataset)'
  elif x[2] not in REGIONS or x[3] not in CATS:reason='Invalid region/category'
  elif x[5]<=0:reason='Nonpositive units'
  elif not 0<=x[9]<=x[5]:reason='Returned units outside allowed range'
  elif not 0<=x[7]<1:reason='Discount outside [0, 1)'
  elif min(x[6],x[8],x[10],x[11])<0:reason='Negative monetary field'
  if reason:audit.append([n,ident,'EXCLUDED',reason]);continue
  seen.add(ident);clean.append(x)
  if row[2]!=x[2] or row[3]!=x[3]:audit.append([n,ident,'NORMALIZED','Trimmed spaces / standardized region or category case'])
 csvwrite(ROOT/'data/clean_orders.csv',clean,HEAD)
 csvwrite(ROOT/'data/cleaning_log.csv',audit,['CSV row','Line ID','Action','Reason'])
 return raw,clean,audit
def calcs(x):
 u,p,d,c,r,out,h=[D(str(t)) for t in x[5:12]]
 gross=money(u*p*(1-d));refund=money(r*p*(1-d));net=gross-refund
 cogs=money((u-r)*c);handling=money(r*h);profit=net-cogs-out-handling
 return [x[1][:7],gross,refund,net,cogs,handling,profit,u-r]
def stats(rows):
 vals=[(x,calcs(x)) for x in rows]
 return [sum((v[1] for x,v in vals),D(0)),sum((v[2] for x,v in vals),D(0)),sum((v[3] for x,v in vals),D(0)),sum((v[6] for x,v in vals),D(0)),sum(x[5] for x,v in vals),sum(x[9] for x,v in vals)]
def metric(s):return [s[0],s[1],s[2],s[3],s[4],s[5],s[5]/s[4] if s[4] else 0,s[3]/s[2] if s[2] else 0]
def build(raw,clean,audit,output,selection):
 w=xlsxwriter.Workbook(output);w.set_properties({'title':'Retail Profitability & Returns | Educational Portfolio Case','author':'Portfolio case study','comments':'Synthetic data only; no employer or customer information.'});w.set_calc_mode('auto')
 bg='#F1F5F5';navy='#183442';teal='#087E84';orange='#B55A33';text='#263D44';gray='#547078'
 title=w.add_format({'bold':True,'font_size':22,'font_color':'white','bg_color':navy,'valign':'vcenter'})
 sub=w.add_format({'font_color':gray,'italic':True,'font_size':10,'text_wrap':True,'valign':'vcenter'})
 head=w.add_format({'bold':True,'font_color':'white','bg_color':navy,'border':0,'text_wrap':True,'valign':'vcenter'})
 cur=w.add_format({'num_format':'$#,##0.00;[Red]($#,##0.00);$0.00','font_color':text}); pct=w.add_format({'num_format':'0.0%','font_color':text}); dt=w.add_format({'num_format':'yyyy-mm-dd'});intf=w.add_format({'num_format':'#,##0'})
 cardlab=w.add_format({'font_size':11,'bold':True,'font_color':gray,'bg_color':'#E4EDEE','align':'center','valign':'vcenter'})
 cardmoney=w.add_format({'font_size':23,'bold':True,'font_color':navy,'bg_color':'#E4EDEE','align':'center','valign':'vcenter','num_format':'$#,##0;[Red]($#,##0)'})
 cardpct=w.add_format({'font_size':23,'bold':True,'font_color':navy,'bg_color':'#E4EDEE','align':'center','valign':'vcenter','num_format':'0.0%'})
 inputf=w.add_format({'bg_color':'#FFF1D6','font_color':navy,'bold':True,'border':1,'border_color':'#BCCAC9'})
 note=w.add_format({'text_wrap':True,'font_color':text,'valign':'top','font_size':11})
 dash=w.add_worksheet('Dashboard');summ=w.add_worksheet('Summary');cl=w.add_worksheet('Clean');raws=w.add_worksheet('Raw');log=w.add_worksheet('Cleaning log'); guide=w.add_worksheet('Guide')
 for sh in [dash,summ,cl,raws,log,guide]:sh.hide_gridlines(2);sh.set_zoom(90)
 # Data tables with input columns + formula columns. Explicit range fixed for snapshot.
 for sh,rows,headers in [(raws,raw,HEAD),(cl,clean,HEAD+['Month','Gross sales','Refunds','Net sales','Net COGS','Return handling','Contribution profit','Kept units'])]:
  sh.freeze_panes(1,2);sh.set_row(0,30);sh.set_column(0,0,12);sh.set_column(1,1,13);sh.set_column(2,4,15);sh.set_column(5,len(headers)-1,16);sh.autofilter(0,0,len(rows),len(headers)-1)
  for j,h in enumerate(headers):sh.write(0,j,h,head)
  for i,x in enumerate(rows,1):
   for j,v in enumerate(x):
    if j==1:sh.write_datetime(i,j,datetime.fromisoformat(v),dt)
    elif isinstance(v,D):sh.write_number(i,j,float(v),pct if j==7 else cur)
    else:sh.write(i,j,v)
   if sh==cl:
    n=i+1;v=calcs(x)
    forms=[f'=TEXT(B{n},"yyyy-mm")',f'=ROUND(F{n}*G{n}*(1-H{n}),2)',f'=ROUND(J{n}*G{n}*(1-H{n}),2)',f'=N{n}-O{n}',f'=ROUND((F{n}-J{n})*I{n},2)',f'=ROUND(J{n}*L{n},2)',f'=P{n}-Q{n}-K{n}-R{n}',f'=F{n}-J{n}']
    for j,(formula,val) in enumerate(zip(forms,v),12):sh.write_formula(i,j,formula,None if j==12 else intf if j==19 else cur,float(val) if isinstance(val,D) else val)
 for j,h in enumerate(['CSV row','Line ID','Action','Reason']):log.write(0,j,h,head)
 for i,row in enumerate(audit,1):log.write_row(i,0,row)
 log.set_column('A:A',12);log.set_column('B:C',18);log.set_column('D:D',65);log.freeze_panes(1,0);log.autofilter(0,0,len(audit),3)
 # Dashboard selectors (one row each); summary uses explicit criteria and fixed original snapshot rows.
 dash.set_column('A:P',11);dash.set_row(0,39);dash.merge_range('A1:P1','RETAIL PROFITABILITY & RETURNS',title)
 dash.merge_range('A2:P2','Educational case study  •  Synthetic order lines  •  USD  •  2025',sub)
 for row,(label,choice,values) in enumerate(zip(['Region','Category','Month'],selection,[REGIONS,CATS,MONTHS]),3):
  dash.write(row,0,label,head);dash.merge_range(row,1,row,3,choice,inputf);dash.data_validation(row,1,row,1,{'validate':'list','source':['All']+values})
 dash.merge_range('F4:P6','Choose Region, Category and Month. All four KPI cards follow all filters. Monthly trend ignores Month to retain annual context; Region/Category charts compare across that dimension.',note)
 def match(x,region,cat,month):return (region=='All' or x[2]==region) and (cat=='All' or x[3]==cat) and (month=='All' or x[1][:7]==month)
 fsel=['Dashboard!$B$4','Dashboard!$B$5','Dashboard!$B$6']
 N=len(clean)+1
 def sf(col,criteria):return 'SUMIFS('+f'Clean!${col}$2:${col}${N}'+','+','.join(f'Clean!${c}$2:${c}${N},'+crit for c,crit in zip(['C','D','M'],criteria))+')'
 def select_formula(v):return f'IF({v}="All","*",{v})'
 summ.set_column('A:A',19);summ.set_column('B:I',16)
 headings=['Segment','Gross sales','Refunds','Net sales','Contribution profit','Units','Returned units','Return rate','Contribution margin']
 def table(row,label,labels,dimension):
  summ.write(row,0,label,title)
  summ.write_row(row+1,0,headings,head)
  for k,seg in enumerate(labels):
   ri=row+2+k;excel=ri+1;summ.write(ri,0,seg)
   criteria=[select_formula(v) for v in fsel];sel=list(selection)
   if dimension is not None:criteria[dimension]=f'$A{excel}';sel[dimension]=seg
   s=metric(stats([x for x in clean if match(x,*sel)]))
   for j,col in enumerate(['N','O','P','S','F','J'],1):summ.write_formula(ri,j,'='+sf(col,criteria),cur if j<5 else intf,float(s[j-1]))
   summ.write_formula(ri,7,f'=IFERROR(G{excel}/F{excel},0)',pct,float(s[6]))
   summ.write_formula(ri,8,f'=IFERROR(E{excel}/D{excel},0)',pct,float(s[7]))
  return row+2,row+1+len(labels)
 table(0,'SELECTED TOTAL',['Selected'],None);mrange=table(5,'MONTHLY TREND (ignores Month)',MONTHS,2);rrange=table(21,'REGION COMPARISON (ignores Region)',REGIONS,0);crange=table(30,'CATEGORY COMPARISON (ignores Category)',CATS,1)
 summ.freeze_panes(2,1)
 summ.conditional_format('H9:H20',{'type':'3_color_scale','min_color':'#D0EDE5','mid_color':'#FFFFFF','max_color':'#E8A68C'})
 s=metric(stats([x for x in clean if match(x,*selection)]))
 for start,lbl,cell,cache,fmt in [(0,'NET SALES','D3',s[2],cardmoney),(4,'CONTRIBUTION PROFIT','E3',s[3],cardmoney),(8,'UNIT RETURN RATE','H3',s[6],cardpct),(12,'CONTRIBUTION MARGIN','I3',s[7],cardpct)]:
  dash.merge_range(7,start,7,start+3,lbl,cardlab);dash.merge_range(8,start,9,start+3,'',fmt);dash.write_formula(8,start,'=Summary!'+cell,fmt,float(cache))
 dash.set_row(8,30);dash.set_row(9,22)
 def chart(kind,rng,cols,names,chart_title,pos,size,colors,percent=False):
  c=w.add_chart({'type':kind})
  for j,(col,name) in enumerate(zip(cols,names)):
   data={'name':name,'categories':['Summary',rng[0],0,rng[1],0],'values':['Summary',rng[0],col,rng[1],col]}
   if kind=='line':data.update({'line':{'color':colors[j],'width':2.5},'marker':{'type':'circle','size':3,'border':{'color':colors[j]},'fill':{'color':colors[j]}}})
   else:data.update({'fill':{'color':colors[j]},'border':{'none':True}})
   c.add_series(data)
  c.set_title({'name':chart_title,'name_font':{'size':14,'bold':True,'color':navy}})
  c.set_legend({'position':'bottom'} if len(cols)>1 else {'none':True});c.set_chartarea({'border':{'none':True},'fill':{'color':'#FFFFFF'}});c.set_plotarea({'border':{'none':True}})
  c.set_y_axis({'num_format':'0%' if percent else '$#,##0','major_gridlines':{'visible':True,'line':{'color':'#DCE6E6'}}})
  c.set_x_axis({'num_font':{'size':9}});c.set_size({'width':size[0],'height':size[1]});dash.insert_chart(pos,c)
 chart('line',mrange,[3,4],['Net sales','Contribution profit'],'2025 monthly trend (all months)','A12',(1100,300),[teal,orange])
 chart('column',rrange,[4],['Contribution profit'],'Region contribution profit','A28',(545,295),[teal])
 chart('column',crange,[7],['Return rate'],'Category unit return rate','I28',(545,295),[orange],True)
 dash.merge_range('A44:P46','Metric scope: Net sales = discounted sales less refunds. Contribution profit subtracts retained-unit cost, outbound cost and return handling. Returned items assumed fully restockable. Excludes overhead, tax and other costs; not accounting net profit. See Guide.',note)
 dash.set_landscape();dash.fit_to_pages(1,1);dash.print_area('A1:P46')
 guide.set_column('A:A',24);guide.set_column('B:B',92);guide.set_row(0,38);guide.merge_range('A1:B1','HOW TO USE THIS CASE',title)
 notes=[('Purpose','Educational analysis of synthetic retail orders. No real business or employer data.'),('Raw','1,216 source rows; 1,200 unique eligible lines, 12 exact duplicates and 4 invalid rows; invalid records are deliberately synthetic.'),('Cleaning','Python trims and normalizes region/category. Excluded duplicate identifiers and invalid quantities, regions or discount; no imputation. Cleaning log gives row and reason.'),('Clean','Static cleaned inputs in A:L, formulas in M:T. This snapshot supports editing valid existing inputs, not automatically appending rows. To refresh from a new CSV, adapt the generator and revalidate ranges.'),('Selectors','Dashboard B4/B5/B6: region, category and month. All four KPI cards follow all selections. Each comparison ignores only its own dimension.'),('Gross sales','Units × unit price × (1 − discount), rounded to cents per line.'),('Refunds','Returned units × discounted unit price, rounded per line.'),('Net sales','Gross sales − refunds.'),('Net COGS','(Units − returned units) × original unit cost. Assumes returned stock is fully restockable.'),('Contribution profit','Net sales − net COGS − outbound cost − return handling. Not accounting net profit; excludes taxes, fixed overhead, payment fees and other costs.'),('Unit return rate','Returned units / sold units. Weighted by units, not unweighted average of row return rates.'),('Contribution margin','Contribution profit / net sales. Zero denominator displays zero; treat as not applicable.'),('Reproducibility','Build_case.py deterministic seed 271828. Verify_case.py independently computes from raw CSV via SQLite and cross-checks workbook cached formulas. Read README for findings and limitations.'),('Amounts','All prices in synthetic USD. One line ID per order line; no buyer-level information. Month reflects original transaction date, not return processing date.')]
 for i,(a,b) in enumerate(notes,2):guide.write(i,0,a,head);guide.write(i,1,b,note);guide.set_row(i,42)
 w.close()
 return stats(clean)
if __name__=='__main__':
 parser=argparse.ArgumentParser();parser.add_argument('--region',default='All');parser.add_argument('--category',default='All');parser.add_argument('--month',default='All');parser.add_argument('--out',default=str(ROOT/'Retail_Profitability_Returns.xlsx'));args=parser.parse_args()
 raw,clean,audit=generate();build(raw,clean,audit,args.out,[args.region,args.category,args.month])
 print('Raw',len(raw),'clean',len(clean),'audit entries',len(audit))
