"""Static preview from independent verified all-filter metrics; not an Excel screenshot."""
from pathlib import Path
import json, os
ROOT=Path(__file__).resolve().parents[1]
os.environ.setdefault("MPLCONFIGDIR","/tmp/retail_mpl")
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.ticker import FuncFormatter
m=json.loads((ROOT/'analysis/qa_results.json').read_text())['metrics']
s=m['overall'];navy='#183442';teal='#087E84';orange='#B55A33';bg='#F1F5F5';gray='#557078'
fig=plt.figure(figsize=(14,9),dpi=120,facecolor=bg)
fig.text(.05,.94,'RETAIL PROFITABILITY & RETURNS',fontsize=24,fontweight='bold',color=navy)
fig.text(.05,.905,'2025 • All regions • All categories • All months | Synthetic educational case | USD',fontsize=11,color=gray)
for i,(label,value) in enumerate([('NET SALES',f'${s[2]:,.0f}'),('CONTRIBUTION PROFIT',f'${s[3]:,.0f}'),('UNIT RETURN RATE',f'{s[6]:.1%}'),('CONTRIBUTION MARGIN',f'{s[7]:.1%}')]):
 x=.05+i*.232
 box=fig.add_axes([x,.762,.22,.115]);box.set_facecolor('#E2EBEC');box.set_xticks([]);box.set_yticks([]);[sp.set_visible(False) for sp in box.spines.values()]
 box.text(.06,.70,label,transform=box.transAxes,fontsize=11,fontweight='bold',color=gray);box.text(.06,.22,value,transform=box.transAxes,fontsize=23,fontweight='bold',color=navy)
def style(ax,title):
 ax.set_facecolor('white');ax.set_title(title,loc='left',fontsize=13,fontweight='bold',color=navy,pad=10);ax.grid(axis='y',alpha=.2);ax.set_axisbelow(True);ax.spines[['right','top']].set_visible(False);ax.tick_params(colors=gray,labelsize=9)
ax=fig.add_axes([.08,.43,.85,.25]);style(ax,'Monthly results • net sales and contribution profit')
months=list(m['month']);ax.plot(range(12),[m['month'][k][2] for k in months],'-o',color=teal,label='Net sales',lw=2);ax.plot(range(12),[m['month'][k][3] for k in months],'-o',color=orange,label='Contribution profit',lw=2)
ax.set_xticks(range(12),['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sep','Oct','Nov','Dec']);ax.yaxis.set_major_formatter(FuncFormatter(lambda x,p:f'${x/1000:,.0f}k'));ax.legend(frameon=False,ncol=2,loc='upper left');ax.set_ylim(0,31000)
r=fig.add_axes([.08,.12,.39,.23]);style(r,'Region • contribution profit')
names=list(m['region']);vals=[m['region'][k][3] for k in names];bars=r.bar(names,vals,color=teal);r.set_ylim(0,max(vals)*1.23);r.yaxis.set_major_formatter(FuncFormatter(lambda x,p:f'${x/1000:.0f}k'));r.bar_label(bars,labels=[f'${v/1e3:.1f}k' for v in vals],padding=3,fontsize=9,color=navy)
c=fig.add_axes([.55,.12,.38,.23]);style(c,'Category • unit return rate');names=list(m['category']);vals=[m['category'][k][6] for k in names];bars=c.bar(names,vals,color=orange);c.set_ylim(0,max(vals)*1.24);c.yaxis.set_major_formatter(FuncFormatter(lambda x,p:f'{x:.0%}'));c.bar_label(bars,labels=[f'{v:.1%}' for v in vals],padding=3,fontsize=9,color=navy)
fig.text(.05,.046,'STATIC PREVIEW • Computed from independently verified synthetic metrics; not an Excel screenshot. Contribution profit excludes overhead, tax and other costs.',fontsize=9,color=gray)
fig.savefig(ROOT/'images/dashboard_preview.png',facecolor=bg);plt.close(fig)
