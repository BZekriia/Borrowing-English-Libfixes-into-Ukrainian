"""Final frozen libfix analysis (2 December 2026).
Usage: python recalculate_libfixes.py /path/to/compact_workbooks /path/to/output
Requires NumPy and Matplotlib. Reads XLSX XML without altering workbooks.
"""
import zipfile,xml.etree.ElementTree as ET,re,glob,collections,csv,os
NS={'s':'http://schemas.openxmlformats.org/spreadsheetml/2006/main','r':'http://schemas.openxmlformats.org/officeDocument/2006/relationships'}
def read_xlsx(p):
 with zipfile.ZipFile(p) as z:
  ss=[]
  if 'xl/sharedStrings.xml' in z.namelist():
   ss=[''.join(t.text or '' for t in x.findall('.//s:t',NS)) for x in ET.fromstring(z.read('xl/sharedStrings.xml')).findall('s:si',NS)]
  rel={x.attrib['Id']:x.attrib['Target'] for x in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
  result={}
  for s in ET.fromstring(z.read('xl/workbook.xml')).findall('.//s:sheet',NS):
   target=rel[s.attrib['{'+NS['r']+'}id']]; target=target.lstrip('/') if target.startswith('/') else 'xl/'+target
   rows=[]
   for r in ET.fromstring(z.read(target)).findall('.//s:row',NS):
    vals={}
    for c in r.findall('s:c',NS):
     col=0
     for ch in re.match('[A-Z]+',c.attrib['r']).group():col=26*col+ord(ch)-64
     v=c.find('s:v',NS); typ=c.attrib.get('t'); val=v.text if v is not None else None
     if typ=='s' and val is not None:val=ss[int(val)]
     elif typ=='inlineStr':val=''.join(t.text or '' for t in c.findall('.//s:t',NS))
     vals[col-1]=val
    rows.append([vals.get(i) for i in range(max(vals,default=-1)+1)])
   result[s.attrib['name']]=rows
  return result

from pathlib import Path
from collections import Counter, defaultdict
import csv, math, random, statistics, sys, hashlib
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
SEED=20261102; DRAWS=5000

def write(path,header,rows):
 with path.open('w',newline='',encoding='utf-8-sig') as f:
  w=csv.writer(f);w.writerow(header);w.writerows(rows)

def read_data(root):
 data={};cats=[];profiles=[];freqs=[];provenance=[]
 for lib,shorts in [('gate',['EN','UA']),('holic',['EN','UA'])]:
  path=root/(lib+'_FINAL_compact.xlsx'); w=read_xlsx(path)
  provenance.append([lib,path.name,hashlib.sha256(path.read_bytes()).hexdigest()])
  for language,s in zip(['English','Ukrainian'],shorts):
   rows=w[s+' concordances']; hdr=rows[0]; ix=hdr.index('Normalised formation'); records=rows[1:]; a=[r[ix].strip() for r in records]; assert all(a)
   counts=Counter(a); t=w[s+' types']; tc=t[0].index('Token count'); inv={r[0]:int(r[tc]) for r in t[1:]}; assert counts==inv, (lib,language)
   data[lib,language]=a; n=len(a); v=len(counts); h=sum(x==1 for x in counts.values()); profiles.append([lib,language,5000,n,5000-n,v,h,v-h,h/v,h/n,counts.most_common(1)[0][0],counts.most_common(1)[0][1]/n,sum(f for _,f in counts.most_common(3))/n])
   for form,f in counts.most_common(): freqs.append([lib,language,form,f,int(f==1),f/n])
   fields={'Grammatical base':['Base Type (POS)','Grammatical base'],'Semantic domain':['Semantic Domain','Semantic domain'],'Base referent':['Base referent','Base Referent Category'],'Semantic base':['Semantic base'],'Formation status':['Formation Status','Formation status']}
   for dim,names in fields.items():
    col=next((hdr.index(x) for x in names if x in hdr),None)
    if col is None or all(not r[col] for r in records):continue
    by=defaultdict(list)
    for r in records: by[r[col]].append(r[ix])
    for k,b in sorted(by.items()):cats.append([lib,language,dim,k,len(b),len(set(b)),len(b)/n,len(set(b))/v])
   if language=='Ukrainian':
    st=next(i for i,x in enumerate(t[0]) if x.lower()=='formation status (representative)'); by=Counter(r[st] for r in t[1:]);
    for k,vv in sorted(by.items()):cats.append([lib,language,'Formation status (type inventory)',k,None,vv,None,vv/v])
 return data,profiles,freqs,cats,provenance

def exact_expectations(pool,m):
 N=len(pool); den=math.comb(N,m); richness=0;singletons=0
 for f,mult in Counter(Counter(pool).values()).items():
  richness+=mult*(1-(math.comb(N-f,m)/den if N-f>=m else 0))
  singletons+=mult*f*(math.comb(N-f,m-1)/den if N-f>=m-1 else 0)
 return richness,singletons

def simulate(pool,m):
 rng=random.Random(SEED); out=[]
 for i in range(DRAWS):
  c=Counter(rng.sample(pool,m)); v=len(c); h=sum(f==1 for f in c.values());out.append([i+1,v,h,h/m,h/v])
 return np.array(out)

def romanise(word):
 # Practical Ukrainian romanisation, preserving original spelling in CSVs.
 mapping=dict(zip('абвгґдежзийіклмнопрстуфхцчшщьюяє',
 ['a','b','v','h','g','d','e','zh','z','y','i','i','k','l','m','n','o','p','r','s','t','u','f','kh','ts','ch','sh','shch','','iu','ia','ie']))
 result=[]
 for i,ch in enumerate(word):
  c=ch.lower(); initial=i==0 or not word[i-1].isalpha()
  if c in ['є','ї','й','ю','я']:
   v={'є':('ye','ie'),'ї':('yi','i'),'й':('y','i'),'ю':('yu','iu'),'я':('ya','ia')}[c][not initial]
  else:v=mapping.get(c,c)
  if c in ["'",'’','ʼ']:v=''
  if c=='г' and i>0 and word[i-1].lower()=='з':v='gh'
  result.append(v.capitalize() if ch.isupper() else v)
 return ''.join(result)

def main(root,out):
 out.mkdir(exist_ok=True,parents=True);data,profiles,freqs,cats,prov=read_data(root)
 write(out/'frequency_profiles.csv',['Libfix','Language','Raw sample','Retained tokens','Excluded','Types','Singletons','Recurrent types','Singleton share','Sample P','Most frequent type','Top type token share','Top 3 token share'],profiles)
 write(out/'type_frequencies.csv',['Libfix','Language','Type','Tokens','Singleton','Token share'],freqs)
 write(out/'annotation_distributions.csv',['Libfix','Language','Dimension','Category','Tokens','Distinct types','Token share','Type share'],cats)
 write(out/'source_provenance.csv',['Libfix','Workbook','SHA-256'],prov)
 sums=[]; pair=[]
 plt.rcParams.update({'font.size':10,'axes.spines.top':False,'axes.spines.right':False,'figure.dpi':120,'savefig.dpi':300})
 colors=['#527B9F','#C5A044']
 def save(fig,name):fig.tight_layout();fig.savefig(out/(name+'.png'),bbox_inches='tight');plt.close(fig)
 for lib in ['gate','holic']:
  en=data[lib,'English'];ua=data[lib,'Ukrainian'];m=len(en); a=simulate(ua,m); e,eh=exact_expectations(ua,m); c=Counter(en);h=sum(f==1 for f in c.values()); mean=a[:,1].mean();lo,hi=np.quantile(a[:,1],[.025,.975]); pair.append([lib,m,len(c),float(mean),float(lo),float(hi)])
  write(out/(lib+'_rarefaction_draws.csv'),['Draw','Ukrainian distinct types','Ukrainian sample singletons','Ukrainian sample P','Ukrainian singleton share'],a.tolist())
  freq=Counter(a[:,1]);fig,ax=plt.subplots(figsize=(8,4.6));xs=np.arange(int(a[:,1].min()),int(a[:,1].max())+1);ax.axvspan(lo-.5,hi+.5,color=colors[1],alpha=.16,label=f'Central 95% interval: {lo:g}–{hi:g}');ax.bar(xs,[freq[x] for x in xs],width=.85,color=colors[0]);ax.axvline(mean,ls='--',color='#303030',label=f'Mean = {mean:.2f}');ax.set(title=f'Ukrainian -{ "гейт (-heit)" if lib=="gate" else "голік (-holik)"}: rarefaction (5,000 draws)',xlabel=f'Distinct Ukrainian types at {m:,} tokens',ylabel='Number of draws');ax.legend(frameon=False);save(fig,lib+'_rarefaction_distribution')
  row=[lib,m,DRAWS,SEED,len(en),len(ua),len(c),h,h/m,float(mean),float(lo),float(hi),float(a[:,1].std(ddof=1)),int(a[:,1].min()),int(a[:,1].max()),e,float(a[:,2].mean()),*map(float,np.quantile(a[:,2],[.025,.975])),eh,float(a[:,3].mean()),*map(float,np.quantile(a[:,3],[.025,.975])),float(a[:,4].mean()),len(c)/mean]
  sums.append(row); print(lib,row,flush=True)
  for lang in ['English','Ukrainian']:
   top=Counter(data[lib,lang]).most_common(10);fig,ax=plt.subplots(figsize=(7,4.6));ax.barh([(x+' ('+romanise(x)+')' if lang=='Ukrainian' and romanise(x)!=x else x) for x,_ in top][::-1],[f for _,f in top][::-1],color=colors[lang=='Ukrainian']);ax.set(xlabel='Retained tokens',title=f'{lang} -{lib}: ten most frequent types');ax.bar_label(ax.containers[0],padding=3,fontsize=9);ax.margins(x=.16);save(fig,lib+'_'+lang.lower()+'_top10')
  for dimension in ['Grammatical base','Semantic domain','Base referent']+(['Semantic base'] if lib=='holic' else []):
   rows=[r for r in cats if r[0]==lib and r[2]==dimension]; names=sorted({r[3] for r in rows},key=lambda k:-sum(r[7] for r in rows if r[3]==k));
   for metric,col in [('types',7),('tokens',6)]:
    fig,ax=plt.subplots(figsize=(9,max(4,0.37*len(names)+1.4))); y=np.arange(len(names));
    for j,lang in enumerate(['English','Ukrainian']):
     d={r[3]:r[col]*100 for r in rows if r[1]==lang};ax.barh(y+(j-.5)*.37,[d.get(k,0) for k in names],height=.34,color=colors[j],label=lang)
    ax.set_yticks(y,names,fontsize=8.5);ax.invert_yaxis();ax.set_xlabel('Share of observed types (%)' if metric=='types' else 'Share of retained tokens (%)');ax.set_title(f'-{lib}: {dimension.lower()} by {metric}');ax.legend(frameon=False,loc='lower right');
    if metric=='types':fig.text(.01,.005,'Types may occur in multiple contextual categories; percentages need not sum to 100%.',fontsize=8)
    save(fig,lib+'_'+dimension.lower().replace(' ','_')+'_'+metric)
 header=['Libfix','Matched tokens','Draws','Seed','EN retained','UA retained','EN types','EN singletons','EN P','UA mean types','UA types p2.5','UA types p97.5','UA types SD','UA types min','UA types max','UA exact expected types','UA mean singletons','UA singletons p2.5','UA singletons p97.5','UA exact expected singletons','UA mean P','UA P p2.5','UA P p97.5','UA mean singleton share','EN/UA richness ratio']
 write(out/'rarefaction_summary.csv',header,sums)
 # Supplementary equal-size comparison across all four constructions.
 m=min(map(len,data.values())); common=[]
 for (lib,lang),pool in data.items():
  if len(pool)==m:
   c=Counter(pool); v=len(c);h=sum(f==1 for f in c.values());common.append([lib,lang,m,v,v,v,h,h/m,v,h]);continue
  a=simulate(pool,m);e,eh=exact_expectations(pool,m);lo,hi=np.quantile(a[:,1],[.025,.975]);common.append([lib,lang,m,a[:,1].mean(),lo,hi,a[:,2].mean(),a[:,3].mean(),e,eh]);write(out/f'{lib}_{lang.lower()}_common858_draws.csv',['Draw','Types','Singletons','Sample P','Singleton share'],a.tolist())
 write(out/'common_token_comparison.csv',['Libfix','Language','Matched tokens','Mean or observed types','Types p2.5','Types p97.5','Mean or observed singletons','Mean or observed P','Exact expected types','Exact expected singletons'],common)
 print('COMMON',common,flush=True)
 fig,ax=plt.subplots(figsize=(7.8,4.8));x=np.arange(2);width=.34
 ax.bar(x-width/2,[p[2] for p in pair],width,label='English (observed)',color=colors[0]);ax.bar(x+width/2,[p[3] for p in pair],width,yerr=[[p[3]-p[4] for p in pair],[p[5]-p[3] for p in pair]],capsize=4,label='Ukrainian (rarefied mean)',color=colors[1]);ax.set_xticks(x,[f'-{p[0]}\n{p[1]:,} matched tokens' for p in pair]);ax.set(ylabel='Distinct types',title='Lexical diversity at matched token counts');ax.legend(frameon=False);save(fig,'pairwise_rarefied_richness')
 fig,ax=plt.subplots(figsize=(7.8,4.8));
 for j,lang in enumerate(['English','Ukrainian']):
  rr=[r for r in common if r[1]==lang];v=[r[3] for r in rr];ax.bar(x+(j-.5)*width,v,width,yerr=[[r[3]-r[4] for r in rr],[r[5]-r[3] for r in rr]],capsize=4,label=lang,color=colors[j]);
 ax.set_xticks(x,['-gate','-holic']);ax.set(ylabel='Distinct types',title=f'All four datasets at {m:,} retained tokens');ax.legend(frameon=False);save(fig,'common858_richness')
 fig,ax=plt.subplots(figsize=(7.8,4.8));
 for j,lang in enumerate(['English','Ukrainian']):
  rr=[r for r in profiles if r[1]==lang];ax.bar(x+(j-.5)*width,[r[8]*100 for r in rr],width,label=lang,color=colors[j]);
 ax.set_xticks(x,['-gate','-holic']);ax.set(ylabel='Singletons / observed types (%)',title='Observed singleton proportions');ax.legend(frameon=False);save(fig,'observed_singleton_shares')
 fig,ax=plt.subplots(figsize=(7.8,4.8));ax.bar(x-width/2,[r[8] for r in sums],width,label='English (observed)',color=colors[0]);ax.bar(x+width/2,[r[20] for r in sums],width,yerr=[[r[20]-r[21] for r in sums],[r[22]-r[20] for r in sums]],capsize=4,label='Ukrainian (rarefied mean)',color=colors[1]);ax.set_xticks(x,[f'-{p[0]}\n{p[1]:,} matched tokens' for p in pair]);ax.set(ylabel='Sample P (singletons / tokens)',title='Potential productivity at matched token counts');ax.legend(frameon=False);save(fig,'pairwise_matched_productivity')
 for metric,dim,col in [('types','Formation status (type inventory)',7),('tokens','Formation status',6)]:
  rr=[r for r in cats if r[2]==dim];names=sorted({r[3] for r in rr});fig,ax=plt.subplots(figsize=(9,4.8));y=np.arange(len(names));
  for j,lib in enumerate(['gate','holic']):
   d={r[3]:r[col]*100 for r in rr if r[0]==lib};ax.barh(y+(j-.5)*.37,[d.get(k,0) for k in names],height=.34,label='-'+lib,color=colors[j]);
  ax.set_yticks(y,names);ax.invert_yaxis();ax.set(xlabel=f'Share of Ukrainian {metric} (%)',title=f'Ukrainian formation status by {metric}');ax.legend(frameon=False);save(fig,'ukrainian_formation_status_'+metric)
def supplementary(root,out):
 residual={'Other','Other — identifiable controversy','Unclear — evidence insufficient'}
 cov=[]; labels=[]; status=[]; hapax_rows=[]; domain_rows=[]
 for lib in ['gate','holic']:
  w=read_xlsx(root/(lib+'_FINAL_compact.xlsx'))
  m=min(len(w[l+' concordances'])-1 for l in ['EN','UA'])
  for l in ['EN','UA']:
   rr=w[l+' concordances']; hdr=rr[0]; rows=rr[1:]; n=len(rows)
   fc=hdr.index('Normalised formation'); dc=hdr.index('Semantic domain')
   p=[r[dc] for r in rows]; freq=Counter(p); labs=set(freq)-residual; obs=len(labs)
   rng=random.Random(SEED); draws=sorted(len(set(rng.sample(p,m))-residual) for _ in range(DRAWS)) if n>m else [obs]*DRAWS
   denom=math.comb(n,m); expected=sum(1-(math.comb(n-freq[d],m)/denom if n-freq[d]>=m else 0) for d in labs)
   cov.append([lib,l,n,m,obs,round(statistics.mean(draws),4),*np.quantile(draws,[.025,.975]),round(expected,4),sum(freq[d] for d in residual)])
   for r in rows: labels.append([lib,l,r[hdr.index('Original source row')],r[dc]])
   counts=Counter(r[fc] for r in rows); haps={f for f,c in counts.items() if c==1}
   for d in sorted(freq):
    forms={r[fc] for r in rows if r[dc]==d}; domain_rows.append([lib,l,d,freq[d],len(forms),len(forms&haps)])
   if l=='UA':
    sc=hdr.index('Formation status'); ct=Counter(r[sc] for r in rows); t=w[l+' types']; st=t[0].index('Formation status (representative)'); scount=Counter(r[st] for r in t[1:]); hap=Counter(r[st] for r in t[1:] if r[0] in haps)
    for k in sorted(set(ct)|set(scount)):
     status.append([lib,k,ct[k],scount[k],hap[k],ct[k]/n,scount[k]/len(counts),hap[k]/len(haps)])
 write(out/'domain_labels.csv',['Libfix','Language','Original source row','Domain'],labels)
 write(out/'domain_coverage_summary.csv',['Libfix','Language','N','Matched m','Observed substantive domains','Mean matched domains','2.5 percentile','97.5 percentile','Exact expected domains','Residual tokens'],cov)
 write(out/'domain_hapax_counts.csv',['Libfix','Language','Domain','Tokens','Distinct types','Sample singleton types'],domain_rows)
 write(out/'formation_status_summary.csv',['Libfix','Representative or contextual status','Tokens (contextual)','Types (representative)','Singleton types (representative)','Token share','Type share','Singleton share'],status)
 print('DOMAIN COVERAGE',cov,flush=True)

if __name__=='__main__':
 root=Path(sys.argv[1]) if len(sys.argv)>1 else Path(__file__).resolve().parent.parent;out=Path(sys.argv[2]) if len(sys.argv)>2 else Path(__file__).resolve().parent;main(root,out);supplementary(root,out)
