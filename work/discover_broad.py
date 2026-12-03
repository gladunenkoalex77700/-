"""Rank lexical candidates across full archive; output is research queue, never proof."""
import csv,io,zipfile,re,collections,math,sqlite3,tempfile,os
from pathlib import Path
P=Path(__file__).resolve().parent.parent
read=lambda n:list(csv.DictReader(open(P/'work'/n,encoding='utf-8-sig')))
main=read('main.csv'); known={(r['Артикул'],r['URL конкурента']) for r in read('control.csv')}|{(r['Артикул'],r['URL']) for r in read('confirmed.csv')}
# Expand common catalogue abbreviations; keep numbers intact. Similarity is deliberately not a decision.
subs={'СВЕРЛ':'СВЕРЛО','БУР':'БУР','ШЛИФ':'ШЛИФОВАЛЬНЫЙ','ОТР':'ОТРЕЗНОЙ','АКК':'АККУМУЛЯТОРНЫЙ','КРУГЛ':'КРУГЛЫЙ','НАБ':'НАБОР','ПЛ':'ПЛОСКИЙ','ДИСК':'ДИСК','УШМ':'УШМ','ДЛ':'ДЛЯ','ПЕРФ':'ПЕРФОРАТОР','БЕТОН':'БЕТОН','П':'ДЛЯ','ММ':'ММ'}
def tokens(s):
 s=s.upper().replace('Ё','Е').replace('Х','X');a=re.findall(r'[А-ЯA-Z]+|\d+(?:[.,]\d+)?',s);return [subs.get(x,x) for x in a if len(x)>1 and x not in ('ММ','ВТ','ШТ','ДЛЯ','ПРИ','С','И','НА','БЕЗ')]
def brand(s):return re.sub(r'[^A-ZА-Я0-9]','',s.upper().replace('Ё','Е').replace(' ','').replace('HD','').replace('ECO','').replace('FURIOUS',''))
# The database is newer than CSV exports and contains 2,002 fetched Palitra cards.
# Use its fields when available; HTTP status is evidence of a fetched card, not a match.
with zipfile.ZipFile(P/'palitra_scraper_full.zip') as z:
 n=next(n for n in z.namelist() if n.endswith('/palitra.db'))
 with tempfile.NamedTemporaryFile(suffix='.db') as tmp:
  tmp.write(z.read(n));tmp.flush();db=sqlite3.connect(tmp.name);db.row_factory=sqlite3.Row
  paldb={r['url']:dict(r) for r in db.execute('select * from products')};db.close()
items=[]
for archive,suffix,bfield in [('palitra_scraper_full.zip','palitra_products_full_union.csv','brand_guess'),('tehnodrom_scraper_full.zip','tehnodrom_products_vladivostok.csv','brand_canon')]:
 with zipfile.ZipFile(P/archive) as z:
  n=next(n for n in z.namelist() if n.endswith(suffix))
  for r in csv.DictReader(io.TextIOWrapper(z.open(n),encoding='utf-8-sig')):
   if archive.startswith('palitra') and r['url'] in paldb:
    richer=paldb[r['url']]
    for k in ('name','brand_guess','price','in_stock','specs_extracted_json'):
     if richer.get(k) not in (None,''):r[k]=str(richer[k])
   if not r['name']:continue
   t=set(tokens(r['name'])); b=brand(r[bfield]);items.append((archive,r,b,t))
idx=collections.defaultdict(list)
for i,(source,r,b,t) in enumerate(items):
 if b:
  for tok in t:idx[b,tok].append(i)
out=[]
for m in main:
 b=brand(m['Бренд']);t=set(tokens(m['Наименование'])); nums={x for x in t if x[0].isdigit()};candidates=collections.Counter()
 for tok in t:
  for i in idx.get((b,tok),[]):candidates[i]+=1
 best=[]
 for i,n in candidates.items():
  src,r,_,ts=items[i]
  if (m['Артикул'],r['url']) in known or n<2:continue
  if nums and not nums.intersection(ts):continue
  overlap=sum(1 if not x[0].isdigit() else 1.5 for x in (t&ts));score=overlap / max(3, len(t))*100
  if score<45:continue
  best.append((score,n,src,r))
 for score,n,src,r in sorted(best,key=lambda v:-v[0])[:5]:
  out.append([m['Артикул'],m['Наименование'],m['Бренд'],src,r['name'],r['url'],round(score,1),r.get('price',r.get('price_rub','')),r.get('in_stock',''),r.get('specs_extracted_json','')])
out.sort(key=lambda x:-x[6]);p=P/'work/broad_candidates_unverified.csv'
with p.open('w',encoding='utf-8-sig',newline='') as f:
 w=csv.writer(f);w.writerow(['sku','name','brand','source','candidate','url','score_not_confidence','snapshot_price','stock','specs']);w.writerows(out)
print('source items',len(items),'candidates',len(out),'skus',len({r[0] for r in out}));print('\n'.join(str(row[:8]) for row in out[:35]))
