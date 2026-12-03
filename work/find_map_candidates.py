"""Поиск по выгрузкам: только кандидаты, а не готовые совпадения."""
import csv,io,re,zipfile,collections
from pathlib import Path
root=Path(__file__).resolve().parent.parent
read=lambda p:list(csv.DictReader(open(root/p,encoding='utf-8-sig',newline='')))
main=read('work/main.csv'); known={(r['Артикул'],r['URL конкурента']) for r in read('work/control.csv')}|{(r['Артикул'],r['URL']) for r in read('work/confirmed.csv')}
# Explicit alpha-numeric model tokens, no free text similarity / numerical dimensions.
def tokens(text):
 text=(text or '').upper().replace('Ё','Е')
 return {re.sub('[^A-ZА-Я0-9]','',t) for t in re.findall(r'(?<![A-ZА-Я0-9])[A-ZА-Я]{1,6}[- ]?\d{3,7}[A-ZА-Я0-9-]{0,8}(?![A-ZА-Я0-9])',text) if not re.search(r'(?:ММ|ВТ|АЧ|ШТ|ВОЛЬТ|ГРАММ)$',t)}
idx=collections.defaultdict(list)
for r in main:
 brand=(r['Бренд'] or '').strip().upper(); brand={'ELITECH HD':'ELITECH','OASIS ECO':'OASIS','RAGE FURIOUS':'RAGE'}.get(brand,brand)
 if len(brand)<3 or not re.fullmatch(r'[A-ZА-Я0-9! -]+',brand):continue
 for token in tokens(r['Наименование']):idx[(brand,token)].append(r)
configs=[('palitra_scraper_full.zip','palitra_products_live.csv','brand_guess'),('tehnodrom_scraper_full.zip','tehnodrom_products_vladivostok.csv','brand_raw')]
res={};stats={}
for archive,suffix,bfield in configs:
 count=0
 with zipfile.ZipFile(root/archive) as z:
  n=next(n for n in z.namelist() if n.endswith(suffix))
  for r in csv.DictReader(io.TextIOWrapper(z.open(n),encoding='utf-8-sig',newline='')):
   count+=1;brand=(r[bfield] or '').strip().upper(); brand={'ELITECH HD':'ELITECH','OASIS ECO':'OASIS'}.get(brand,brand)
   for token in tokens(r['name']):
    for m in idx.get((brand,token),[]):
     key=(m['Артикул'],r['url'])
     if key in known:continue
     res[key]=[m['Артикул'],m['Наименование'],m['Бренд'],archive,r['name'],r['url'],token,r.get('price',r.get('price_rub','')),'НЕ ПРОВЕРЕНО: сверить тип, модель, комплектацию, размеры и страницу']
 stats[suffix]=count
with open(root/'work'/'map_discovery_unverified.csv','w',encoding='utf-8-sig',newline='') as f:
 w=csv.writer(f);w.writerow(['sku','name','brand','source_archive','candidate_name','url','common_token','snapshot_price','warning']);w.writerows(sorted(res.values()))
print('source records:',stats,'potential unverified pairs',len(res),'SKU',len({r[0] for r in res.values()}))
print('examples:')
for row in list(res.values())[:25]: print(row[:7])
