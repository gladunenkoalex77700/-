"""Add explicitly researched new pairs; preserve previous workbook, formulas and hyperlinks."""
import json, shutil, sys
from pathlib import Path
from copy import copy
from datetime import datetime
from collections import Counter
from urllib.parse import urlparse
import openpyxl
from openpyxl.utils import get_column_letter
root=Path(__file__).resolve().parent.parent
path=root/'Ссылки конкурентов для прайсера.xlsx'; checks=json.loads(Path(sys.argv[1]).read_text(encoding='utf8'))
w=openpyxl.load_workbook(path);u=w['Загрузка'];d=w['Подтверждено (детали)'];c=w['Контроль'];nf=w['Не найдено'];s=w['Сводка']
main=openpyxl.load_workbook(root/'основной файл на что искать ссылки конкурентов.xlsx',read_only=True,data_only=True).active
products={str(r[0]):r for r in list(main.values)[1:]}; known={(str(r[0]),r[7]) for r in list(d.values)[1:]}|{(str(r[1]),r[10]) for r in list(c.values)[1:]}
for x in checks:
 assert x['sku'] in products and (x['sku'],x['url']) not in known and x['status'] in ('ПОДТВЕРЖДЕНО','НА ПРОВЕРКУ','ОТКЛОНЕНО');known.add((x['sku'],x['url']))
backup=root/'work'/'backup';backup.mkdir(exist_ok=True);shutil.copy2(path,backup/f'{datetime.now():%Y%m%d_%H%M%S_%f}.xlsx')
def append(sheet,vs):
 n=sheet.max_row+1
 for i,v in enumerate(vs,1):
  cell=sheet.cell(n,i);cell._style=copy(sheet.cell(n-1,i)._style);cell.value=v
 if sheet.auto_filter.ref:sheet.auto_filter.ref=f'A1:{get_column_letter(sheet.max_column)}{n}'
 return n
for x in checks:
 sku=x['sku']; name=products[sku][2];brand=products[sku][9];url=x['url']; competitor=x.get('competitor','Технодром (tehnodrom.ru)')
 if x['status']=='ПОДТВЕРЖДЕНО':
  row=append(u,[sku,name,x['competitor_name'],'Лемана Про','конкурент',url,'Совпадает: '+x['match']+'. '+x['evidence']]);u.cell(row,4).hyperlink=f'https://lemanapro.ru/product/{sku}/';u.cell(row,5).hyperlink=url
  row=append(d,[sku,name,brand,x['model'],competitor,x['competitor_name'],'ссылка',url,x['price'],x['match'],x['evidence'],x.get('source','выгрузка Технодрома и живая проверка 03.12.2026')]);d.cell(row,7).hyperlink=url
 else:
  row=append(c,[x['status'],sku,name,brand,'Лемана Про',competitor,x['competitor_name'],x['brand'],x['model'],'конкурент',url,x['match'],x['evidence'],x.get('source','выгрузка Технодрома и живая проверка 03.12.2026'),x['price']]);c.cell(row,5).hyperlink=f'https://lemanapro.ru/product/{sku}/';c.cell(row,10).hyperlink=url
# remove previously unlocated SKU now represented by a candidate
represented={x['sku'] for x in checks}
for n in range(nf.max_row,1,-1):
 if str(nf.cell(n,1).value) in represented:nf.delete_rows(n)
for row in nf.iter_rows(min_row=2):
 if row[0].value is not None:row[3].hyperlink=f'https://lemanapro.ru/product/{row[0].value}/'
if nf.auto_filter.ref:nf.auto_filter.ref=f'A1:H{nf.max_row}'
conf={str(r[0]) for r in list(d.values)[1:]};pend={str(r[1]) for r in list(c.values)[1:] if r[0]=='НА ПРОВЕРКУ'};cnt=Counter(r[0] for r in list(c.values)[1:]);src=Counter()
for r in list(d.values)[1:]:src[('подтверждено',urlparse(r[7]).hostname.removeprefix('www.'))]+=1
for r in list(c.values)[1:]:
 if r[0]=='НА ПРОВЕРКУ':src[('на проверку',urlparse(r[10]).hostname.removeprefix('www.'))]+=1
for row in s.iter_rows(min_row=2):
 label=str(row[0].value);vals={'SKU с подтверждёнными ссылками':len(conf),'Подтверждённых ссылок (лист «Загрузка»)':d.max_row-1,'SKU с кандидатами только на проверку':len(pend-conf),'Ссылок со статусом «НА ПРОВЕРКУ»':cnt['НА ПРОВЕРКУ'],'Ссылок со статусом «ОТКЛОНЕНО»':cnt['ОТКЛОНЕНО'],'SKU «НЕ НАЙДЕНО»':nf.max_row-1}
 if label in vals:row[1].value=vals[label]
 for (kind,host),value in src.items():
  if label.strip()==f'{kind}: {host}':row[1].value=value
w.save(path);print('saved',len(conf),d.max_row-1,cnt,nf.max_row-1)
