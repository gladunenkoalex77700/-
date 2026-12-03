"""Resolve two provisional fitting reviews after consulting manufacturer; retain history."""
import openpyxl,shutil,json
from pathlib import Path
from copy import copy
from collections import Counter
from urllib.parse import urlparse
from datetime import datetime
from openpyxl.utils import get_column_letter
root=Path(__file__).resolve().parent.parent;p=root/'Ссылки конкурентов для прайсера.xlsx';w=openpyxl.load_workbook(p);u=w['Загрузка'];d=w['Подтверждено (детали)'];c=w['Контроль'];s=w['Сводка'];changes={
'84552364':('0704.017800','рапид муфта 3/8 П','https://elitech.ru/catalog/product/fiting-0704-017800/'),
'84552368':('0704.019100','рапид штуцер 3/8 М','https://elitech.ru/catalog/product/fiting-0704-019100/')}
selected={str(row[1].value):row[0].row for row in c.iter_rows(min_row=2) if str(row[1].value) in changes and str(row[10].value).startswith('https://www.tehnodrom.ru/catalog/detail/fiting_') and row[0].value=='НА ПРОВЕРКУ'}
assert set(selected)==set(changes);backup=root/'work/backup';backup.mkdir(exist_ok=True);shutil.copy2(p,backup/f'{datetime.now():%Y%m%d_%H%M%S_%f}.xlsx')
def app(sheet,vals):
 n=sheet.max_row+1
 for i,v in enumerate(vals,1):
  cell=sheet.cell(n,i);cell._style=copy(sheet.cell(n-1,i)._style);cell.value=v
 if sheet.auto_filter.ref:sheet.auto_filter.ref=f'A1:{get_column_letter(sheet.max_column)}{n}'
 return n
history=[]
for sku,n in selected.items():
 r=[c.cell(n,i).value for i in range(1,16)];model,match,official=changes[sku];history.append({'sku':sku,'url':r[10],'previous_evidence':r[12],'additional_source':official,'resolution':'Русское обозначение М означает мама (внутренняя резьба), П — папа (наружная); производитель подтвердил модель и обозначение.'});ev='Технодром: '+match+f', {r[14]} ₽, Владивосток; производитель ELITECH {model} подтверждает обозначение: {official}. Предыдущее сомнение снято: М — мама/F, П — папа/наружная резьба.'
 i=app(u,[sku,r[2],r[6],'Лемана Про','конкурент',r[10],'Совпадает: ELITECH '+match+'. '+ev]);u.cell(i,4).hyperlink=f'https://lemanapro.ru/product/{sku}/';u.cell(i,5).hyperlink=r[10]
 i=app(d,[sku,r[2],r[3],model,r[5],r[6],'ссылка',r[10],r[14],'ELITECH '+match,ev,'Технодром и производитель: живые карточки 03.12.2026']);d.cell(i,7).hyperlink=r[10]
for n in sorted(selected.values(),reverse=True):c.delete_rows(n)
for row in c.iter_rows(min_row=2):
 if row[1].value:row[4].hyperlink=f'https://lemanapro.ru/product/{row[1].value}/';row[9].hyperlink=row[10].value
 if str(row[1].value)=='84552362' and 'rapid_mufta_1_4_m_' in str(row[10].value):row[12].value='Русское М — мама, внутренняя резьба; прежнее сомнение из-за обозначения снято. Но найденная карточка Лемана в заголовке указывает 0704.018200, а в поле модели 0704.018000; Технодром указывает 0704.018000. Нужна проверка исходной модификации. История: checks_fittings_20261203.json.'
if c.auto_filter.ref:c.auto_filter.ref=f'A1:O{c.max_row}'
conf={str(r[0]) for r in list(d.values)[1:]};pending={str(r[1]) for r in list(c.values)[1:] if r[0]=='НА ПРОВЕРКУ'};cnt=Counter(r[0] for r in list(c.values)[1:]);src=Counter()
for r in list(d.values)[1:]:src[('подтверждено',urlparse(r[7]).hostname.removeprefix('www.'))]+=1
for r in list(c.values)[1:]:
 if r[0]=='НА ПРОВЕРКУ':src[('на проверку',urlparse(r[10]).hostname.removeprefix('www.'))]+=1
for row in s.iter_rows(min_row=2):
 label=str(row[0].value);vals={'SKU с подтверждёнными ссылками':len(conf),'Подтверждённых ссылок (лист «Загрузка»)':d.max_row-1,'SKU с кандидатами только на проверку':len(pending-conf),'Ссылок со статусом «НА ПРОВЕРКУ»':cnt['НА ПРОВЕРКУ'],'Ссылок со статусом «ОТКЛОНЕНО»':cnt['ОТКЛОНЕНО']}
 if label in vals:row[1].value=vals[label]
 for (kind,host),num in src.items():
  if label.strip()==f'{kind}: {host}':row[1].value=num
(root/'work'/'fittings_resolution_20261203.json').write_text(json.dumps(history,ensure_ascii=False,indent=2),encoding='utf8');w.save(p);print('saved',len(conf),d.max_row-1,cnt)
