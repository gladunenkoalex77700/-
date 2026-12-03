import json, sys, shutil
from copy import copy
from datetime import datetime
from pathlib import Path
from urllib.parse import urlparse
from collections import Counter
import openpyxl
from openpyxl.utils import get_column_letter

root = Path(__file__).resolve().parent.parent
path = root / 'Ссылки конкурентов для прайсера.xlsx'
checks = json.loads(Path(sys.argv[1]).read_text(encoding='utf-8'))
w = openpyxl.load_workbook(path)
control, upload, details, summary = (w[x] for x in ('Контроль','Загрузка','Подтверждено (детали)','Сводка'))
indexed = {}
for row in control.iter_rows(min_row=2):
    parts = urlparse(str(row[10].value)).path.strip('/').split('/')
    if len(parts) >= 2 and parts[0] == 'product':
        indexed.setdefault((str(row[1].value), parts[1]), []).append(row[0].row)
selected = []
for c in checks:
    assert c['status'] in ('ПОДТВЕРЖДЕНО','ОТКЛОНЕНО','НА ПРОВЕРКУ')
    found = indexed.get((c['sku'], c['id']), [])
    if len(found) != 1 or control.cell(found[0],1).value != 'НА ПРОВЕРКУ' or not any(t in str(control.cell(found[0],13).value) for t in ('карточка не открывалась', 'тип товара по URL не подтверждён')):
        raise ValueError(f'Пара отсутствует, неоднозначна или уже обработана: {c["sku"]} {c["id"]}')
    selected.append((c, found[0]))
assert len({(c['sku'], c['id']) for c,_ in selected}) == len(selected)
backup = root / 'work' / 'backup'; backup.mkdir(exist_ok=True)
shutil.copy2(path, backup / f'{datetime.now():%Y%m%d_%H%M%S_%f}.xlsx')

def append_styled(sheet, values):
    n = sheet.max_row + 1
    for col, value in enumerate(values, 1):
        old, cell = sheet.cell(n-1,col), sheet.cell(n,col)
        if old.has_style: cell._style = copy(old._style)
        cell.value = value
    if sheet.auto_filter.ref:
        sheet.auto_filter.ref = f'A1:{get_column_letter(sheet.max_column)}{n}'
    return n

remove=[]
for c,n in selected:
    values = [control.cell(n,i).value for i in range(1,16)]
    status, sku, name, brand, _, competitor, _, _, _, _, url, _, _, _, _ = values
    evidence=c['evidence']; match=c['match']
    if c['status']=='ПОДТВЕРЖДЕНО':
        r=append_styled(upload,[sku,name,c['name'],'Лемана Про','конкурент',url,f'Совпадает: {match}. {evidence}'])
        upload.cell(r,4).hyperlink=f'https://lemanapro.ru/product/{sku}/';upload.cell(r,5).hyperlink=url
        r=append_styled(details,[sku,name,brand,c['model'],competitor,c['name'],'ссылка',url,c['price'],match,evidence,'DNS: живая проверка карточки 03.12.2026'])
        details.cell(r,7).hyperlink=url
        remove.append(n)
    else:
        for col,value in {1:c['status'],7:c['name'],8:brand,9:c['model'],12:match,13:evidence,14:'DNS: живая проверка карточки 03.12.2026',15:c['price']}.items():control.cell(n,col).value=value
for n in sorted(remove, reverse=True):control.delete_rows(n)
# openpyxl shifts cell values but does not update Hyperlink.ref on deleted rows.
for row in control.iter_rows(min_row=2):
    if row[1].value is not None:
        row[4].hyperlink = f'https://lemanapro.ru/product/{row[1].value}/'
        row[9].hyperlink = row[10].value
if control.auto_filter.ref: control.auto_filter.ref=f'A1:O{control.max_row}'
confirmed={str(r[0]) for r in list(details.values)[1:]}
pending={str(r[1]) for r in list(control.values)[1:] if r[0]=='НА ПРОВЕРКУ'}
cnt=Counter(r[0] for r in list(control.values)[1:]); src=Counter()
for row in list(details.values)[1:]:src[('подтверждено',urlparse(row[7]).hostname.removeprefix('www.'))]+=1
for row in list(control.values)[1:]:
    if row[0]=='НА ПРОВЕРКУ':src[('на проверку',urlparse(row[10]).hostname.removeprefix('www.'))]+=1
for row in summary.iter_rows(min_row=2):
    label=str(row[0].value)
    values={'SKU с подтверждёнными ссылками':len(confirmed),'Подтверждённых ссылок (лист «Загрузка»)':details.max_row-1,'SKU с кандидатами только на проверку':len(pending-confirmed),'Ссылок со статусом «НА ПРОВЕРКУ»':cnt['НА ПРОВЕРКУ'],'Ссылок со статусом «ОТКЛОНЕНО»':cnt['ОТКЛОНЕНО']}
    if label in values:row[1].value=values[label]
    for (status,host),number in src.items():
        if label.strip()==f'{status}: {host}': row[1].value=number
    if label.startswith('Живая проверка карточек'):row[1].value='Прежний журнал проверок частично утрачен; новые партии и доказательства сохранены в work/checks_*.json и work/new_checks.json'
# The original workbook's counters for missing SKUs remain valid: no candidate was added or removed.
assert upload.max_row == details.max_row
pairs=[(str(r[0]),r[7]) for r in list(details.values)[1:]] + [(str(r[1]),r[10]) for r in list(control.values)[1:]]
assert len(pairs)==len(set(pairs)), 'Повтор пары SKU + URL'
assert all(sku and url and str(url).startswith('https://') for sku,url in pairs)
w.save(path)
print('saved',path,'confirmed',len(confirmed),'links',details.max_row-1,'control',cnt)
