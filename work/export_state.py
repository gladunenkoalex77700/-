import csv
from pathlib import Path
import openpyxl
root=Path(__file__).resolve().parent.parent
w=openpyxl.load_workbook(root/'Ссылки конкурентов для прайсера.xlsx', read_only=True, data_only=True)
for sheet, filename in [('Подтверждено (детали)','confirmed.csv'),('Контроль','control.csv'),('Не найдено','not_found.csv'),('Сводка','summary.csv')]:
    with (root/'work'/filename).open('w',encoding='utf-8-sig',newline='') as f:
        csv.writer(f).writerows(w[sheet].values)
    print(filename, w[sheet].max_row-1)
with (root/'work'/'main.csv').open('w',encoding='utf-8-sig',newline='') as f:
    source=openpyxl.load_workbook(root/'основной файл на что искать ссылки конкурентов.xlsx',read_only=True,data_only=True)
    csv.writer(f).writerows(source.active.values)
rows=list(w['Контроль'].values)
with (root/'work'/'dns_todo.csv').open('w',encoding='utf-8-sig',newline='') as f:
    writer=csv.writer(f); writer.writerow(rows[0]);writer.writerows(r for r in rows[1:] if r[0]=='НА ПРОВЕРКУ' and 'dns-shop.ru' in str(r[10]))
print('main.csv',source.active.max_row-1,'dns_todo.csv',sum(1 for r in rows[1:] if r[0]=='НА ПРОВЕРКУ' and 'dns-shop.ru' in str(r[10])))
