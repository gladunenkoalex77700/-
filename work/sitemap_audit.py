"""Count archived XML locs and exact URL membership of workbook results; not causal attribution."""
import zipfile,xml.etree.ElementTree as ET,csv,io,collections
from urllib.parse import urlsplit, urlunsplit
import openpyxl
from pathlib import Path
root=Path(__file__).resolve().parent.parent
def norm(u):
 p=urlsplit((u or '').strip());return urlunsplit(('https',p.netloc.lower().removeprefix('www.'),p.path.rstrip('/'),p.query,''))
w=openpyxl.load_workbook(root/'Ссылки конкурентов для прайсера.xlsx',read_only=True,data_only=True)
rows=[('подтверждено',str(r[0]),r[7]) for r in list(w['Подтверждено (детали)'].values)[1:]]+[(r[0],str(r[1]),r[10]) for r in list(w['Контроль'].values)[1:]]
for archive,pattern,host in [('palitra_scraper_full.zip','/sitemaps/sitemap_','palitra-vl.ru'),('tehnodrom_scraper_full.zip','/sitemaps/sitemap-iblock-54.part','tehnodrom.ru')]:
 with zipfile.ZipFile(root/archive) as z:
  names=[n for n in z.namelist() if pattern in n and n.endswith('.xml')];loc=[]
  for name in names:
   tree=ET.fromstring(z.read(name));loc.extend(e.text for e in tree.iter() if e.tag.split('}')[-1]=='loc' and e.text)
  urls=set(map(norm,loc));print(archive, 'xml_files',len(names),'loc',len(loc),'unique',len(urls))
  for status in ['подтверждено','НА ПРОВЕРКУ','ОТКЛОНЕНО']:
   pairs=[(sku,u) for st,sku,u in rows if st==status and host in urlsplit(u or '').netloc and norm(u) in urls]; print(status,'pairs',len(pairs),'sku',len(set(s for s,u in pairs)),'urls',len(set(norm(u) for s,u in pairs)))
  file=next(n for n in z.namelist() if n.endswith('palitra_products_full_union.csv' if host.startswith('palitra') else 'tehnodrom_products_vladivostok.csv'))
  data=list(csv.DictReader(io.TextIOWrapper(z.open(file),encoding='utf-8-sig')));print('export_rows',len(data),'export_exact_xml',sum(norm(r['url']) in urls for r in data))
  if host.startswith('tehnodrom'):
   from urllib.parse import urlsplit
   slug=lambda u: urlsplit(u or '').path.rstrip('/').split('/')[-1]
   counts=collections.Counter(slug(u) for u in urls); slugs=set(counts)
   print('export_slug_in_xml',sum(slug(r['url']) in slugs for r in data),'unique_xml_slugs',len(slugs),'ambiguous_slugs',sum(v>1 for v in counts.values()))
   for status in ['подтверждено','НА ПРОВЕРКУ','ОТКЛОНЕНО']:
    pairs=[(sku,u) for st,sku,u in rows if st==status and host in urlsplit(u or '').netloc and slug(u) in slugs];print('slug_candidate',status,'pairs',len(pairs),'sku',len(set(s for s,u in pairs)))
