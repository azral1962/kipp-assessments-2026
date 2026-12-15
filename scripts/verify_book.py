"""Verify the frozen data, rendered local links and student appendix coverage."""
import collections,hashlib,json,pathlib,re,urllib.parse,subprocess
from lxml import html,etree
from pypdf import PdfReader
B=pathlib.Path(__file__).resolve().parents[1];R=B.parent
output_match=re.search(r'^\s+output-dir:\s*([^\r\n#]+)',(B/'_quarto.yml').read_text(encoding='utf-8'),re.M)
OUT=B/(output_match.group(1).strip().strip('\"\'')if output_match else'_book')
d=json.loads((B/'data/snapshot.json').read_text(encoding='utf-8'));m=d['manifest'];rs=[r for r in d['records']if r['kind']=='Mahasiswa']
assert len(rs)==63 and len({r['nim']for r in rs})==63
for x in m['source_files']:assert hashlib.sha256((R/x['path']).read_bytes()).hexdigest()==x['sha256'],x['path']
assert hashlib.sha256((B/'data/rekap-nilai-akhir-kipp.xlsx').read_bytes()).hexdigest()==m['source_files'][0]['sha256']
assert (B/'bahan/rubrik.md').read_bytes()==(R/'rubrik.md').read_bytes()
pages=['index.html']+[p.name.replace('.qmd','.html')for p in sorted(B.glob('[0-9][0-9]-*.qmd'))]+['references.html']+['lampiran/'+p.name.replace('.qmd','.html')for p in sorted((B/'lampiran').glob('*.qmd'))]
assert len(pages)==19
trees={name:html.fromstring((OUT/name).read_text(encoding='utf-8'))for name in pages};bad=[];checked=0
for name,t in trees.items():
 assert not t.xpath('//*[contains(@class,"quarto-unresolved-ref")]'),name
 assert 'This is a Quarto book'not in t.text_content()
 for a in t.xpath('//*[@href or @src]'):
  raw=a.get('href')or a.get('src');u=urllib.parse.urlsplit(raw)
  if u.scheme or u.netloc or not raw or raw.startswith(('mailto:','data:')):continue
  path=urllib.parse.unquote(u.path)
  target=(OUT/name).parent/path if path else OUT/name
  if target.is_dir():target=target/'index.html'
  if not target.exists():bad.append((name,raw,'missing file'));continue
  checked+=1
  if u.fragment and target.suffix=='.html':
   dest=html.fromstring(target.read_text(encoding='utf-8'));ids=set(dest.xpath('//*[@id]/@id'))|set(dest.xpath('//a[@name]/@name'))
   if urllib.parse.unquote(u.fragment)not in ids:bad.append((name,raw,'missing anchor'))
assert not bad,bad[:30]
coverage={}
for file in ['a-peserta','b-tugas','c-uts','d-uas','e-rekap','f-audit']:
 text=trees['lampiran/'+file+'.html'].text_content();missing=[r['nim']for r in rs if r['nim']not in text]
 assert not missing,(file,missing);coverage[file]=63
# Match each saved grade row with the rendered summary, including decimal display.
t=trees['lampiran/e-rekap.html'];grade_rows=[]
for row in t.xpath('//main//table')[0].xpath('.//tbody/tr'):
 cells=[' '.join(c.text_content().split())for c in row.xpath('./td')]
 grade_rows.append(cells)
assert len(grade_rows)==63
def display(x):
 if isinstance(x,(int,float)):return str(int(x))if x==int(x)else f'{x:.2f}'.replace('.',',')
 return str(x or'BT')
for r,c in zip(rs,grade_rows):
 expected=[r['nim']]+[display(x)for x in r['cpmk']]+[display(r['average']),str(r['count_cpmk'])+'/4',display(r['final100']),r['letter']]
 assert c==expected,(r['nim'],c,expected)
pdf=OUT/'asesmen-cpmk-kipp-2026.pdf';pdf_report=None
if pdf.exists():
 reader=PdfReader(pdf);alltext='\n'.join(p.extract_text()or''for p in reader.pages)
 assert all(r['nim']in alltext for r in rs)
 assert 'Menjelaskan konsep-konsep komunikasi interpersonal'in alltext
 assert 'Perhitungan CPMK dan nilai akhir'in alltext
 assert '\ufffd'not in alltext
 review=R/'tmp/pdfs/book-review';review.mkdir(parents=True,exist_ok=True)
 subprocess.run(['pdftotext','-bbox',str(pdf),str(review/'bounds.html')],check=True,capture_output=True)
 bounds=etree.parse(str(review/'bounds.html'));ns={'h':'http://www.w3.org/1999/xhtml'}
 overflow=[(i+1,w.text)for i,p in enumerate(bounds.xpath('//h:page',namespaces=ns))for w in p.xpath('.//h:word',namespaces=ns)if float(w.get('xMin'))<20 or float(w.get('xMax'))>float(p.get('width'))-20]
 assert not overflow,overflow[:20]
 pdf_report={'pages':len(reader.pages),'all_63_NIM_present':True,'bytes':pdf.stat().st_size,'horizontal_page_overflows':0}
report={'passed':True,'html_pages':19,'local_links_checked':checked,'broken_local_links':0,'student_appendix_coverage':coverage,'snapshot_unchanged':True,'source_workbook_unchanged':True,'statistics':m['statistics'],'pdf':pdf_report}
(B/'data/book-verification.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),encoding='utf-8')
print(json.dumps(report,ensure_ascii=False))
