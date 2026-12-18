"""Read-only workbook extraction, reconciliation, and Quarto appendix generation.

Run with Python providing openpyxl. Never writes or regrades source workbooks.
"""
import collections,csv,hashlib,html,json,math,pathlib,re,shutil,subprocess,os
from openpyxl import load_workbook

B=pathlib.Path(os.environ.get('KIPP_BOOK_DIR',pathlib.Path(__file__).resolve().parents[1]));R=pathlib.Path(os.environ.get('KIPP_COMMONS_ROOT',B.parent))
DATA=B/'data';GEN=B/'generated';APP=B/'lampiran';ASSETS=B/'assets'
for p in [DATA,GEN,APP,ASSETS,B/'bahan/arsip']:p.mkdir(parents=True,exist_ok=True)
F=pathlib.Path(os.environ.get('KIPP_GRADEBOOK_PATH',R/'outputs/rekap-nilai-kipp-20261211/rekap-nilai-akhir-kipp.xlsx'))
PF=R/'outputs/penilaian-portal-cpmk4-20261211/penilaian-kontribusi-cpmk4.xlsx'
W=load_workbook(F,data_only=True);WF=load_workbook(F,data_only=False);PW=load_workbook(PF,data_only=True)
read=lambda p:json.loads(p.read_text(encoding='utf-8'))
BASE=read(R/'assessment-portal/final-data.json')
PROJECT=read(R/'assessment-portal/workbook-data.json')
DEC=read(R/'assessment-uts/recheck-cpmk2/decisions.json');D={x['nim']:x for x in DEC}
ADPATH=R/'assessment-uts/adopt-ai-18225059/adoption.json'
AD=read(ADPATH)if ADPATH.exists()else None
RDPATH=R/'assessment-uts/adopt-ai-18225047/adoption.json'
RD=read(RDPATH)if RDPATH.exists()else None
IDPATH=R/'assessment-uts/adopt-ai-18225021/adoption.json'
ID=read(IDPATH)if IDPATH.exists()else None
ODPATH=R/'assessment-uts/adopt-ai-18225061/adoption.json'
OD=read(ODPATH)if ODPATH.exists()else None
ADMAP={a['nim']:a for a in [AD,RD,ID,OD]if a}
for adoption_path in sorted((R/'assessment-uts').glob('adopt-ai-*/adoption.json')):
 a=read(adoption_path); ADMAP[a['nim']]=a
SEVENPATHS=sorted((R/'assessment-uts/adopt-seven-20261213').glob('[0-9]*.json'))
SEVEN={a['nim']:a for a in map(read,SEVENPATHS)}
for nim,a in SEVEN.items():
 if nim not in ADMAP or a['date']>=ADMAP[nim]['date']:ADMAP[nim]=a
ERIN_UTS_PATH=R/'assessment-uts/recheck-18225003-20261214/18225003.json'
if ERIN_UTS_PATH.exists():
 a=read(ERIN_UTS_PATH);ADMAP[a['nim']]=a
TIRTA_UTS_PATH=R/'assessment-uts/recheck-18225095-20261214/18225095.json'
if TIRTA_UTS_PATH.exists():
 a=read(TIRTA_UTS_PATH);ADMAP[a['nim']]=a
TIRTA_CORRECTION_PATH=TIRTA_UTS_PATH.parent/'adopt-refleksi-3b/adoption.json'
TIRTA_CORRECTION=read(TIRTA_CORRECTION_PATH)if TIRTA_CORRECTION_PATH.exists()else None
if TIRTA_CORRECTION:
 a=ADMAP['18225095'];s=a['sessions'][4];s.update(scores=TIRTA_CORRECTION['scores'],score4=sum(TIRTA_CORRECTION['scores'])/6,reason=TIRTA_CORRECTION['reason'],ai_rows=[TIRTA_CORRECTION['reason']]);a['cpmk4_uts_4']=avg_score=sum(sum(s['scores'])/6 for s in a['sessions'][1:])/4
TIRTA_OVERRIDE_PATH=R/'assessment-uts/override-18225095-uts3b-90-20261214/decision.json'
TIRTA_OVERRIDE=read(TIRTA_OVERRIDE_PATH)if TIRTA_OVERRIDE_PATH.exists()else None
if TIRTA_OVERRIDE:
 a=ADMAP['18225095'];s=a['sessions'][4];s['score4']=TIRTA_OVERRIDE['score100']/25;s['reason']='Ralat eksplisit dosen: nilai UTS3b 90/100 menggantikan penetapan sebelumnya 80/100. Skor rubrik tetap 17/24 (70,83/100) sebagai jejak penilaian; angka 90 tidak direkonstruksi menjadi skor dimensi. '+s['reason'];a['cpmk4_uts_4']=TIRTA_OVERRIDE['cpmk4_uts100']/25
PELANGI_DIR=R/'assessment-uts/recheck-18225027-uts1-20261214'
PELANGI=read(PELANGI_DIR/'usulan.json')if (PELANGI_DIR/'adoption.json').exists()else None
snapshot_date=AD['date']if AD else'2026-12-11'
UASPATHS=sorted((R/'assessment-taida/update-uas-20261213').glob('[0-9]*.json'))
UASPATHS+=sorted((R/'assessment-taida/update-uas-jfa-20261213').glob('[0-9]*.json'))
UASPATHS+=sorted((R/'assessment-taida/update-uas-18225003-20261214').glob('[0-9]*.json'))
UASPATHS+=sorted((R/'assessment-taida/update-uas-18225095-20261214').glob('[0-9]*.json'))
UASPATHS+=sorted((R/'assessment-taida/update-uas-18225023-20261214').glob('[0-9]*.json'))
UASPATHS+=sorted((R/'assessment-taida/update-uas-18225107-20261214').glob('[0-9]*.json'))
UASPATHS+=sorted((R/'assessment-taida/update-uas-18225069-20261216').glob('[0-9]*.json'))
UASMAP={a['nim']:a for a in map(read,UASPATHS)}
if UASMAP:snapshot_date='2026-12-13'
snapshot_date=max([snapshot_date]+[a['date']for a in ADMAP.values()]+[a['date']for a in UASMAP.values()])
LOCAL_PATHS=sorted(pathlib.Path(os.environ.get('KIPP_LOCAL_APPROVALS',R/'assessment-local/approved')).glob('*.json'))
LOCAL_WEEKLY_PATHS=sorted((R/'assessment-local/weekly').glob('*/approval.json'))
PAPER_OVERRIDE_PATHS=sorted((R/'assessment-uts').glob('paper-override-*/decision.json'))
if PAPER_OVERRIDE_PATHS:snapshot_date=max([snapshot_date]+[read(p)['date'] for p in PAPER_OVERRIDE_PATHS])
LOCAL_DECISIONS=sorted(map(read,LOCAL_PATHS),key=lambda d:d['approved_at'])
LOCAL={}
for decision in LOCAL_DECISIONS:
 for unit in decision['plan']['applied_units']:
  LOCAL[(decision['nim'],decision['assessment_type'],unit)]=decision

def local_unit(nim,kind,unit):return LOCAL.get((nim,kind,unit))

# Lecturer-adopted BT sweeps are scoped per unit; retain other historical decisions.
BT_PATHS=sorted((R/'assessment-uts').glob('adopt-bt-*/decision.json'))
BT_DECISIONS=list(map(read,BT_PATHS));BT_UNITS={}
for decision in BT_DECISIONS:
 assert decision['status']=='DIADOPSI DOSEN'
 for unit in decision['units']:BT_UNITS[(unit['nim'],unit['exam'],unit['unit'])]=unit
if BT_DECISIONS:snapshot_date=max([snapshot_date]+[d['date'] for d in BT_DECISIONS])
def bt_unit(nim,exam,unit):return BT_UNITS.get((nim,exam,unit))
WINDAPATH=R/'assessment-uts/override-winda-uts1-20261217/decision.json'
WINDA_DECISION=read(WINDAPATH) if WINDAPATH.exists() else None

# Explicit later adoptions supersede only their specified assessment units.
RECENT_PATHS=[R/p for p in [
 'assessment-uts/recheck-18225049-20261217/decision.json',
 'assessment-uts/override-sabrina-uts1-20261217/decision.json',
 'assessment-uts/adopt-18225093-20261217/decision.json',
 'assessment-uts/adopt-three-20261217/decision.json',
 'assessment-uts/adopt-18225065-20261217/decision.json',
 'assessment-uts/adopt-18225061-18225007-20261217/decision.json',
 'assessment-uts/adopt-five-20261218/decision.json',
 'assessment-uts/adopt-virdhi-20261218/decision.json',
 'assessment-uts/adopt-all-evidence-20261218/decision.json',
 'assessment-uts/adopt-aquilla-jevon-20261218/decision.json',
 'assessment-uts/adopt-farrel-20261218/decision.json',
 'assessment-uts/adopt-pending-20261218/decision.json',
 'assessment-uts/adopt-jevon-aquilla-uts-20261218-1920/decision.json'] if (R/p).exists()]
RECENT={};RECENT_DECISIONS=list(map(read,RECENT_PATHS))
for decision in RECENT_DECISIONS:
 assert decision['status']=='DIADOPSI DOSEN'
 for unit in decision.get('units',[decision]):
  u=dict(unit);u.setdefault('nim',decision.get('nim'));u.setdefault('exam','UTS')
  u.setdefault('source_url',u.get('url'));u.setdefault('reason',decision.get('basis','Penetapan dosen 17 Desember 2026'))
  u['decision_path']=next(str(p.relative_to(R)) for p in RECENT_PATHS if read(p)==decision)
  RECENT[(u['nim'],u['exam'],u['unit'])]=u
if RECENT_DECISIONS:snapshot_date=max([snapshot_date]+[d['date'] for d in RECENT_DECISIONS])

def recent_unit(nim,exam,unit):return RECENT.get((nim,exam,unit))

rows=list(csv.DictReader((R/'peserta.csv').open(encoding='utf-8-sig',newline='')))
numeric=lambda x:isinstance(x,(int,float))and not isinstance(x,bool)
def avg(xs):
 a=[x for x in xs if numeric(x)];return sum(a)/len(a)if a else'BT'
def eq(a,b):return math.isclose(a,b,abs_tol=1e-9)if numeric(a)and numeric(b)else a==b
def val(sh,r,c):
 x=W[sh].cell(r,c).value;return 'BT'if x is None else x
def url(sh,r,c):
 x=WF[sh].cell(r,c);return x.hyperlink.target if x.hyperlink else None
def sha(p):return hashlib.sha256(p.read_bytes()).hexdigest()
def fmt(x):
 if numeric(x):return str(int(x))if x==int(x)else f'{x:.2f}'.replace('.',',')
 return str(x or'BT')
def esc(x):return str(x or'BT').replace('�','–').replace('|','\\|').replace('\n',' ').replace('<','&lt;').replace('>','&gt;').replace('@','\\@').replace('catat2minggu20catatan','catat 2 minggu / 20 catatan')
def link(u,label='Bukti'):
 return f'[{esc(label)}](<{u}>)'if isinstance(u,str)and u.startswith(('https://','http://'))else'BT'
def table(headers,rs):
 return '\n'.join(['| '+' | '.join(headers)+' |','|'+'|'.join('---'for _ in headers)+'|']+['| '+' | '.join(str(x)for x in row)+' |'for row in rs])+'\n'
def write(p,s):p.write_text(s.rstrip()+'\n',encoding='utf-8')
def include(name,s):write(GEN/(name+'.qmd'),s)
assert W.sheetnames==['Sheet-1','Sheet-2','Sheet-3','Sheet-4']
assert len(rows)==len(BASE['records'])==65
records=[];formulas={s.title:{c.coordinate:c.value for row in s for c in row if c.data_type=='f'}for s in WF}
project_by={x['nim']:x for x in PROJECT['students']}
source_by={x[0]:dict(zip(['id','nim','jenis','lokasi','url','sha','catatan'],x))for x in PROJECT['sources']}
project_details=collections.defaultdict(list)
for row in list(PW['Bukti'].values)[7:]:
 if row[1]:project_details[str(row[1])].append({'kriteria':row[3],'score':row[4],'alasan':row[5],'source_ids':row[6],'document_ids':row[7]})
for i,c in enumerate(rows):
 r=i+8;base=BASE['records'][i];assert c['NIM']==str(val('Sheet-1',r,3))==base['nim'];assert c['Nama']==val('Sheet-1',r,4)
 p=project_by[c['NIM']]
 rec={'nim':c['NIM'],'nama':c['Nama'],'kind':val('Sheet-1',r,5),'csv':c,'sheet_row':r,'repo_resolved':p['resolved_repo'],
      'weekly':{'scores':{a:val('Sheet-2',r,j)for j,a in enumerate(['A01','A02','A03','A04','A05','A06','A07','A09','A10','A11','A12','A13','A14','A15'],5)},'count1':val('Sheet-2',r,19),'count3':val('Sheet-2',r,21),'line':val('Sheet-2',r,25)},
      'uts':{'score2':val('Sheet-3',r,10),'score4':val('Sheet-3',r,12),'count4':val('Sheet-3',r,11),'admin100':val('Sheet-3',r,13),'makalah_url':c['makalah'],'makalah100':val('Sheet-3',r,16) if val('Sheet-3',7,16)=='Makalah UTS /100' else 'BT','sessions':[]},
      'uas':{'paper':val('Sheet-4',r,4),'slide':val('Sheet-4',r,5),'count_taida':val('Sheet-4',r,6),'taida':val('Sheet-4',r,7),'project_scores':[val('Sheet-4',r,j)for j in range(8,13)],'project':val('Sheet-4',r,14),'count_aspects':val('Sheet-4',r,15),'score':val('Sheet-4',r,16),'nilai100':val('Sheet-4',r,17),'details':[]},
      'cpmk':[val('Sheet-1',r,j)for j in range(6,10)],'count_cpmk':val('Sheet-1',r,10),'average':val('Sheet-1',r,11),'final100':val('Sheet-1',r,12),'letter':val('Sheet-1',r,13),'coverage4':val('Sheet-1',r,14),
      'project':{k:p[k]for k in ['artifacts','learning_path','source_ids','head']},'project_rationales':project_details[c['NIM']]}
 for decision in LOCAL_DECISIONS:
  if rec['uts']['makalah100']=='BT' and decision['nim']==c['NIM'] and decision['assessment_type']=='uts' and decision['report'].get('paper100') is not None:rec['uts']['makalah100']=decision['report']['paper100']
 for k in range(5):
  rr=88+i*5+k;old=base['uts']['sesi'][k];scores=[val('Sheet-3',rr,j)for j in range(5,11)]
  sess={'sesi':val('Sheet-3',rr,4),'scores':scores,'sum24':val('Sheet-3',rr,11),'score':val('Sheet-3',rr,12),'nilai100':val('Sheet-3',rr,13),'status':val('Sheet-3',rr,14),'url':url('Sheet-3',rr,15),'note':val('Sheet-3',rr,16),'sha256':D[c['NIM']]['sha256']if k==0 and c['NIM']in D else old.get('sha256'),'locators':[x['locator']for x in old.get('petikan',[])]if not(k==0 and c['NIM']in D)else[], 'sheet_detail_row':rr}
  local=local_unit(c['NIM'],'uts',sess['sesi'])
  if (recent:=recent_unit(c['NIM'],'UTS',sess['sesi'].replace('uts-',''))):
   assert scores==recent['scores'] and sess['url']==recent['source_url'],(c['NIM'],sess['sesi'],'recent adoption')
   sess.update(sha256=recent.get('sha256'),locators=[],blob_sha=recent.get('blob_sha'),decision_basis=recent['reason'],decision_path=recent['decision_path'])
  elif local:
   adopted=next(s for s in local['report']['sessions'] if s['sesi']==sess['sesi']);assert scores==adopted['scores']
   sess.update(sha256=hashlib.sha256(adopted.get('source_text','').encode()).hexdigest(),locators=[],decision_basis='Local LLM; reviewed by '+local['assessor']+' '+local['approved_at'])
  elif WINDA_DECISION and c['NIM']==WINDA_DECISION['nim'] and k==0:
   assert scores==WINDA_DECISION['scores'] and sess['url']==WINDA_DECISION['url']
   sess.update(decision_basis=WINDA_DECISION['reason'],previous_scores=WINDA_DECISION['previous_scores'])
  elif (bt:=bt_unit(c['NIM'],'UTS',sess['sesi'].replace('uts-',''))):
   assert scores==bt['proposed_scores']
   sess.update(sha256=bt['sha256'],locators=[e['evidence']['locator'] for e in bt.get('criteria',[])],decision_basis='Hasil pemeriksaan BT diadopsi dosen 17 Desember 2026')
  elif c['NIM']in ADMAP:
   a=ADMAP[c['NIM']];adopted=a['sessions'][k];assert adopted['scores']==scores
   evidence_notes=adopted.get('ai_rows') or [x['reason'] for x in adopted.get('dimensions',[])] or [adopted.get('reason','')]
   sess.update(sha256=hashlib.sha256(adopted['source_text'].encode()).hexdigest(),locators=sorted(set(re.findall(r'U\d{3}', ' '.join(evidence_notes)))),decision_basis='Usulan AI diadopsi dosen pada '+a['date'])
  expect=sum(scores)/6 if all(numeric(x)for x in scores)else'BT'
  if TIRTA_OVERRIDE and c['NIM']=='18225095'and k==4 and not local:
   assert scores==TIRTA_OVERRIDE['rubric_scores_retained'];expect=TIRTA_OVERRIDE['score100']/25
   sess.update(rubric_score4=sum(scores)/6,override=TIRTA_OVERRIDE,decision_basis='Penetapan eksplisit dosen: 90/100; skor rubrik sebelumnya dipertahankan')
  assert eq(sess['score'],expect),(c['NIM'],k)
  if PELANGI and c['NIM']==PELANGI['nim']and k==0 and not local:
   assert scores==PELANGI['scores'] and sess['url']==PELANGI['url']
   sess.update(sha256=hashlib.sha256(PELANGI['source_text'].encode()).hexdigest(),locators=sorted(set(re.findall(r'U\d{3}',PELANGI['source_text']))),decision_basis='UTS1 independen diadopsi dosen '+PELANGI['date'])
  rec['uts']['sessions'].append(sess)
 for k in range(2):
  rr=88+i*2+k;kind=['paper','slide'][k];a=base['taida_stages'].get(kind,{})
  rec['uas']['details'].append({'jenis':kind,'scores':[val('Sheet-4',rr,j)for j in range(5,10)],'score':val('Sheet-4',rr,11),'nilai100':val('Sheet-4',rr,12),'url':url('Sheet-4',rr,13),'note':val('Sheet-4',rr,14),'sha256':a.get('sha256_teks'),'sheet_detail_row':rr})
  aa=rec['uas']['details'][-1];assert eq(aa['score'],avg(aa['scores'])if all(numeric(x)for x in aa['scores'])else'BT')
  local=local_unit(c['NIM'],'uas',kind)
  if (recent:=recent_unit(c['NIM'],'UAS',kind)):
   assert aa['scores']==recent['scores'] and aa['url']==recent['source_url']
   aa.update(sha256=recent.get('sha256'),blob_sha=recent.get('blob_sha'),decision_basis=recent['reason'],decision_path=recent['decision_path'])
  elif local:
   ar=next(a for a in local['report']['artifacts'] if a['jenis']==kind);assert aa['scores']==ar['scores']
   sources=ar.get('review',{}).get('sources',[])
   aa.update(sha256=sources[0]['sha256'] if sources else None,decision_basis='Local LLM; reviewed by '+local['assessor']+' '+local['approved_at'])
  elif (bt:=bt_unit(c['NIM'],'UAS',kind)):
   assert aa['scores']==bt['proposed_scores'] and aa['url']==bt['source_url']
   aa.update(sha256=bt['sha256'],blob_sha=bt['blob'],decision_basis='Hasil pemeriksaan BT diadopsi dosen 17 Desember 2026')
  elif c['NIM'] in UASMAP:
   update=UASMAP[c['NIM']];ar=update['artifacts'][k]
   assert aa['scores']==ar['scores'] and aa['url']==ar['url']
   source=next(x for x in update['sources'] if x.get('sha')==ar['sha'])
   aa.update(sha256=hashlib.sha256(source['content'].encode()).hexdigest(),blob_sha=ar['sha'],decision_basis='Pembaruan UAS dosen '+update['date'])
 local=local_unit(c['NIM'],'uas','project')
 if (recent:=recent_unit(c['NIM'],'UAS','project')):
  assert rec['uas']['project_scores']==recent['scores']
  rec['uas']['project_update_note']=recent['reason']
  rec['project_rationales']=[{'kriteria':'P'+str(j+1),'score':s,'alasan':recent.get('reasons',[recent['reason']]*5)[j],'source_ids':'ADOPT-'+c['NIM'],'document_ids':''} for j,s in enumerate(recent['scores'])]
  for j,u in enumerate([recent['source_url']]+recent.get('evidence_urls',[]),1):
   sid='ADOPT-'+c['NIM']+'-'+str(j)
   source_by[sid]={'id':sid,'nim':c['NIM'],'jenis':'project','lokasi':'Pemeriksaan ulang Desember 2026','url':u,'sha':None,'catatan':recent['reason']}
   rec['project']['source_ids'].append(sid)
 elif local:
  update=local['report'];assert rec['uas']['project_scores']==update['project_scores']
  rec['project_rationales']=[{'kriteria':'P'+str(j+1),'score':s,'alasan':update['project_reasons'][j],'source_ids':'local-approved','document_ids':''} for j,s in enumerate(update['project_scores'])]
  rec['uas']['project_update_note']=update.get('project_note','')
  for j,source in enumerate(update.get('project_review',{}).get('sources',[]),1):
   sid='LOCAL-'+c['NIM']+'-'+str(j)
   source_by[sid]={'id':sid,'nim':c['NIM'],'jenis':'project','lokasi':source.get('path') or 'Local LLM approved evidence','url':source.get('url') or '', 'sha':source.get('sha256'),'catatan':'Reviewed by '+local['assessor']}
   rec['project']['source_ids'].append(sid)
 elif (bt:=bt_unit(c['NIM'],'UAS','project')):
  assert rec['uas']['project_scores']==bt['proposed_scores']
  rec['uas']['project_update_note']=bt['reason']
  sid='BT-'+c['NIM']+'-P3'
  source_by[sid]={'id':sid,'nim':c['NIM'],'jenis':'project','lokasi':'PR17: respons tertulis individual','url':bt['source_url'],'sha':None,'catatan':bt['reason']}
  rec['project']['source_ids'].append(sid)
  for j,item in enumerate(x for x in rec['project_rationales'] if not str(x['kriteria']).startswith('K3')):
   if j==2:item.update(score=bt['proposed_scores'][2],alasan=bt['reason'],source_ids=sid)
 elif c['NIM'] in UASMAP:
  update=UASMAP[c['NIM']];assert rec['uas']['project_scores']==update['project_scores']
  rec['uas']['project_update_note']=update['project_note']
  for j,item in enumerate(x for x in rec['project_rationales'] if not str(x['kriteria']).startswith('K3')):
   if j<len(update['project_scores']):item.update(score=update['project_scores'][j],alasan=update['project_note'])
 if rec['kind']=='Mahasiswa':
  s=rec['weekly']['scores'];assert eq(rec['cpmk'][0],avg([s[k]for k in ['A02','A03','A04']]))
  assert eq(rec['cpmk'][2],avg([s[k]for k in ['A04','A05','A06','A07','A09','A10','A11','A12','A13']]))
  assert eq(rec['cpmk'][1],rec['uts']['sessions'][0]['score'])
  assert eq(rec['uts']['score4'],avg([x['score']for x in rec['uts']['sessions'][1:]]))
  ps=rec['uas']['project_scores'];assert eq(rec['uas']['project'],sum(x*w for x,w in zip(ps,[.1875,.25,.25,.1875,.125]))if all(numeric(x)for x in ps)else'BT')
  assert eq(rec['uas']['taida'],avg([rec['uas']['paper'],rec['uas']['slide']]))
  assert eq(rec['uas']['score'],avg([rec['uas']['taida'],rec['uas']['project']]))
  assert eq(rec['cpmk'][3],avg([rec['uts']['score4'],rec['uas']['score']]))
  assert eq(rec['average'],avg(rec['cpmk']))
  expected=avg(rec['cpmk'])*25 if all(numeric(x)for x in rec['cpmk'])else'BT';assert eq(rec['final100'],expected)
  grade=next((s for cut,s in [(90,'A'),(80,'AB'),(70,'B'),(60,'BC'),(50,'C'),(40,'D'),(0,'E')]if expected>=cut),'E')if numeric(expected)else'BT';assert rec['letter']==grade
 records.append(rec)
students=[r for r in records if r['kind']=='Mahasiswa'];excluded=[r for r in records if r['kind']!='Mahasiswa'];assert len(students)==63
counts=collections.Counter(r['letter']for r in students)
stats={'peserta_csv':len(records),'mahasiswa':len(students),'nonmahasiswa':len(excluded),'nilai_akhir_lengkap':sum(numeric(r['final100'])for r in students),'BT_nilai_akhir':sum(not numeric(r['final100'])for r in students),'huruf':dict(counts),'CPMK_numerik':[sum(numeric(r['cpmk'][j])for r in students)for j in range(4)],'CPMK_BT':[sum(not numeric(r['cpmk'][j])for r in students)for j in range(4)],'pages_tercantum':sum(bool(r['csv']['pages'])for r in students),'UTS_admin_terukur':sum(numeric(r['uts']['admin100'])for r in students),'UTS_sesi_terukur':[sum(numeric(r['uts']['sessions'][k]['score'])for r in students)for k in range(5)],'UAS_TAIDA_terukur':sum(numeric(r['uas']['taida'])for r in students),'UAS_proyek_terukur':sum(numeric(r['uas']['project'])for r in students),'UAS_aspek_terukur':sum(numeric(r['uas']['score'])for r in students)}
for s in W:
 for row in s:
  for c in row:assert c.data_type!='e',(s.title,c.coordinate,c.value)

# Archive the previous local rubric before synchronising the canonical version.
rub=B/'bahan/rubrik.md';canonical=R/'rubrik.md'
if rub.exists()and rub.read_bytes()!=canonical.read_bytes():
 shutil.copy2(rub,B/'bahan/arsip'/('rubrik-avant-'+sha(rub)[:12]+'.md'))
shutil.copy2(canonical,rub);shutil.copy2(R/'peserta.csv',B/'bahan/peserta.csv');shutil.copy2(F,DATA/F.name)
inputs=[F,PF,canonical,R/'peserta.csv',B/'bahan/Mata Kuliah _ SIX.pdf',B/'bahan/nilai-sementara.md',R/'assessment-uts/recheck-cpmk2/decisions.json',R/'assessment-uts/recheck-cpmk2/verification.json',R/'assessment-portal/final-data.json',R/'assessment-portal/workbook-data.json',R/'assessment-taida/build_report.py']
if AD:inputs.append(ADPATH)
if RD:inputs.append(RDPATH)
if ID:inputs.append(IDPATH)
if OD:inputs.append(ODPATH)
inputs.extend(p for p in sorted((R/'assessment-uts').glob('adopt-ai-*/adoption.json')) if p not in inputs)
inputs.extend(UASPATHS)
inputs.extend(BT_PATHS)
inputs.extend(RECENT_PATHS)
if (R/'assessment-uts/adopt-all-evidence-20261218/decision.json').exists():
 inputs.extend(R/'assessment-uts/all-evidence-sweep-20261218'/name for name in ['proposal.json','hasil-verifikasi.md','verification.json'])
if (R/'assessment-uts/adopt-aquilla-jevon-20261218/decision.json').exists():
 for nim in ['18225017','18225051']:
  inputs.extend(R/f'assessment-uts/recheck-{nim}-20261218'/name for name in ['proposal.json','hasil-pemeriksaan.md','verification.json'])
if (R/'assessment-uts/adopt-farrel-20261218/decision.json').exists():
 inputs.extend(R/'assessment-uts/recheck-18225121-20261218'/name for name in ['proposal.json','hasil-pemeriksaan.md','verification.json'])
if (R/'assessment-uts/adopt-pending-20261218/decision.json').exists():
 for dirname in ['recheck-18225089-20261218','recheck-18225051-20261218-1807','recheck-18225017-20261218-1807']:
  inputs.extend(R/'assessment-uts'/dirname/name for name in ['proposal.json','hasil-pemeriksaan.md','verification.json'])
if (R/'assessment-uts/adopt-jevon-aquilla-uts-20261218-1920/decision.json').exists():
 for nim in ['18225051','18225017','18225089']:
  inputs.extend(R/'assessment-uts/recheck-three-20261218-1920'/nim/name for name in ['proposal.json','hasil-pemeriksaan.md','verification.json'])
if WINDA_DECISION:inputs.append(WINDAPATH)
inputs.extend(p for p in [R/'assessment-taida/update-uas-jfa-20261213/source-check.json',R/'assessment-taida/update-uas-jfa-20261213/verification.json']if p.exists())
inputs.extend(SEVENPATHS)
WEEKLY_AUDIT=max(p.parent for p in (R/'assessment-portal').glob('refresh-weekly-*/verification.json'))
WEEKLY_SOURCE=B/'bahan/nilai-sementara.md'
weekly_expected=read(WEEKLY_AUDIT/'input.json')['source_sha256']
if sha(WEEKLY_SOURCE)!=weekly_expected and not any(read(p).get('weekly_markdown_sha256')==sha(WEEKLY_SOURCE) for p in LOCAL_WEEKLY_PATHS):
 frozen=sorted(p for p in (B/'bahan').glob('nilai-mingguan-diadopsi-*.md') if sha(p)==weekly_expected)
 assert len(frozen)==1,'Sumber mingguan berubah; diperlukan satu snapshot sumber yang sesuai keputusan terakhir'
 WEEKLY_SOURCE=frozen[0]
 inputs=[WEEKLY_SOURCE if p==B/'bahan/nilai-sementara.md' else p for p in inputs]
inputs.extend(p for p in [WEEKLY_AUDIT/'input.json',WEEKLY_AUDIT/'verification.json']if p.exists())
inputs.extend(p for p in [ERIN_UTS_PATH,ERIN_UTS_PATH.parent/'source-check.json',ERIN_UTS_PATH.parent/'verification.json',R/'assessment-taida/update-uas-18225003-20261214/source-check.json',R/'assessment-taida/update-uas-18225003-20261214/verification.json']if p.exists())
inputs.extend(p for p in [TIRTA_UTS_PATH,TIRTA_UTS_PATH.parent/'sources.json',TIRTA_UTS_PATH.parent/'adoption-verification.json']if p.exists())
inputs.extend(p for p in [TIRTA_CORRECTION_PATH,TIRTA_CORRECTION_PATH.parent/'verification.json',R/'assessment-taida/recheck-18225023-20261214/sources.json',R/'assessment-taida/update-uas-18225023-20261214/verification.json']if p.exists())
inputs.extend(p for p in [TIRTA_OVERRIDE_PATH,TIRTA_OVERRIDE_PATH.parent/'verification.json']if p.exists())
inputs.extend(p for p in [R/'assessment-taida/adopt-18225107-20261214/decision.json',R/'assessment-taida/adopt-18225107-20261214/verification.json',R/'assessment-taida/recheck-18225107-20261214/proposal.json',R/'assessment-taida/recheck-18225107-20261214/evidence-manifest.json']if p.exists())
for nim in ['18225055','18225077']:
 inputs.extend(p for p in [R/f'assessment-uts/adopt-ai-{nim}/verification.json',R/f'assessment-uts/recheck-{nim}-20261215/proposal.json',R/f'assessment-uts/recheck-{nim}-20261215/sources.json']if p.exists())
if PELANGI:inputs.extend(PELANGI_DIR/n for n in ['usulan.json','adoption.json','verification.json']if (PELANGI_DIR/n).exists())
inputs.extend(LOCAL_PATHS)
inputs.extend(PAPER_OVERRIDE_PATHS)
inputs.extend(LOCAL_WEEKLY_PATHS)
def input_label(p):
 try:return p.relative_to(R).as_posix()
 except ValueError:return str(p.resolve())
manifest={'snapshot_date':snapshot_date,'timezone':'Asia/Jakarta','status':'Penilaian berbantuan AI; usulan AI Keisha dan Rijal serta penilaian ulang independen Ihsan serta Olsen diadopsi dosen 12 Desember 2026; kasus lain mengikuti status moderasi sebelumnya','workbook':'rekap-nilai-akhir-kipp.xlsx','source_files':[{'path':input_label(p),'sha256':sha(p),'bytes':p.stat().st_size}for p in inputs],'reconciliation':{'passed':True,'students':63,'rows_preserved':65,'workbook_formula_errors':0,'all_student_results_reconciled':True,'source_workbooks_modified':False},'statistics':stats}
if UASMAP:manifest['status']='Snapshot 13 Desember 2026: tugas mingguan terbaru dan pembaruan UAS Orkhan, Faiq, Aquilla telah diterapkan. Usulan pemeriksaan ulang UTS tujuh mahasiswa tanggal 13 Desember belum diadopsi.'
if SEVEN:manifest['status']='Snapshot 13 Desember 2026: skor mingguan terkini, pembaruan UAS tiga mahasiswa, dan penilaian ulang UTS tujuh mahasiswa telah diterapkan atas instruksi dosen. BT dipertahankan untuk bukti yang belum cukup.'
if (R/'assessment-taida/update-uas-jfa-20261213/verification.json').exists():manifest['status']='Snapshot 13 Desember 2026: tugas mingguan terkini, adopsi UTS termasuk Jevon/Ragawa/Fayza, serta pemeriksaan ulang UAS Jevon/Fayza/Aquilla telah diterapkan atas instruksi dosen. Aquilla dikonfirmasi sebagai NIM 18225017. BT tetap bukan nol.'
if ERIN_UTS_PATH.exists():manifest['status']='Snapshot 14 Desember 2026: pembaruan tugas mingguan pukul 06.47 WIB serta penilaian ulang independen UTS/UAS Erin (18225003) diterapkan atas instruksi dosen. Nilai mahasiswa lain hanya berubah mengikuti pembaruan skor mingguan. BT bukan nol.'
if TIRTA_UTS_PATH.exists():manifest['status']='Snapshot 14 Desember 2026: '+read(WEEKLY_AUDIT/'input.json')['source_updated']+' Nilai UTS/UAS Erin dan Tirta yang telah diadopsi dosen dipertahankan. UTS3b Tirta tetap BT; atribusi artikel UAS dicatat. BT bukan nol.'
if PELANGI:manifest['status']+=' UTS1 Pelangi (18225027) terbaru diadopsi 19/24; CPMK2 dan nilai akhir kini numerik. Empat sesi UTS lainnya tetap BT.'
if TIRTA_CORRECTION:manifest['status']=manifest['status'].replace('UTS3b Tirta tetap BT','UTS3b Tirta dikoreksi menjadi 17/24 berdasarkan refleksi bagian D')+' UAS Maximillian (18225023) diperbarui sesuai keputusan dosen; nilai mingguan dan UTS lain dipertahankan.'
if TIRTA_OVERRIDE:manifest['status']+=' Keputusan dosen berikutnya menetapkan nilai UTS3b Tirta 90/100, menggantikan nilai sesi 70,83; skor rubrik 17/24 tetap disimpan sebagai riwayat.'
if '18225107' in UASMAP:manifest['status']+=' Penilaian ulang UTS dan UAS Kafka (18225107) diadopsi dosen: CPMK2 91,67; CPMK4 semester 93,88; nilai akhir 92,22 (A).'
if all(n in ADMAP and ADMAP[n]['date']=='2026-12-15' for n in ['18225055','18225077']):
 manifest['status']='Snapshot 15 Desember 2026: '+read(WEEKLY_AUDIT/'input.json')['source_updated']+' Penilaian ulang UTS Dimas (18225055) dan Aqila (18225077) yang telah diadopsi dosen memakai bukti versi terbaru. UTS2a Aqila kini numerik; nilai semester memakai skor mingguan terkini. Seluruh keputusan UTS/UAS sebelumnya, termasuk Kafka dan nilai UTS3b Tirta 90/100, dipertahankan. BT bukan nol.'
if snapshot_date=='2026-12-16':manifest['status']='Snapshot 16 Desember 2026: adopsi UTS Mouristio (18225119), Sabrina (18225073), dan Olsen (18225061) diterapkan. Skor mingguan serta UAS tersimpan dipertahankan. Refleksi tertulis dibedakan dari pelaksanaan dialog; BT tetap bukan nol.'
manifest['local_llm_approved_decisions']=[{'decision_id':d['decision_id'],'nim':d['nim'],'assessor':d['assessor'],'approved_at':d['approved_at'],'applied_units':d['plan']['applied_units']} for d in LOCAL_DECISIONS]
manifest['local_weekly_synchronizations']=[read(p) for p in LOCAL_WEEKLY_PATHS]
manifest['paper_score_decisions']=[{'date':read(p)['date'],'basis':read(p)['basis'],'paper100':read(p)['paper100'],'student_count':read(p)['student_count']} for p in PAPER_OVERRIDE_PATHS]
if PAPER_OVERRIDE_PATHS:manifest['status']+=' Makalah UTS ditetapkan 100 untuk 63 mahasiswa oleh dosen pada 17 Desember 2026; skor sesi dan CPMK dipertahankan.'
if BT_DECISIONS:
 manifest['status']='Snapshot 17 Desember 2026: nilai mingguan terkini serta hasil pemeriksaan BT UTS/UAS telah diadopsi dosen. Sebanyak 28 sesi UTS dan 6 komponen UAS kini numerik; dua sesi memperoleh skor parsial dan tetap BT. Penetapan makalah UTS 100 dan UTS3b Tirta 90 dipertahankan.'
 manifest['bt_sweep_adoptions']=[{'date':d['date'],'basis':d['basis'],'students':d['student_count'],'UTS_numeric':d['UTS_numeric_units'],'UAS_numeric':d['UAS_numeric_units']} for d in BT_DECISIONS]
if WINDA_DECISION:
 manifest['status']+=' Winda (18225069): D1 dan D2 UTS1 ditetapkan 4 oleh dosen; UTS1/CPMK2 87,50 dan nilai akhir 92,01 (A).'
 manifest['lecturer_criterion_decisions']=[{'nim':WINDA_DECISION['nim'],'date':WINDA_DECISION['date'],'previous_scores':WINDA_DECISION['previous_scores'],'scores':WINDA_DECISION['scores'],'reason':WINDA_DECISION['reason']}]
if LOCAL_DECISIONS:manifest['status']+=' Pembaruan local LLM dimoderasi dosen; rincian pada register persetujuan.'
if RECENT_DECISIONS:
 manifest['recent_adoptions']=[dict(path=str(p.relative_to(R)),sha256=sha(p)) for p in RECENT_PATHS]
 manifest['status']='Snapshot '+snapshot_date+': seluruh keputusan dosen yang tercatat pada recent_adoptions diterapkan sesuai lingkup unitnya, termasuk hasil verifikasi seluruh 63 repo, pembaruan UAS Aquilla/Jevon dan UTS1 Farrel. CPMK2 serta nilai akhir Farrel kini numerik setelah transkrip dialog diri terbaru diadopsi. UTS1 Jevon tetap 62,50. '+read(WEEKLY_AUDIT/'input.json')['source_updated']+' BT bukan nol. UTS1 Virdhi, makalah UTS 100, UTS3b Tirta 90 dan override Winda/Sabrina dipertahankan; usulan UAS Virdhi yang belum diadopsi tidak diterapkan.'
include('local-llm','## Penilaian LLM lokal\n\nPrompt UTS, TAIDA, dan proyek tertulis memakai paket kalibrasi Commons 20261216-v4. Model hanya mengusulkan skor; setiap perubahan resmi menyimpan persetujuan dosen, hash sumber, prompt, workbook sebelum/sesudah dan kutipan bukti. Formula workbook yang sama menghitung CPMK dan nilai akhir. BT tidak diubah menjadi nol; nilai dosen yang ditetapkan eksplisit dipertahankan kecuali diganti secara eksplisit.\n\n'+table(['NIM','Jenis','Penilai','Waktu UTC','Unit diterapkan'],[[d['nim'],d['assessment_type'],esc(d['assessor']),d['approved_at'][:16].replace('T',' '),', '.join(d['plan']['applied_units'])] for d in LOCAL_DECISIONS]))
write(DATA/'snapshot.json',json.dumps({'manifest':manifest,'records':records,'project_sources':list(source_by.values()),'artifacts':PROJECT['artifacts']},ensure_ascii=False,indent=2))
write(DATA/'formulas.json',json.dumps(formulas,ensure_ascii=False,indent=2));write(DATA/'manifest.json',json.dumps(manifest,ensure_ascii=False,indent=2))
with (DATA/'rekap-mahasiswa.csv').open('w',encoding='utf-8-sig',newline='')as h:
 writer=csv.writer(h);writer.writerow(['NIM','Nama','CPMK1_4','CPMK2_4','CPMK3_4','CPMK4_4','Rata_rata_terukur_4','CPMK_terukur','Nilai_akhir_100','Huruf','Portal','Repo'])
 for r in students:writer.writerow([r['nim'],r['nama'],*r['cpmk'],r['average'],r['count_cpmk'],r['final100'],r['letter'],r['csv']['pages'],r['csv']['repo']])

include('ringkasan',f"""Data dibekukan pada **{int(snapshot_date[-2:])} Desember 2026 (Asia/Jakarta)**. Dari **{len(students)} mahasiswa**, **{stats['nilai_akhir_lengkap']}** memiliki nilai akhir lengkap dan **{stats['BT_nilai_akhir']}** masih BT pada sedikitnya satu CPMK. Daftar CSV berisi {len(records)} baris, termasuk {len(excluded)} baris nonmahasiswa yang dikecualikan dari statistik nilai.

"""+table(['CPMK','Terukur','BT','Cakupan angka'],[[str(j+1),str(stats['CPMK_numerik'][j]),str(stats['CPMK_BT'][j]),['Penjelasan prinsip interpersonal','Demonstrasi diri melalui UTS1','Penjelasan prinsip publik','Komunikasi profesional; bukti tertulis/simulasi'][j]]for j in range(4)]))
include('distribusi',table(['Huruf','Jumlah mahasiswa'],[[l,str(counts[l])]for l in ['A','AB','B','BC','C','D','E','BT']]))
include('sesi',table(['Komponen','Terukur','BT'],[[k,str(n),str(63-n)]for k,n in zip(['UTS1','UTS2a','UTS2b','UTS3a','UTS3b'],stats['UTS_sesi_terukur'])]+[['Nilai UTS administratif',str(stats['UTS_admin_terukur']),str(63-stats['UTS_admin_terukur'])]]))
include('uas',table(['Aspek','Terukur','BT'],[[label,str(n),str(63-n)]for label,n in [('TAIDA paper/slide',stats['UAS_TAIDA_terukur']),('Proyek tertulis',stats['UAS_proyek_terukur']),('Gabungan aspek UAS',stats['UAS_aspek_terukur'])]]))

pending=[]
for r in students:
 missing=[f'CPMK{j+1}'for j,x in enumerate(r['cpmk'])if not numeric(x)]
 if not missing:continue
 why=[]
 if 'CPMK1'in missing:why.append('A02–A04 belum memiliki skor numerik.')
 if 'CPMK3'in missing:why.append('Seluruh tugas yang dipetakan ke CPMK3 belum bernilai.')
 if 'CPMK2'in missing:
  if r['nim']in D:
   d=D[r['nim']];why.extend(x for j,x in enumerate(d['rationales'])if len(d['rationales'])!=6 or d['scores'][j]=='BT')
  else:why.append(r['uts']['sessions'][0]['note'])
 if 'CPMK4'in missing:why.append('Seluruh sesi profesional UTS dan kedua aspek UAS masih BT.')
 pending.append([r['nim'],esc(r['nama']),', '.join(missing),esc(' '.join(why))])
include('bt',table(['NIM','Nama','Belum lengkap','Penyebab'],pending))

write(APP/'a-peserta.qmd','# Daftar mahasiswa dan portal portfolio {#sec-peserta}\n\n'+f"Terdapat {len(students)} mahasiswa. Tautan portal berasal dari kolom `pages`; {stats['pages_tercantum']} terisi. Status **tercantum** berarti ada pada CSV, bukan klaim pemeriksaan HTTP baru. Tautan sumber bukti versi commit berbeda dari halaman portal yang dapat berubah.\n\n"+table(['No.','NIM','Nama','Portal portfolio','Repo'],[[str(i+1),r['nim'],esc(r['nama']),link(r['csv']['pages'],'Portal'),link(r['csv']['repo'],'Repo')]for i,r in enumerate(students)])+'\n## Baris nonmahasiswa\n\nTidak dimasukkan ke statistik atau perhitungan hasil kelas.\n\n'+table(['NIM / ID','Nama','Jenis'],[[r['nim'],esc(r['nama']),esc(r['kind'])]for r in excluded]))

t='# Nilai tugas mingguan {#sec-tugas-lampiran}\n\nSemua skor berskala /4. BT bukan nol. A08 merupakan UTS dan tidak terdapat dalam tabel mingguan sumber. A01/A14/A15 dipertahankan tetapi belum dipakai pada CPMK1/3.\n\n'
for title,keys in [('A01–A07',['A01','A02','A03','A04','A05','A06','A07']),('A09–A15',['A09','A10','A11','A12','A13','A14','A15'])]:
 t+='## '+title+'\n\n'+table(['NIM']+keys,[[r['nim']]+[fmt(r['weekly']['scores'][k])for k in keys]for r in students])+'\n'
t+='## Kontribusi pada CPMK\n\n'+table(['NIM','Nama','CPMK1 /4','Cakupan /3 tugas','CPMK3 /4','Cakupan /9 tugas'],[[r['nim'],esc(r['nama']),fmt(r['cpmk'][0]),str(r['weekly']['count1'])+'/3',fmt(r['cpmk'][2]),str(r['weekly']['count3'])+'/9']for r in students])
write(APP/'b-tugas.qmd',t)

t='# Nilai UTS {#sec-uts-lampiran}\n\nSkor sesi dan kontribusi CPMK berskala /4. M adalah nilai makalah pra-UTS /100, ditetapkan 100 oleh dosen untuk seluruh mahasiswa pada 17 Desember 2026. Nilai administratif UTS /100 tetap BT bila sesi wajib belum terukur.\n\n'
t+='## Rekap sesi\n\n'+table(['NIM','S1','S2a','S2b','S3a','S3b','M /100','UTS /100'],[[r['nim']]+[fmt(x['score'])for x in r['uts']['sessions']]+[fmt(r['uts']['makalah100']),fmt(r['uts']['admin100'])]for r in students])
t+='\n## Kontribusi CPMK\n\n'+table(['NIM','Nama','CPMK2 /4','CPMK4-UTS /4','Sesi CPMK4 terukur'],[[r['nim'],esc(r['nama']),fmt(r['uts']['score2']),fmt(r['uts']['score4']),str(r['uts']['count4'])+'/4']for r in students])
t+='\n## Rincian individu\n\nD1 tujuan/konteks; D2 persepsi/validasi; D3 repertoar; D4 eksekusi; D5 adaptasi; D6 refleksi. Pada penilaian awal, alasan mengacu pada penelaahan bukti. Khusus Keisha (18225059) dan Rijal (18225047), enam skor usulan AI setiap laporan serta penilaian ulang independen Ihsan (18225021) dan Olsen (18225061) diadopsi atas instruksi dosen pada 12 Desember 2026 dan diberi label sumber keputusan.\n\n'
for r in students:
 t+=f"### {r['nim']} — {esc(r['nama'])} {{#uts-{r['nim']}}}\n\n"+table(['Sesi','D1','D2','D3','D4','D5','D6','Skor /4'],[[s['sesi']]+[fmt(x)for x in s['scores']]+[fmt(s['score'])]for s in r['uts']['sessions']])+'\n'
 t+='Makalah pra-UTS: '+link(r['uts']['makalah_url'],'Sumber makalah')+'; nilai resmi: '+fmt(r['uts']['makalah100'])+'.\n\n'
 for s in r['uts']['sessions']:t+=f"**{s['sesi']} — {fmt(s['nilai100'])}/100.** {link(s['url'])}. {esc(s['status'])}. {esc(s['note'])}\n\n"
write(APP/'c-uts.qmd',t)

t='# Nilai UAS {#sec-uas-lampiran}\n\nAngka di sini adalah aspek UAS yang berkontribusi pada CPMK4. Skor rancangan pesan tertulis tidak membuktikan performa lisan/nonverbal atau dialog langsung. Skor gabungan UAS /100 bukan penilaian seluruh kriteria presentasi lisan.\n\n'
t+='## Rekap aspek /4\n\n'+table(['NIM','Paper','Slide','TAIDA','Proyek','CPMK4-UAS','UAS /100'],[[r['nim']]+[fmt(r['uas'][k])for k in ['paper','slide','taida','project','score','nilai100']]for r in students])
t+='\n## Kontribusi dan alasan individual\n\nP1 audiens; P2 makna/bukti; P3 dialog tertulis; P4 tindak lanjut; P5 akuntabilitas. Bobot: 18,75%; 25%; 25%; 18,75%; 12,5%.\n\n'
for r in students:
 t+=f"### {r['nim']} — {esc(r['nama'])} {{#uas-{r['nim']}}}\n\n**Artefak tematik:** {esc(r['project']['artifacts'])}.\n\n**Learning path:** {esc(r['project']['learning_path'])}. Penulisan, integrasi dan review dibedakan sesuai bukti; keanggotaan tim tidak otomatis berarti menyusun seluruh karya.\n\n"
 t+=table(['Aspek','T / P1','At / P2','I / P3','D / P4','Ac / P5','Skor /4'],[[a['jenis']]+[fmt(x)for x in a['scores']]+[fmt(a['score'])]for a in r['uas']['details']]+[['Proyek']+[fmt(x)for x in r['uas']['project_scores']]+[fmt(r['uas']['project'])]])+'\n'
 for a in r['uas']['details']:t+=f"**{a['jenis']}:** {link(a['url'])}. {esc(a['note'])}\n\n"
 if r['nim'] in UASMAP and UASMAP[r['nim']].get('project_evidence'):t+='**Bukti proyek pemeriksaan ulang:** '+ '; '.join(link(u,'Bukti '+str(i+1))for i,u in enumerate(UASMAP[r['nim']]['project_evidence']))+'.\n\n'
 for j,a in enumerate(r['project_rationales']):
  # Preserve only the five written criteria; original oral row remains in source archive.
  if str(a['kriteria']).startswith('K3'):continue
  t+=f"**{esc(a['kriteria'])}:** {esc(a['alasan'])}\n\n"
 ids=r['project']['source_ids'];t+='**Bukti kontribusi:** '+('; '.join(link(source_by[k]['url'],k)for k in ids if k in source_by and source_by[k]['url'].startswith('http'))or'BT — belum ada rujukan eksternal yang dapat ditautkan')+'.\n\n'
write(APP/'d-uas.qmd',t)

t='# Rekap CPMK dan nilai akhir {#sec-rekap}\n\n'+ '[Unduh spreadsheet empat sheet](../data/rekap-nilai-akhir-kipp.xlsx) · [CSV rekap](../data/rekap-mahasiswa.csv).\n\nSemua skor CPMK dan rata-rata berskala /4; nilai akhir berskala /100. Rata-rata terukur belum menjadi nilai akhir apabila kurang dari empat CPMK.\n\n'
t+=table(['NIM','C1','C2','C3','C4','Rerata','Terukur','Akhir','Huruf'],[[r['nim']]+[fmt(x)for x in r['cpmk']]+[fmt(r['average']),str(r['count_cpmk'])+'/4',fmt(r['final100']),r['letter']]for r in students])
t+='\n## Identitas dan cakupan bukti\n\n'+table(['NIM','Nama','Cakupan CPMK4'],[[r['nim'],esc(r['nama']),esc(r['coverage4'])]for r in students])
write(APP/'e-rekap.qmd',t)

t='# Register bukti dan jejak revisi {#sec-audit}\n\n[Snapshot lengkap](../data/snapshot.json), [manifest/checksum](../data/manifest.json), dan [formula workbook](../data/formulas.json) menyediakan rincian mesin untuk rekonsiliasi. Status penilaian: berbantuan AI, untuk moderasi dan penetapan dosen.\n\n## Pemeriksaan ulang 28 mahasiswa\n\nPemeriksaan 11 Desember 2026 menghasilkan 16 CPMK2 numerik baru dan 12 tetap BT. Kolom lama adalah nilai sesi UTS1 sebelum pemeriksaan ulang; seluruh target sebelumnya BT.\n\n'
t+=table(['NIM','Nama','Lama /4','11 Des /4','Status 11 Des'],[[d['nim'],esc(d['nama']),'BT',fmt(avg(d['scores'])if all(numeric(x)for x in d['scores'])else'BT'),esc(d['status'])]for d in DEC])
t+='\n## Nilai akhir belum lengkap\n\n'+table(['NIM','Nama','Belum lengkap','Penyebab'],pending)
t+='\n## Register versi UTS dan TAIDA\n\nDaftar lengkap URL, hash dan lokasi sel ada pada snapshot JSON. Commit pada tabel disingkat menjadi 12 karakter; tautan bukti dan snapshot menyimpan versi lengkap. URL GitHub yang memuat commit menunjuk versi bukti; halaman web portfolio dapat berubah. Hash SHA256 merujuk teks yang diekstrak/dinilai, bukan selalu byte PDF asli. Nilai hash BT berarti belum tersedia, bukan kegagalan validasi hash.\n\n'
for r in students:
 t+=f"### {r['nim']} — {esc(r['nama'])}\n\n"+table(['Bukti','Sumber','Commit (12 karakter)'],[[s['sesi'],link(s['url']),f"`{m.group(1)[:12]}`"if(m:=re.search(r'/blob/([0-9a-f]{40})/',s['url']or''))else'BT']for s in r['uts']['sessions']]+[[a['jenis'],link(a['url']),f"`{m.group(1)[:12]}`"if(m:=re.search(r'/blob/([0-9a-f]{40})/',a['url']or''))else'BT']for a in r['uas']['details']])+'\n'
t+='## Inventaris artefak tematik dan learning path\n\nInventaris adalah register proyek, bukan bukti bahwa setiap anggota menyusun seluruh artefak.\n\n'+table(['ID','Jenis','Judul','Lokasi'],[[esc(a['id']),esc(a['type']),esc(a['title']),f"`{a['file']}`"]for a in PROJECT['artifacts']])
check_file=R/'assessment-uts/recheck-18225063-3b/summary.json'
if check_file.exists():
 check=read(check_file);shutil.copy2(check_file,DATA/'check-18225063-3b.json')
 t+='\n## Pemeriksaan khusus UTS-3b NIM 18225063\n\nPada 12 Desember 2026, sumber repo Eka Suci Ramadhani diperiksa kembali. Berkas `hasil_3b.qmd` identik dengan `hasil_3a.qmd` (blob Git sama), beridentitas Sesi3a dengan target Dimas/K3-04. Tabel berkas menyatakan Sesi3b belum dilaksanakan. Halaman terbit `gh-pages` juga berisi Sesi3a; versi `_Old` masih template dan salinan HTML pada `docs` adalah contoh Ali Baba. Tidak ditemukan demonstrasi kedua yang dapat diatribusikan. Nilai UTS3b tetap BT dan tidak ada perubahan angka pada snapshot 11 Desember. [Catatan pemeriksaan](../data/check-18225063-3b.json).\n'
if AD:
 ar=next(r for r in students if r['nim']==AD['nim'])
 public={k:v for k,v in AD.items()if k!='sessions'};public['sessions']=[{k:v for k,v in s.items()if k!='source_text'}for s in AD['sessions']]
 write(DATA/'adopsi-ai-18225059.json',json.dumps(public,ensure_ascii=False,indent=2))
 adoption='''## Adopsi usulan AI untuk Keisha — 12 Desember 2026 {#sec-adopsi-keisha}

Atas instruksi eksplisit dosen, enam skor usulan AI di setiap laporan UTS Keisha Nazla Ananta Putri (18225059) diadopsi sebagai nilai. Ini menggantikan keputusan UTS1 parsial serta BT sesi2a–3b karena tautan CSV kosong; bukan hasil penilaian ulang independen. Kelima berkas sudah ada pada versi repo yang diperiksa sebelumnya, sehingga kolom CSV kosong tidak membuktikan ketiadaan pekerjaan.

UTS1 tetap memiliki transkrip parsial dan dominan dialog pembanding. Keputusan dosen mengadopsi skor eksekusi3 menggantikan BT sebelumnya tanpa menghilangkan batas bukti itu. Sesi2a/2b dan3a/3b memiliki target berbeda dan tidak diduplikasi. Seluruhnya demonstrasi teks/simulasi; rencana teknis bukan implementasi nyata.

'''+table(['Sesi','D1','D2','D3','D4','D5','D6','Nilai /100'],[[s['sesi']]+[fmt(x)for x in s['scores']]+[fmt(sum(s['scores'])/24*100)]for s in AD['sessions']])+f"\nCPMK2 Keisha kini **{fmt(ar['cpmk'][1])}/4**; CPMK4 **{fmt(ar['cpmk'][3])}/4**; nilai akhir **{fmt(ar['final100'])}/100 ({ar['letter']})**. Makalah pra-UTS tetap BT karena tidak tersedia skor usulan; nilai administratif UTS belum dihitung. [Keputusan dan sumber skor](../data/adopsi-ai-18225059.json).\n"
 include('adopsi-keisha',adoption.replace('{#sec-adopsi-keisha}','{#sec-adopsi-keisha-bab}').replace('(../data/','(data/'))
 t+='\n'+adoption
if RD:
 ar=next(r for r in students if r['nim']==RD['nim'])
 public={k:v for k,v in RD.items()if k!='sessions'};public['sessions']=[{k:v for k,v in s.items()if k!='source_text'}for s in RD['sessions']]
 write(DATA/'adopsi-ai-18225047.json',json.dumps(public,ensure_ascii=False,indent=2))
 adoption='''## Adopsi usulan AI untuk Rijal — 12 Desember 2026 {#sec-adopsi-rijal}

Atas instruksi eksplisit dosen, enam skor usulan AI pada masing-masing laporan UTS Rijal Kholis Al-Ausath (18225047) diadopsi sebagai nilai. Dasarnya adalah tabel enam dimensi dalam laporan sesi, bukan angka rekap silang yang tidak konsisten. Sesi1 memakai 19/24 = 79,17/100 (bukan angka100 yang tercantum pada rekap sesi lain); sesi2a–3b masing-masing memakai 24/24 = 100/100.

Keputusan ini menggantikan skor UTS1 sebesar66,67 dan BT empat sesi yang kolom CSV-nya kosong. Catatan pemeranan Budi yang tidak sesuai profil pada sesi1, salah target pada indeks2b, keterbatasan refleksi, serta klaim teknis yang belum diuji tetap dipertahankan. Adopsi100 adalah keputusan dosen, bukan kesimpulan bahwa implementasi teknis telah terbukti. Makalah masih memiliki placeholder identitas; self-assessment85 pada indeks bukan skor AI dan tidak diadopsi.

'''+table(['Sesi','D1','D2','D3','D4','D5','D6','Nilai /100'],[[s['sesi']]+[fmt(x)for x in s['scores']]+[fmt(sum(s['scores'])/24*100)]for s in RD['sessions']])+f"\nCPMK2 Rijal kini **{fmt(ar['cpmk'][1])}/4**; CPMK4 **{fmt(ar['cpmk'][3])}/4**; nilai akhir **{fmt(ar['final100'])}/100 ({ar['letter']})**. Makalah dan nilai administratif UTS tetap BT. [Keputusan dan sumber skor](../data/adopsi-ai-18225047.json).\n"
 include('adopsi-rijal',adoption.replace('{#sec-adopsi-rijal}','{#sec-adopsi-rijal-bab}').replace('(../data/','(data/'))
 t+='\n'+adoption
if ID:
 ar=next(r for r in students if r['nim']==ID['nim'])
 public={k:v for k,v in ID.items()if k!='sessions'};public['sessions']=[{k:v for k,v in s.items()if k!='source_text'}for s in ID['sessions']]
 write(DATA/'adopsi-ai-18225021.json',json.dumps(public,ensure_ascii=False,indent=2))
 adoption='''## Adopsi penilaian ulang UTS Ihsan — 12 Desember 2026 {#sec-adopsi-ihsan}

Atas instruksi dosen, penilaian ulang independen AI untuk Ihsan Fadhlih Akbar (18225021) diadopsi sebagai nilai. Skor ini bukan salinan penilaian diri mahasiswa yang memberi 100 pada seluruh sesi. UTS1 tetap 23/24; empat sesi profesional yang sebelumnya BT karena kolom tautan CSV kosong kini dinilai dari laporan pada commit 739657a28229b86cfe9b7bb7c7705d0f2d18b555.

UTS1 memperoleh 3 pada tujuan/konteks karena pengelolaan tujuan bertentangan belum sekuat deskriptor 4. UTS3b memperoleh 3 pada persepsi/validasi karena pemeriksaan kebutuhan jelas, tetapi koreksi dugaan awal yang benar-benar keliru belum cukup kuat. Dimensi lainnya memenuhi deskriptor 4 berdasarkan klarifikasi, adaptasi terhadap hambatan baru, kepedulian, dan refleksi transfer beserta batasnya. Alasan dan penunjuk giliran per dimensi tercatat pada lampiran UTS dan register keputusan.

'''+table(['Sesi','D1','D2','D3','D4','D5','D6','Nilai /100'],[[s['sesi']]+[fmt(x)for x in s['scores']]+[fmt(sum(s['scores'])/24*100)]for s in ID['sessions']])+f"\nCPMK2 **{fmt(ar['cpmk'][1])}/4**; CPMK4 dari UTS **{fmt(ar['uts']['score4'])}/4**; CPMK4 semester setelah digabung 50% UTS dan 50% UAS **{fmt(ar['cpmk'][3])}/4**. Nilai akhir **{fmt(ar['final100'])}/100 ({ar['letter']})**. Makalah serta nilai administratif UTS tetap BT. Bukti berupa simulasi tertulis, bukan pelaksanaan nyata. [Keputusan dan sumber skor](../data/adopsi-ai-18225021.json).\n"
 include('adopsi-ihsan',adoption.replace('{#sec-adopsi-ihsan}','{#sec-adopsi-ihsan-bab}').replace('(../data/','(data/'))
 t+='\n'+adoption
if OD:
 ar=next(r for r in students if r['nim']==OD['nim'])
 public={k:v for k,v in OD.items()if k!='sessions'};public['sessions']=[{k:v for k,v in s.items()if k!='source_text'}for s in OD['sessions']]
 write(DATA/'adopsi-ai-18225061.json',json.dumps(public,ensure_ascii=False,indent=2))
 adoption=f'''## Adopsi penilaian ulang UTS Olsen — {OD['date']} {{#sec-adopsi-olsen}}

Atas instruksi dosen, penilaian ulang independen UTS Olsen Danilson Sitohang (18225061) diadopsi. Keputusan terbaru 16 Desember menggantikan skor 12 Desember. Ujaran mahasiswa tetap sama setelah normalisasi format. Refleksi bagian D kini mengoreksi premis dialog diri, janji dukungan, klaim teknis mutlak, dan batas penerapan pada konteks berbeda. Skor dimensi refleksi naik menjadi 4 pada setiap sesi; dimensi 1–5 dipertahankan.

Kelemahan pelaksanaan masih dicatat: penggantian uji API dengan mock belum membuktikan fungsi asli, persetujuan Rian hanya dinyatakan sepihak, jaminan fail-safe 100% belum berbukti, dan angka kinerja pada penawaran Dimas belum memiliki sumber pengujian. Koreksi tertulis tidak dianggap percakapan ulang. Tabel berikut memakai keputusan terbaru; bukan angka penilaian mandiri mahasiswa.

'''+table(['Sesi','D1','D2','D3','D4','D5','D6','Nilai /100'],[[s['sesi']]+[fmt(x)for x in s['scores']]+[fmt(sum(s['scores'])/24*100)]for s in OD['sessions']])+f"\nCPMK2 **{fmt(ar['cpmk'][1]*25)}/100**; CPMK4 dari UTS **{fmt(ar['uts']['score4']*25)}/100**. CPMK4 semester = 50% UTS + 50% UAS = **{fmt(ar['cpmk'][3]*25)}/100**. Dengan CPMK1 dan CPMK3 masing-masing 100, nilai akhir **{fmt(ar['final100'])}/100 ({ar['letter']})**. Makalah serta nilai administratif UTS tetap BT. Bukti berupa simulasi tertulis. [Keputusan dan alasan per dimensi](../data/adopsi-ai-18225061.json).\n"
 include('adopsi-olsen',adoption.replace('{#sec-adopsi-olsen}','{#sec-adopsi-olsen-bab}').replace('(../data/','(data/'))
 t+='\n'+adoption
t+='\n## Pemeriksaan ulang UTS-1 Tio — 12 Desember 2026\n\n'+('Tautan main yang diberikan dosen untuk NIM 18225057 diperiksa ulang. Blob `8f121bbce503` masih sama dengan pemeriksaan sebelumnya. Berkas berakhir di tengah baris Action pada tabel TAIDA; transkrip dialog diri, respons, revisi pesan, uji ulang dan refleksi yang dirujuk U001–U004 belum ditampilkan. Skor parsial **3, 2, 2, BT, BT, 2** dipertahankan. **CPMK2 dan nilai akhir tetap BT, bukan nol.** Ini adalah hasil pemeriksaan kelengkapan bukti, bukan pemberian skor nol. [Berkas yang diperiksa](https://github.com/YooFromLV/kipp-students/blob/main/portfolio/UTS/hasil_1_18225057.qmd).\n')
if UASMAP:
 update_text='## Pembaruan UAS — 13 Desember 2026\n\nNilai UAS Orkhan, Faiq dan Aquilla diperbarui atas instruksi dosen. Tugas mingguan dan UTS memakai nilai yang tercatat; usulan pemeriksaan ulang UTS tujuh mahasiswa belum diadopsi. Khusus Orkhan, CPMK4 dari UTS masih BT sehingga CPMK4 semester saat ini hanya bersumber dari UAS.\n\n'
 if SEVEN:update_text='## Riwayat pembaruan UAS — 13–14 Desember 2026\n\nTabel berikut memakai nilai semester terkini setelah pembaruan mingguan dan penilaian ulang UTS. Pemeriksaan UAS 14 Desember mencakup Tirta (18225095) dengan rancangan promosi artikel colorism serta Erin (18225003) dengan karya C-R01 terbaru, menggantikan bukti paper/slide sebelumnya. Pembaruan sebelumnya mencakup Orkhan, Faiq, Jevon, Fayza dan Aquilla (18225017; koreksi NIM dikonfirmasi dosen). UAS menilai aspek tertulis; performa lisan/nonverbal tidak disimpulkan dari paper/slide. Nilai pada tabel merupakan hasil terkini, bukan snapshot historis setiap keputusan.\n\n'
 current={r['nim']:r for r in records}
 update_text+=table(['NIM','Paper /100','Slide /100','Proyek /100','UAS /100','CPMK4 /100','Akhir /100','Huruf'],[[a['nim'],fmt(a['artifacts'][0]['score4']*25),fmt(a['artifacts'][1]['score4']*25),fmt(a['project_score4']*25),fmt(a['uas4']*25),fmt(current[a['nim']]['cpmk'][3]*25),fmt(current[a['nim']]['final100']),current[a['nim']]['letter']] for a in UASMAP.values()])
 for a in UASMAP.values():
  update_text+='\n### '+a['nim']+' — '+a['nama']+'\n\n'+a['project_note']+'\n\n'
  for ar in a['artifacts']:update_text+='**'+ar['jenis']+'**: skor Target–Attention–Interest–Desire–Action '+', '.join(str(x) for x in ar['scores'])+'. '+ ' '.join(ar['reasons'])+' '+link(ar['url'],'Bukti versi yang diperiksa')+'.\n\n'
  if a.get('project_evidence'):update_text+='**Bukti kontribusi proyek:** '+ '; '.join(link(u,'Bukti '+str(i+1))for i,u in enumerate(a['project_evidence']))+'.\n\n'
 include('pembaruan-uas-20261213',update_text)
 t+='\n'+update_text
if SEVEN:
 seven_text='## Riwayat adopsi UTS tujuh mahasiswa — mulai 13 Desember 2026\n\nAdopsi awal 13 Desember memuat 34 sesi numerik dan satu sesi BT, yaitu UTS2a Aqila yang saat itu dinyatakan sebagai rekonstruksi ilustratif. Tabel berikut memakai keputusan sesi terbaru yang telah diadopsi, nilai mingguan terbaru dan UAS terkini. Makalah dan nilai administratif UTS tetap BT.\n\n'
 seven_display=[ADMAP[n]for n in SEVEN]
 seven_text+='Pemeriksaan Erin pada 14 Desember menggantikan UTS1 lama. Pada 15 Desember, UTS1, UTS2a dan UTS3b Aqila diperbarui atas keputusan dosen; UTS2a versi terbaru dinyatakan sebagai transkrip aktual dan kini dinilai numerik. Rekaman asal tidak diverifikasi independen. Saat ini '+str(sum(numeric(s['score4'])for a in seven_display for s in a['sessions']))+' dari '+str(sum(len(a['sessions'])for a in seven_display))+' sesi dalam kelompok ini numerik.\n\n'
 seven_text+=table(['NIM','UTS1 /100','UTS2a','UTS2b','UTS3a','UTS3b'],[[a['nim']]+[fmt(s['score4']*25)if numeric(s['score4'])else'BT'for s in a['sessions']]for a in seven_display])
 seven_current={r['nim']:r for r in records}
 seven_text+='\n'+table(['NIM','CPMK2 /100','CPMK4 UTS /100','CPMK4 semester /100','Akhir /100','Huruf'],[[a['nim'],fmt(a['cpmk2_4']*25),fmt(a['cpmk4_uts_4']*25),fmt(seven_current[a['nim']]['cpmk'][3]*25),fmt(seven_current[a['nim']]['final100']),seven_current[a['nim']]['letter']]for a in seven_display])
 for a in seven_display:
  seven_text+='\n### '+a['nim']+' — '+a['nama']+'\n\n'
  for s in a['sessions']:seven_text+='**'+s['sesi']+'**: '+s['reason']+' '+link(s['url'],'Bukti versi yang diperiksa')+'.\n\n'
 seven_text+='\nKhusus Tio, UTS1 versi lengkap menggantikan keputusan historis 12 Desember yang masih BT. Khusus Aquilla, lampiran praktik tertulis turut dipertimbangkan tanpa mengklaim bahwa rekaman audio telah diperiksa. Seluruhnya merupakan penilaian bukti tertulis/simulasi; hasil teknis atau performa lisan nyata tidak otomatis terbukti.\n'
 include('adopsi-tujuh-20261213',seven_text)
 t+='\n'+seven_text
if (WEEKLY_AUDIT/'verification.json').exists():
 wa=read(WEEKLY_AUDIT/'verification.json');wi=read(WEEKLY_AUDIT/'input.json')
 local_weekly=[read(p) for p in LOCAL_WEEKLY_PATHS]
 assert wi['source_sha256']==sha(WEEKLY_SOURCE) or any(x.get('weekly_markdown_sha256')==sha(WEEKLY_SOURCE) for x in local_weekly)
 weekly_text='## Pembaruan nilai mingguan terbaru\n\n'+wi['source_updated']+'\n\nSumber nilai yang telah diadopsi: `'+str(WEEKLY_SOURCE.relative_to(B))+'`. Sebanyak '+str(wa['changed_scores'])+' skor pada '+str(wa['students_changed'])+' peserta direvisi. Tidak ada BT yang diganti nol. CPMK1 memakai A02, A03, dan A04. CPMK3 memakai A04, A05, A06, A07, A09, A10, A11, A12, dan A13. Rata-rata hanya menggunakan skor numerik. Tabel berikut mengisolasi dampak pembaruan mingguan dengan UTS/UAS yang telah diadopsi tetap; hasil akhir terkini seluruh mahasiswa ada pada lampiran rekap. Penurunan skor sumber diterapkan sebagaimana kenaikan; nilai tidak ditahan pada angka lama.\n\n'
 weekly_text+=table(['NIM','Nama','Akhir sebelumnya','Akhir terkini','Huruf terkini'],[[x['nim'],esc(x['name']),fmt(x['before']),fmt(x['after']),x['grade']]for x in wa['final_changes']])
 include('ringkasan-mingguan',wi['source_updated']+' Sebanyak **'+str(wa['changed_scores'])+' skor pada '+str(wa['students_changed'])+' mahasiswa** diperbarui. CPMK1, CPMK3 dan nilai akhir dihitung ulang, sedangkan UTS/UAS yang sudah diadopsi tetap. Skor baru yang menggantikan BT dapat menurunkan rata-rata; BT tidak dihitung nol. Rincian perubahan tersedia pada lampiran audit.')
 include('pembaruan-mingguan-20261213-1936',weekly_text);t+='\n'+weekly_text
 matching_weekly=[x for x in local_weekly if x.get('weekly_markdown_sha256')==sha(WEEKLY_SOURCE)]
 if matching_weekly:
  latest=max(matching_weekly,key=lambda x:x['approved_at'])
  note='Sinkronisasi mingguan layanan lokal '+latest['approved_at'][:16].replace('T',' ')+' UTC, disetujui '+latest['assessor']+'. Skor pada lampiran tugas dan workbook merupakan hasil sinkronisasi terbaru; uraian perubahan sebelumnya pada register adalah riwayat. CPMK1/CPMK3 dihitung dari skor numerik sesuai pemetaan; BT bukan nol.'
  include('ringkasan-mingguan',note);t+='\n## Sinkronisasi mingguan layanan lokal\n\n'+note+'\n'
if TIRTA_UTS_PATH.exists():
 a=ADMAP['18225095'];cur=next(r for r in records if r['nim']=='18225095')
 t+='\n## Adopsi UTS/UAS Tirta — 14 Desember 2026\n\nKelima laporan UTS terbaru beridentitas Tirta menggantikan template/contoh lama. Skor AI dalam laporan tidak disalin. '+('Koreksi berikutnya menerima refleksi tertulis bagian D: tidak disyaratkan giliran dialog refleksi tersendiri. D6 UTS3b berubah dari BT ke 3, nilai sesi 17/24 (70,83/100); CPMK4-UTS kini memakai empat sesi profesional lengkap.'if TIRTA_CORRECTION else'UTS3b masih BT; CPMK4-UTS memakai tiga sesi profesional lengkap.')+' Makalah dan nilai administratif UTS tetap BT.\n\n'
 t+=table(['Sesi','D1','D2','D3','D4','D5','D6','Nilai /100'],[[s['sesi']]+[fmt(x)for x in s['scores']]+[fmt(s['score4']*25)if numeric(s['score4'])else'BT']for s in a['sessions']])
 if TIRTA_OVERRIDE:t+='\n**Penetapan dosen setelah koreksi refleksi:** nilai UTS3b diralat menjadi **90/100**, menggantikan penetapan sebelumnya 80/100, dan inilah nilai sesi yang digunakan dalam agregasi. Enam skor dimensi tetap **3,3,3,2,3,3 = 17/24 (70,83/100)** sebagai jejak asesmen. Nilai 90 bukan hasil penjumlahan ulang dimensi. `Sheet-3!M272` menyimpan nilai keputusan 90; `L272=M272/25` menghasilkan 3,60/4. CPMK4-UTS menjadi **89,17/100**, CPMK4 semester **81,46/100**, dan nilai akhir **82,17/100 (AB)**. Makalah dan nilai administratif UTS tetap BT.\n\n'
 for s in a['sessions']:t+='\n**'+s['sesi']+'**: '+s['reason']+' '+link(s['url'],'Bukti')+'.\n\n'
 t+='CPMK2 **'+fmt(cur['cpmk'][1]*25)+'/100**; CPMK4 semester **'+fmt(cur['cpmk'][3]*25)+'/100**; nilai akhir **'+fmt(cur['final100'])+'/100 ('+cur['letter']+')**. Catatan atribusi artikel UAS dan alasan TAIDA tersedia pada lampiran UAS. Nilai rancangan promosi tidak mengesahkan kepengarangan artikel sumber.\n'
if PELANGI:
 cur=next(r for r in records if r['nim']==PELANGI['nim'])
 t+='\n## Adopsi UTS-1 Pelangi — 14 Desember 2026\n\nLaporan terbaru menggantikan bukti parsial. Dialog diri U003, revisi kebutuhan pembanding U005, uji ulang U006 dan refleksi U007 mendukung enam dimensi numerik. Penilaian independen menggunakan **4,3,3,3,3,3 = 19/24 = 79,17/100**, bukan menyalin rekomendasi AI 100 dalam dokumen.\n\n'
 t+='\n\n'.join(PELANGI['reasons'])+'\n\n'+link(PELANGI['url'],'Bukti versi yang dinilai')+'. '+PELANGI['limitations']+'\n\n'
 t+='CPMK2 **'+fmt(cur['cpmk'][1]*25)+'/100** dan nilai akhir **'+fmt(cur['final100'])+'/100 ('+cur['letter']+')**. CPMK4 semester **'+fmt(cur['cpmk'][3]*25)+'/100** tetap berasal dari UAS; CPMK4 UTS dan nilai administratif UTS tetap BT.\n'
if '18225107' in ADMAP and '18225107' in UASMAP:
 a=ADMAP['18225107'];cur=next(r for r in records if r['nim']==a['nim'])
 kafka_text='## Adopsi UTS dan UAS Kafka — 14 Desember 2026\n\nAtas instruksi dosen, penilaian ulang independen Muhammad Kafka Ghaisan Yusuf (18225107) diadopsi. Bukti memakai commit `8eaf25999d480a464d10c3e11a03a36280ec9028` pada repo Mkafkaa/repo. Retest dan refleksi terbaru menggantikan dasar penilaian sebelumnya; skor AI 100 dalam laporan mahasiswa tidak disalin otomatis.\n\n'
 kafka_text+=table(['Sesi','D1','D2','D3','D4','D5','D6','Nilai /100'],[[s['sesi']]+[fmt(x)for x in s['scores']]+[fmt(s['score4']*25)]for s in a['sessions']])
 for s in a['sessions']:kafka_text+='\n**'+s['sesi']+'**: '+s['reason']+' '+link(s['url'],'Bukti versi yang dinilai')+'.\n\n'
 kafka_text+='Paper dan slide masing-masing **100/100** untuk fungsi TAIDA tertulis. Proyek tertulis memakai **4,4,4,3,3** dengan bobot 18,75%/25%/25%/18,75%/12,5%, menghasilkan **92,1875/100**. UAS = 50% TAIDA + 50% proyek = **96,09375/100**. Rincian alasan dan sumber tersedia pada lampiran UAS dan riwayat pembaruan UAS. Validasi rinci pembaca, identitas model retest dan pelaksanaan tanya jawab showcase belum lengkap. Tidak diberikan skor tambahan penulisan learning path individual tanpa atribusi.\n\n'
 kafka_text+='CPMK2 **'+fmt(cur['cpmk'][1]*25)+'/100**, CPMK4 UTS **'+fmt(cur['uts']['score4']*25)+'/100**, CPMK4 semester **'+fmt(cur['cpmk'][3]*25)+'/100**, dan nilai akhir **'+fmt(cur['final100'])+'/100 ('+cur['letter']+')**. CPMK1 dan CPMK3 tetap mengikuti skor mingguan. Makalah dan nilai administratif UTS tetap BT. Bukti berupa simulasi teks dan artefak tertulis; performa lisan/nonverbal dan pelaksanaan di luar simulasi tidak disimpulkan.\n'
 include('adopsi-kafka-20261214',kafka_text)
 t+='\n'+kafka_text
latest_uts=[ADMAP[n]for n in ['18225055','18225077']if n in ADMAP and ADMAP[n]['date']=='2026-12-15']
if latest_uts:
 latest_text='## Adopsi UTS Dimas dan Aqila — 15 Desember 2026\n\n**Riwayat keputusan 15 Desember.** Penilaian ulang independen pada bukti versi tersebut diadopsi dosen. Nilai administratif saat itu masih BT karena makalah belum ditetapkan; pada 17 Desember makalah ditetapkan 100. Tabel semester berikut membaca snapshot terbaru, sedangkan penjelasan perubahan bertanggal mempertahankan konteks riwayatnya.\n\n'
 current={r['nim']:r for r in records}
 latest_text+=table(['NIM','UTS1','UTS2a','UTS2b','UTS3a','UTS3b'],[[a['nim']]+[fmt(s['score4']*25)for s in a['sessions']]for a in latest_uts])
 latest_text+='\n'+table(['NIM','CPMK2 /100','CPMK4 UTS /100','CPMK4 semester /100','Akhir /100','Huruf'],[[a['nim'],fmt(current[a['nim']]['cpmk'][1]*25),fmt(current[a['nim']]['uts']['score4']*25),fmt(current[a['nim']]['cpmk'][3]*25),fmt(current[a['nim']]['final100']),current[a['nim']]['letter']]for a in latest_uts])
 latest_text+='\n**Dimas:** sesudah adopsi UTS, nilai akhir sempat **91,17 (A)**. Pembaruan mingguan memasukkan A04=3 dan nilai lain yang sebelumnya BT, sehingga CPMK1 dan CPMK3 turun dari 100 menjadi **91,67/100**. Nilai akhir terkini menjadi **87,01 (AB)**; skor UTS dan UAS tetap. Penurunan ini berasal dari penambahan bukti bernilai di bawah rata-rata lama, bukan pengisian BT dengan nol.\n\n'
 latest_text+='**Aqila:** UTS2a lama berstatus BT karena deklarasi rekonstruksi ilustratif. Versi baru menyatakan dialog sebagai transkrip aktual dan memuat giliran kontribusi mahasiswa; dosen mengadopsi skor **20/24 = 83,33/100** berdasarkan pemeriksaan tertulis. Rekaman suara/chat asal tidak diverifikasi independen. Cakupan CPMK4 UTS kini **4/4 sesi**, CPMK2 **95,83**, CPMK4 semester **90,26**, dan nilai akhir **96,52 (A)**. UTS2b identik dengan versi yang sudah diadopsi sehingga tetap **91,67**.\n\n'
 for a in latest_uts:
  latest_text+='### '+a['nim']+' — '+a['nama']+'\n\n'
  for s in a['sessions']:latest_text+='**'+s['sesi']+'**: '+s['reason']+' '+link(s['url'],'Bukti versi yang dinilai')+'.\n\n'
 latest_text+='Bukti berupa transkrip tertulis/simulasi. Rencana pelaksanaan, respons tokoh AI dan hasil yang dilaporkan tidak otomatis membuktikan dampak nyata atau kemampuan lisan/nonverbal.\n'
 include('adopsi-uts-20261215',latest_text)
 t+='\n'+latest_text
latest_16=[a for a in ADMAP.values() if a['date']=='2026-12-16']
if latest_16:
 current={r['nim']:r for r in records}
 text16='## Adopsi UTS — 16 Desember 2026\n\n**Riwayat keputusan 16 Desember.** Dosen mengadopsi penilaian ulang UTS Mouristio (18225119), Sabrina (18225073), dan Olsen (18225061). Tabel sesi dan uraian perubahannya merekam keputusan saat itu; tabel semester membaca snapshot terbaru. UTS3a Mouristio yang saat itu BT sudah digantikan oleh adopsi 17 Desember di bagian berikut. Nilai administratif saat itu menunggu makalah; makalah kemudian ditetapkan 100 pada 17 Desember.\n\n'
 text16+=table(['NIM','UTS1','UTS2a','UTS2b','UTS3a','UTS3b'],[[a['nim']]+[fmt(s['score4']*25) if numeric(s['score4']) else 'BT' for s in a['sessions']]for a in latest_16])
 text16+='\n'+table(['NIM','CPMK2 /100','CPMK4 UTS /100','CPMK4 semester /100','Akhir /100','Huruf'],[[a['nim'],fmt(current[a['nim']]['cpmk'][1]*25),fmt(current[a['nim']]['uts']['score4']*25),fmt(current[a['nim']]['cpmk'][3]*25),fmt(current[a['nim']]['final100']),current[a['nim']]['letter']]for a in latest_16])
 text16+='\n**Olsen:** ujaran mahasiswa pada kelima transkrip tetap sama sesudah normalisasi format. Audit kritis dan refleksi bagian D kini mengoreksi klaim berlebihan, membandingkan penerapan pada situasi berbeda, dan menjelaskan batasnya. Dimensi refleksi menjadi 4 pada setiap sesi; dimensi pelaksanaan 1–5 dipertahankan. Koreksi pasca-sesi tidak dianggap telah disampaikan ulang kepada lawan bicara. Nilai akhir naik dari 87,23 menjadi 89,31 (AB).\n\n**Mouristio:** UTS1, UTS2a dan UTS2b terbaru memperlihatkan bukti yang lebih lengkap. UTS3a tetap BT pada dimensi evaluasi/adaptasi karena retest hanya ringkasan; cakupan CPMK4 UTS 3/4 sesi. Nilai akhir kini 82,85 (AB).\n\n**Sabrina:** lima laporan UTS direvisi; draf yang belum diujicobakan dibedakan dari dialog aktual. Nilai akhir menjadi 87,98 (AB). CPMK4 semester kini menggabungkan UTS dan UAS, sebelumnya hanya UAS karena UTS profesional BT.\n\n'
 for a in latest_16:
  text16+='### '+a['nim']+' — '+a['nama']+'\n\n'
  for s in a['sessions']:text16+='**'+s['sesi']+'**: '+s['reason']+' '+link(s['url'],'Bukti versi yang dinilai')+'.\n\n'
 text16+='Bukti simulasi tertulis tidak membuktikan pelaksanaan teknis di luar sesi atau kemampuan lisan/nonverbal. Nilai UAS dan tugas mingguan dipertahankan.\n'
 include('adopsi-uts-20261216',text16)
 t+='\n'+text16
if BT_DECISIONS:
 current={r['nim']:r for r in records};adopted_units=[u for d in BT_DECISIONS for u in d['units']]
 bt_text='## Adopsi hasil pemeriksaan BT — 17 Desember 2026\n\nDosen mengadopsi hasil pemeriksaan sumber: **28 sesi UTS pada 8 mahasiswa menjadi numerik**. Dua sesi Rulyansyah (2b dan 3b) memperoleh skor parsial dan tetap BT karena eksekusi/adaptasi belum cukup dibuktikan. Bukti yang ditemukan mencakup revisi dan berkas lama yang belum tertaut. Nilai rendah yang sah tetap dihitung; BT tidak diganti nol. Tabel berikut membaca snapshot terkini, termasuk keputusan lanjutan yang dijelaskan sesudahnya.\n\n'
 uts_nims=sorted({u['nim'] for u in adopted_units if u['exam']=='UTS'})
 bt_text+=table(['NIM','Nama','UTS1','UTS2a','UTS2b','UTS3a','UTS3b'],[[n,esc(current[n]['nama'])]+[fmt(s['nilai100']) for s in current[n]['uts']['sessions']] for n in uts_nims])
 bt_text+='\n'+table(['NIM','CPMK2 /100','CPMK4 semester /100','Nilai akhir /100','Huruf'],[[n,fmt(current[n]['cpmk'][1]*25) if numeric(current[n]['cpmk'][1]) else 'BT',fmt(current[n]['cpmk'][3]*25),fmt(current[n]['final100']),current[n]['letter']] for n in uts_nims])
 farrel_note='Pada saat adopsi BT tanggal 17 Desember, Farrel masih BT pada nilai akhir karena UTS1/CPMK2 belum terukur.'
 if recent_unit('18225121','UTS','1'):
  fr=next(r for r in records if r['nim']=='18225121')
  farrel_note+=' Transkrip dialog diri baru kemudian diadopsi 18 Desember: UTS1/CPMK2 menjadi '+fmt(fr['uts']['sessions'][0]['nilai100'])+' dan nilai akhir terkini '+fmt(fr['final100'])+' ('+fr['letter']+').'
 bt_text+='\nRulyansyah kini memiliki nilai akhir karena UTS1/CPMK2 terukur meskipun dua sesi profesional masih BT. '+farrel_note+' Pada saat adopsi BT, penambahan nilai UTS Virdhi yang lebih rendah daripada UAS menurunkan rata-rata semester menjadi 59,67 (C); ini bukan pengisian BT dengan nol. Rekap mingguan pukul 17.20 WIB kemudian menaikkan nilai akhirnya menjadi 74,26 (B), tanpa perubahan skor UTS/UAS. Rincian dimensi, URL versi bukti dan alasan ada pada lampiran UTS.\n'
 include('adopsi-bt-20261217',bt_text);t+='\n'+bt_text
 uas_text='## Adopsi UAS dari pemeriksaan BT — 17 Desember 2026\n\nLima artefak TAIDA dan satu proyek tertulis yang sebelumnya BT kini dapat dinilai. Skor paper/slide tidak digunakan sebagai pengganti performa lisan.\n\n'
 uas_text+=table(['NIM','Nama','Unit','Skor kriteria /4','Nilai /100'],[[u['nim'],esc(u['name']),u['unit'],', '.join(map(str,u['proposed_scores'])),fmt(u['proposed_percent'])] for u in adopted_units if u['exam']=='UAS'])
 uas_text+='\n**Azka:** dialog/adaptasi proyek menjadi 2 karena respons review tersedia tetapi baru menerima masukan dan merencanakan evaluasi, belum menunjukkan revisi selesai. Empat kriteria lain dipertahankan. **Rulyansyah:** manfaat yang dipaparkan ditelusuri ke uji C-R01 UR4 dan PR74; keterbatasan uji tetap dicatat. **Sarah dan Farrel:** manfaat rancangan sendiri yang belum diuji langsung tidak dianggap sudah terbukti hanya karena ada hasil studi pendukung.\n'
 include('pembaruan-uas-bt-20261217',uas_text);t+='\n'+uas_text
if WINDA_DECISION:
 r=next(r for r in records if r['nim']==WINDA_DECISION['nim'])
 wt='## Penetapan dua kriteria UTS1 Winda — 17 Desember 2026\n\nDosen menilai tujuan/konteks dan persepsi/validasi layak mendapat skor 4. Empat kriteria lain tetap. Vektor skor berubah dari **3, 3, 4, 3, 3, 3** menjadi **4, 4, 4, 3, 3, 3**. Ini keputusan penilai terhadap kriteria, bukan klaim penemuan bukti baru atau perubahan rumus.\n\n'
 wt+=table(['NIM','Nama','Jumlah /24','UTS1 /100','CPMK2 /100','Nilai akhir /100','Huruf'],[[r['nim'],esc(r['nama']),r['uts']['sessions'][0]['sum24'],fmt(r['uts']['sessions'][0]['nilai100']),fmt(r['cpmk'][1]*25),fmt(r['final100']),r['letter']]])
 wt+='\nNilai akhir pada saat penetapan historis ini adalah **92,0052083333** (A). Tabel di atas memakai nilai semester terkini, termasuk adopsi refleksi UTS3a/3b pada 18 Desember; dua skor UTS1 yang ditetapkan dosen tetap 4. Makalah UTS 100 dan penetapan UTS3b Tirta 90 dipertahankan. '+link(WINDA_DECISION['url'],'Versi UTS1 yang dinilai')+'.\n'
 include('penetapan-winda-uts1',wt);t+='\n'+wt
if RECENT_DECISIONS:
 current={r['nim']:r for r in students}
 updated_nims=sorted({k[0] for k in RECENT})
 rt='## Keputusan lanjutan 17–18 Desember 2026\n\nKeputusan berikut telah diadopsi dosen. Sumber mingguan terkini: '+esc(read(WEEKLY_AUDIT/'input.json')['source_updated'])+' Hasil verifikasi seluruh 63 repo sebelumnya menerapkan 40 unit UTS/UAS pada 13 mahasiswa. Adopsi berikutnya memperbarui paper/slide Aquilla (18225017) dan Jevon (18225051); UTS1 Jevon tetap 62,50 dengan sumber dan alasan terbaru. Dosen kemudian mengadopsi UTS1 Farrel (18225121): skor 4,4,4,3,4,3, nilai UTS1/CPMK2 sebesar 91,67 dan UTS administratif 79,00. Empat sesi profesional, UAS serta mingguan Farrel dipertahankan. Tabel di bawah memakai nilai semester terkini setelah penggabungan seluruh adopsi dan pembaruan mingguan. Sebelumnya UTS1 Virdhi diadopsi menjadi 4,4,4,3,4,4; empat sesi profesional serta UAS Virdhi tetap. Penilaian memakai ujaran mahasiswa dalam simulasi tertulis; solusi dari AI dibedakan dari demonstrasi mahasiswa. BT tetap bukan nol.\n\n'
 rt+=table(['NIM','Nama','UTS /100','UAS /100','CPMK2 /100','CPMK4 /100','Akhir /100','Huruf'],[[n,esc(current[n]['nama']),fmt(current[n]['uts']['admin100']),fmt(current[n]['uas']['nilai100']),fmt(current[n]['cpmk'][1]*25),fmt(current[n]['cpmk'][3]*25),fmt(current[n]['final100']),current[n]['letter']] for n in updated_nims])
 for (nim,exam,unit),u in RECENT.items():
  rt+='\n**'+nim+' — '+exam+' '+unit+'**: '+', '.join(map(str,u['scores']))+'. '+esc(u['reason'])+' '+link(u['source_url'],'Bukti versi yang dinilai')+'.\n'
  if u.get('reasons'):
   for j,reason in enumerate(u['reasons'],1):rt+='\nP'+str(j)+': '+esc(reason)+'\n'
 rt+='\nNilai semester pada tabel telah dihitung ulang setelah pembaruan mingguan. Review learning path dibedakan dari penulisan learning path; revisi dokumen dan pujian AI tidak otomatis membuktikan keberhasilan penerapan. Konteks yang tidak tercakup dan performa lisan/nonverbal tidak diklaim telah terukur.\n'
 include('keputusan-lanjutan-20261217',rt);t+='\n'+rt
write(APP/'f-audit.qmd',t)

include('manifest',table(['Sumber','Awal SHA256 (16 karakter)'],[[esc(x['path']).replace('/','/ '),f"`{x['sha256'][:16]}`"]for x in manifest['source_files']]))
rubric_text='\n'.join(canonical.read_text(encoding='utf-8').splitlines()[1:])
for relative in re.findall(r'\((assessment-local-llm/[^)]+\.md)\)',rubric_text):
 destination=B/'bahan'/relative;destination.parent.mkdir(parents=True,exist_ok=True);shutil.copy2(R/relative,destination)
 rubric_text=rubric_text.replace('('+relative+')','(../bahan/'+relative+')')
include('rubrik-lengkap',rubric_text)
# Small static SVG chart; widths are derived solely from the reconciled snapshot.
colors={'BT':'#a66d19'};bars=[]
for i,l in enumerate(['A','AB','B','BC','C','D','E','BT']):
 y=50+i*34;n=counts[l];bars.append(f'<text x="25" y="{y+17}" font-size="15">{l}</text><rect x="75" y="{y}" width="{n*12}" height="23" fill="{colors.get(l,"#336b87")}"/><text x="{85+n*12}" y="{y+17}" font-size="15">{n}</text>')
write(ASSETS/'distribusi-nilai.svg','<svg xmlns="http://www.w3.org/2000/svg" width="620" height="350" viewBox="0 0 620 350"><rect width="620" height="350" fill="white"/><g font-family="Arial,sans-serif" fill="#233b50"><text x="25" y="25" font-size="18">Distribusi nilai akhir — 63 mahasiswa</text>'+''.join(bars)+'</g></svg>')
# Supply a raster equivalent for both Quarto formats without an SVG converter.
from reportlab.pdfgen import canvas
chart=canvas.Canvas(str(ASSETS/'distribusi-nilai.pdf'),pagesize=(620,350),invariant=1)
chart.setFillColorRGB(1,1,1);chart.rect(0,0,620,350,fill=1,stroke=0)
chart.setFillColorRGB(.14,.23,.31);chart.setFont('Helvetica',18);chart.drawString(25,325,'Distribusi nilai akhir - 63 mahasiswa')
for i,l in enumerate(['A','AB','B','BC','C','D','E','BT']):
 y=280-i*34;n=counts[l];chart.setFillColorRGB(.14,.23,.31);chart.setFont('Helvetica',15);chart.drawString(25,y+4,l)
 chart.setFillColorRGB(*((.65,.43,.10)if l=='BT'else(.20,.42,.53)));chart.rect(75,y,n*12,23,fill=1,stroke=0)
 chart.setFillColorRGB(.14,.23,.31);chart.drawString(85+n*12,y+4,str(n))
chart.save()
subprocess.run(['pdftoppm','-singlefile','-scale-to','1600','-png',str(ASSETS/'distribusi-nilai.pdf'),str(ASSETS/'distribusi-nilai')],check=True,capture_output=True)
print(json.dumps({'passed':True,'statistics':stats,'appendices':6,'source_workbooks_unchanged':True},ensure_ascii=False))
