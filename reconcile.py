from pathlib import Path
from collections import defaultdict, Counter
from datetime import datetime, date
import re
import openpyxl
from rapidfuzz.fuzz import ratio
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

ROOT=Path(__file__).resolve().parent

def norm(v): return re.sub(r'[^A-Z0-9]', '', str(v or '').upper())
def name(v):
 s=str(v or '').upper().replace('&',' AND ')
 s=re.sub(r'\b(PRIVATE|PVT|LIMITED|LTD|LLP|THE)\b',' ',s)
 return re.sub(r'[^A-Z0-9]','',s)
def dt(v):
 if isinstance(v,datetime): return v.date()
 if isinstance(v,date): return v
 if v:
  for fmt in ('%d/%m/%Y','%d-%m-%Y','%Y-%m-%d'):
   try:return datetime.strptime(str(v).strip(),fmt).date()
   except ValueError:pass
 return None
def val(v):
 try:return float(v or 0)
 except (ValueError,TypeError):return 0.0
def txt(v): return '' if v is None else str(v)

books=[]; periods=[]
for f in sorted((ROOT/'CREDIT').iterdir()):
 if f.suffix.lower() not in ('.xls','.xlsx'):continue
 w=openpyxl.load_workbook(open(f,'rb'),data_only=True,read_only=True); s=w.active
 cat,loc=f.stem.split('-',1); cat={'CG':'Capital goods','INPUT':'Inputs','SERVICES':'Services'}[cat]
 periods.append((f.name,s['A9'].value))
 for rowno,r in enumerate(s.iter_rows(min_row=14,values_only=True),14):
  if not isinstance(r[0],(datetime,date)):continue
  books.append(dict(file=f.name,row=rowno,category=cat,location=loc,posting=dt(r[0]),supplier=txt(r[1]),voucher_type=txt(r[2]),voucher=txt(r[3]),invoice=txt(r[4]),date=dt(r[5]),taxable=val(r[6]),igst=val(r[7]),cgst=val(r[8]),sgst=val(r[9]),cess=val(r[10])))
 w.close()
w=openpyxl.load_workbook(ROOT/'CREDIT Taken in gstr-3b.xlsx',data_only=True,read_only=True)
twos=[]
for i,r in enumerate(w['B2B'].iter_rows(min_row=5,values_only=True),5):
 if not re.fullmatch(r'[0-9A-Z]{15}',str(r[0] or '').strip().upper()):continue
 twos.append(dict(row=i,gstin=txt(r[0]),supplier=txt(r[1]),invoice=txt(r[2]),type=txt(r[3]),date=dt(r[4]),reverse=txt(r[7]),taxable=val(r[8]),igst=val(r[9]),cgst=val(r[10]),sgst=val(r[11]),cess=val(r[12]),period=txt(r[13])))
# A supplier invoice/date repeated in the books is a potential duplicate, not necessarily an error.
dups=defaultdict(list)
for i,b in enumerate(books):
 if norm(b['invoice']) and name(b['supplier']) and b['date']:dups[(name(b['supplier']),norm(b['invoice']),b['date'])].append(i)
dup_ids={i for group in dups.values() if len(group)>1 for i in group}
index=defaultdict(list)
for j,t in enumerate(twos):
 if norm(t['invoice']):index[norm(t['invoice'])].append(j)
# User-confirmed book supplier name to 2B GSTIN; do not infer other GSTINs.
confirmed_aliases={name('D.I.C.V. Pvt Ltd(Amc/goodwill/ Warranty/sm/Rsa/cou)'): '33AABCF1590N1ZJ'}
candidates=defaultdict(list); reverse=defaultdict(list)
for i,b in enumerate(books):
 for j in sorted({j for field in ('invoice','voucher') if norm(b[field]) for j in index.get(norm(b[field]), [])}):
  t=twos[j]; score=ratio(name(b['supplier']),name(t['supplier'])) if name(b['supplier']) and name(t['supplier']) else 0
  alias=confirmed_aliases.get(name(b['supplier'])) == t['gstin'].strip().upper()
  # Without a supplier GSTIN in the books, identical numbers alone are unsafe:
  # different suppliers often reuse invoice series. Require date and all values,
  # nonzero taxable value and tax; still flag the supplier for manual review.
  amount_fields=('taxable','igst','cgst','sgst','cess')
  evidence=(b['date'] is not None and b['date']==t['date'] and
            abs(b['taxable'])>0 and any(abs(b[k])>0 for k in amount_fields[1:]) and
            all(abs(b[k]-t[k])<=1.0 for k in amount_fields))
  if score>=75 or alias or evidence:
   method='Confirmed supplier alias' if alias else 'Name similarity' if score>=75 else 'Number/date/amount only'
   candidates[i].append((j,score,method));reverse[j].append(i)
for i,b in enumerate(books):
 c=candidates[i]; b['candidate_count']=len(c)
 b['j']=None;b['score']=None;b['match_basis']=None;b['supplier_method']=None
 if not (norm(b['invoice']) or norm(b['voucher'])) or not b['date']:b['status']='Missing document/voucher number or date - review'
 elif i in dup_ids:b['status']='Possible duplicate in books - review'
 elif not c:b['status']='No supplier/invoice candidate in B2B'
 elif len(c)!=1 or len(reverse[c[0][0]])!=1:b['status']='Multiple possible matches - review'
 else:
  j,score,method=c[0];t=twos[j]; b['j']=j;b['score']=round(score,1);b['supplier_method']=method
  matched_fields=[field for field in ('invoice','voucher') if norm(b[field]) and norm(b[field])==norm(t['invoice'])]
  b['match_basis']=' and '.join(matched_fields)
  diffs=[abs(b[k]-t[k]) for k in ('taxable','igst','cgst','sgst','cess')]
  flags=[]
  if method=='Number/date/amount only':flags.append('supplier name differs - verify')
  if b['match_basis']=='voucher':flags.append('voucher number match - verify')
  if b['date']!=t['date']:flags.append('date differs')
  if any(x>1.0 for x in diffs):flags.append('amount differs > ₹1')
  if t['reverse'].strip().lower() not in ('no','n',''):flags.append('reverse charge review')
  b['status']='; '.join(flags) if flags else 'Candidate match - verify supplier'
used={b['j'] for b in books if b['j'] is not None}
wb=openpyxl.Workbook(); summary=wb.active;summary.title='Read me & summary'
rows=[['GSTR-2B / books reconciliation - preliminary, not a GSTR-9 return'],['Scope','Books matched to B2B only. This source is not proof of invoice-wise ITC claimed in 3B.'],['Important','Books have no supplier GSTIN. Matches require invoice or voucher number plus supplier-name similarity >=75, confirmed alias/GSTIN, or matching date and amounts; name-independent candidates require review.'],['Matching','One-to-one candidates only; duplicate or multiple candidates are not allocated. Name-independent candidates require matching date and taxable/tax values within ₹1 and nonzero tax; supplier identity is unverified.'],['Limitations','Do not sum matched credit as final GSTR-9 ITC. Verify actual 3B, eligibility, RCM, reversals, blocked ITC, imports, amendments, prior/subsequent periods and source coverage.'],['Notes and amendments','B2B-CDNR and B2BA are copied for manual review, not netted or matched to invoices; avoid double counting amended invoices.'],['Duplicates','Possible duplicates are same normalized supplier name, document number and document date; split entries and genuine repeats need investigation.'],['Book coverage warning', 'CG-HAZIRA is missing; Hazira capital goods cannot be fully reconciled.' if not (ROOT/'CREDIT'/'CG-HAZIRA.xls').exists() else 'CG-HAZIRA period: ' + str(next((period for filename, period in periods if filename == 'CG-HAZIRA.xls'), 'unknown')) + '; verify coverage independently.'],[],['Counts','Rows'],['Books rows',len(books)],['B2B rows',len(twos)]]
for status,n in sorted(Counter(b['status'] for b in books).items()):rows.append([status,n])
rows += [['B2B rows not uniquely allocated',len(twos)-len(used)],[],['Provisional B2B amounts by books category','Count','IGST','CGST','SGST','Cess'],['Only one-to-one candidates without date/tax differences or reverse charge flags; supplier and claim verification still required.']]
for category in ('Capital goods','Inputs','Services'):
 matched=[b for b in books if b['category']==category and b['status']=='Candidate match - verify supplier']
 rows.append([category,len(matched)]+[round(sum(twos[b['j']][k] for b in matched),2) for k in ('igst','cgst','sgst','cess')])
rows += [[],['Book file','Period']]+[list(x) for x in periods]
for r in rows:summary.append(r)
bookfields=['file','row','category','location','posting','supplier','voucher_type','voucher','invoice','date','taxable','igst','cgst','sgst','cess']
twofields=['row','gstin','supplier','invoice','type','date','reverse','taxable','igst','cgst','sgst','cess','period']
headers=['Book '+x for x in bookfields]+['Status','Candidate count','Supplier similarity /100','Supplier match method','Number matched on']+['B2B '+x for x in twofields]+['Difference book minus B2B '+x for x in ('taxable','igst','cgst','sgst','cess')]
s=wb.create_sheet('Books reconciliation');s.append(headers)
for b in books:
 t=twos[b['j']] if b['j'] is not None else None
 s.append([b[x] for x in bookfields]+[b['status'],b['candidate_count'],b['score'],b['supplier_method'],b['match_basis']]+([t[x] for x in twofields] if t else [None]*len(twofields))+([round(b[x]-t[x],2) for x in ('taxable','igst','cgst','sgst','cess')] if t else [None]*5))
s=wb.create_sheet('Possible book duplicates');s.append(['Duplicate group']+['Book '+x for x in bookfields])
g=0
for key,ids in dups.items():
 if len(ids)>1:
  g+=1
  for i in ids:s.append([g]+[books[i][x] for x in bookfields])
s=wb.create_sheet('B2B unallocated');s.append(['B2B '+x for x in twofields]+['Book candidate count','Reason'])
for j,t in enumerate(twos):
 if j not in used:s.append([t[x] for x in twofields]+[len(reverse[j]),'Possible book candidate(s) require review' if reverse[j] else 'No supplier/invoice candidate'])
# Preserve source rows for notes and amendments, including headings and every source column.
for src,title in [('B2B-CDNR','Notes source review'),('B2BA','Amendments source review')]:
 s=wb.create_sheet(title);s.append(['Original source row']+[f'Source column {get_column_letter(i)}' for i in range(1,w[src].max_column+1)])
 for i,r in enumerate(w[src].iter_rows(values_only=True),1):s.append([i]+list(r))
for s in wb:
 s.freeze_panes='B2';s.auto_filter.ref=s.dimensions
 for cell in s[1]:cell.font=Font(bold=True,color='FFFFFF');cell.fill=PatternFill('solid',fgColor='174A68')
 for col in s.columns:
  letter=col[0].column_letter
  width=min(42,max(12,max(len(str(c.value or '')) for c in list(col)[:200])+2))
  s.column_dimensions[letter].width=width
 for row in s.iter_rows(min_row=2):
  for c in row:
   if isinstance(c.value,(date,datetime)):c.number_format='dd-mmm-yyyy'
wb.save(ROOT/'output/GSTR9_preliminary_reconciliation.xlsx')
print('books',len(books),'b2b',len(twos),'duplicate groups',g,'duplicates rows',len(dup_ids),'status',Counter(b['status'] for b in books),'unallocated B2B',len(twos)-len(used))
