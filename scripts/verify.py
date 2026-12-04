"""Independently verify the saved Excel values without authoring the file."""
from pathlib import Path
import json,math,statistics,hashlib
import openpyxl
ROOT=Path(__file__).resolve().parents[1]
d=json.loads((ROOT/'data/snapshot.json').read_text(encoding='utf-8'))
path=ROOT/'outputs/uir1/statistical_modeling.xlsx'
wb=openpyxl.load_workbook(path,data_only=True)
formulas=openpyxl.load_workbook(path,data_only=False)
checks=[]
def near(actual,expected,label):
 if not isinstance(actual,(int,float)) or not math.isclose(actual,expected,rel_tol=1e-10,abs_tol=1e-10):raise AssertionError((label,actual,expected))
 checks.append(label)
x=d['source'];y=d['generated']
for i,(a,b)in enumerate(zip(x,y),8):
 near(wb['Inputs'].cell(i,3).value,a,f'raw_{i}');near(wb['Inputs'].cell(i,6).value,b,f'generated_{i}')
for start,z in [(7,x),(17,y)]:
 for i,n in enumerate([10,20,50,100,200,300]):
  r=start+i;sample=z[:n];m=statistics.mean(sample);v=statistics.variance(sample)
  expected=[m,statistics.pvariance(sample),v,math.sqrt(v),math.sqrt(v)/m]
  expected +=[q*math.sqrt(v/n)for q in d['critical_values'][i][1:]]
  expected +=[m-expected[6],m+expected[6],m/statistics.mean(z)]
  for j,e in enumerate(expected,3):near(wb['Statistics'].cell(r,j).value,e,f'stat_{r}_{j}')
for k in range(1,16):
 for c,z in [(3,x),(4,y)]:near(wb['Diagnostics'].cell(k+7,c).value,statistics.correlation(z[:-k],z[k:]),f'lag_{k}_{c}')
near(wb['Diagnostics']['C27'].value,statistics.correlation(x,y),'correlation')
for c,z in [(4,x),(5,y)]:
 for i in range(17):near(wb['Distribution'].cell(8+i,c).value,sum((20*i<=a<20*(i+1))if i<16 else a>=320 for a in z),f'bin_{i}_{c}')
near(sum(wb['Distribution'].cell(r,6).value for r in range(8,25)),1,'probability_mass')
near(wb['Model']['C21'].value,statistics.mean(x),'model_mean')
near(wb['Model']['C22'].value,statistics.pvariance(x),'model_variance')
for ws in wb:
 for row in ws:
  for c in row:
   if c.data_type=='e' or (isinstance(c.value,str) and 'is not a function' in c.value):raise AssertionError((ws.title,c.coordinate,c.value))
assert sum(len(s._charts)for s in formulas)==5
assert not formulas._external_links
native=json.loads((ROOT/'results/excel_recalculation.json').read_text())
assert native['status']=='passed'
tested=ROOT/'.work/native_tested.xlsx'
if tested.exists():
 native_formulas=openpyxl.load_workbook(tested,data_only=False)
 for ws in formulas:
  for row in ws:
   for c in row:
    if c.data_type=='f':
     norm=lambda s:s.replace('_xlfn.','').replace('_xlws.','')
     assert norm(c.value)==norm(native_formulas[ws.title][c.coordinate].value),(ws.title,c.coordinate)
result={'status':'passed','numeric_checks':len(checks),'native_excel':native,'formula_errors':0,'external_links':0,'native_charts':5,'workbook_sha256':hashlib.sha256(path.read_bytes()).hexdigest()}
(ROOT/'results/validation.json').write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf-8')
print(f'Passed {len(checks)} numeric checks, native recalculation and chart/link checks')
