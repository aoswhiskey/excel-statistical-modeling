"""Read the immutable source; calculate independent reference values."""
from pathlib import Path
import json,random,hashlib,statistics,math,sys
import openpyxl
ROOT=Path(__file__).resolve().parents[1]
source=ROOT.parent/'3/5/tauf/lab1/УИР1.xlsx'
wb=openpyxl.load_workbook(source,data_only=True)
x=[wb['Исходная выборка'].cell(i,1).value for i in range(1,301)]
rng=random.Random(42);u=[[rng.random(),rng.random()] for _ in x]
m=statistics.mean(x);v=statistics.pvariance(x);cv2=v/m**2;q=.05
t1=m*(1+math.sqrt((1-q)*(cv2-1)/(2*q)))
t2=m*(1-math.sqrt(q*(cv2-1)/(2*(1-q))))
y=[-(t1 if a<q else t2)*math.log(1-b) for a,b in u]
result={'source_sha256':hashlib.sha256(source.read_bytes()).hexdigest(),'source_path':'3/5/tauf/lab1/УИР1.xlsx','seed':42,'q':q,'source':x,'uniforms':u,'reference':{'n':300,'mean':m,'variance_population':v,'variance_sample':statistics.variance(x),'q_max':2/(1+cv2),'t1':t1,'t2':t2,'generated_mean':statistics.mean(y),'generated_variance_sample':statistics.variance(y),'correlation':statistics.correlation(x,y)},'generated':y}
(ROOT/'data').mkdir(exist_ok=True)
previous=ROOT/'data/snapshot.json'
if previous.exists():result['critical_values']=json.loads(previous.read_text(encoding='utf-8'))['critical_values']
else:raise RuntimeError('Supply the included Excel-verified critical-value table before refreshing the source snapshot')
(ROOT/'data/snapshot.json').write_text(json.dumps(result,ensure_ascii=False,indent=2),encoding='utf-8')
print(json.dumps(result['reference']))
