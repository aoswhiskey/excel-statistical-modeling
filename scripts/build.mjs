import fs from 'node:fs/promises';
import {Workbook,SpreadsheetFile} from '@oai/artifact-tool';
const root=new URL('../',import.meta.url);process.chdir(root.pathname.replace(/^\/(\w:)/,'$1'));
const d=JSON.parse(await fs.readFile('data/snapshot.json','utf8'));
const wb=Workbook.create();
const names=['Summary','Inputs','Model','Statistics','Diagnostics','Distribution'];
const sheets=Object.fromEntries(names.map(n=>[n,wb.worksheets.add(n)]));
function value(s,c,v){sheets[s].getRange(c).values=[[v]]}
function formula(s,c,f){const r=Number(c.replace(/\D/g,''));if((s==='Statistics'&&r>=17&&r<=22)||(s==='Distribution'&&r>=8&&r<=24&&['E','F','H'].includes(c.replace(/\d/g,'')))||(s==='Diagnostics'&&(c.startsWith('D')||c==='C27'))||(s==='Model'&&['C21','C22'].includes(c)))f=`=IF(Model!$C$14="valid",${f.slice(1)},"n.a.")`;sheets[s].getRange(c).formulas=[[f]]}
for(const name of names){const s=sheets[name];s.showGridLines=false;s.getRange('B2:N40').format.font={name:'Helvetica Neue',size:10};s.getRange('A1:A310').format.columnWidth=2.83203125;s.getRange('B1:N310').format.columnWidth=15;s.getRange('B1:B310').format.columnWidth=30;s.getRange('B2:N2').format.borders={bottom:{style:'thin',color:'#B8C6CF'}};value(name,'B3',name);s.getRange('B2').format.font={size:14};s.getRange('B5:N310').format.rowHeight=14;}
const titles={Summary:'Моменты и моделирование гиперэкспоненциального ряда',Inputs:'Исходные значения и фиксированный генератор',Model:'Два момента и выбор параметра смеси',Statistics:'Статистики префиксов и приближённые интервалы',Diagnostics:'Лаговая корреляция без циклического замыкания',Distribution:'Эмпирические частоты и модельные вероятности'};
for(const n of names)value(n,'B2',titles[n]);
value('Inputs','B5','Источник: УИР1.xlsx, исходная выборка A1:A300. Порядок сохранён.');value('Inputs','B6','Uniforms: Python Random seed=42, фиксированные значения; F9 не меняет выборку.');
sheets.Inputs.getRange('B7:F7').values=[['Индекс','Исходный X','U ветви','U экспоненты','Модель Y']];
sheets.Inputs.getRange('B8:E307').values=d.source.map((x,i)=>[i+1,x,...d.uniforms[i]]);
sheets.Inputs.getRange('H30:K36').values=[['n','t90','t95','t99'],...d.critical_values];
value('Inputs','H28','Квантили t: Microsoft Excel T.INV.2T, df=n−1; фиксированная таблица для n.');
for(let r=8;r<=307;r++)formula('Inputs',`F${r}`,`=IF(Model!$C$14="valid",-IF(D${r}<Model!$C$9,Model!$C$12,Model!$C$13)*LN(1-E${r}),"n.a.")`);
sheets.Inputs.getRange('C8:F307').setNumberFormat('0.000000');sheets.Inputs.freezePanes.freezeRows(7);
const rows=[['Среднее','=AVERAGE(Inputs!C8:C307)'],['Дисперсия, n','=VAR.P(Inputs!C8:C307)'],['Дисперсия, n−1','=VAR.S(Inputs!C8:C307)'],['CV² для моментов','=C6/C5^2'],['q',.05],['Верхняя граница q','=2/(1+C8)'],['CV² > 1','=C8'],['Среднее медленной ветви','=IF(C14="valid",C5*(1+SQRT((1-C9)*(C8-1)/(2*C9))),"n.a.")'],['Среднее быстрой ветви','=IF(C14="valid",C5*(1-SQRT(C9*(C8-1)/(2*(1-C9)))),"n.a.")'],['Область параметров','=IF(AND(COUNT(C9)=1,C9>0,C9<C10,C8>1),"valid","invalid")']];
rows.forEach(([label,v],i)=>{value('Model',`B${i+5}`,label);typeof v==='string'&&v.startsWith('=')?formula('Model',`C${i+5}`,v):value('Model',`C${i+5}`,v)});
value('Model','B17','q=0,05 сохранён из книги; в отчёте q=0,3. Это свободный параметр, не MLE.');
value('Model','B19','Ни два момента, ни гистограмма не доказывают закон распределения.');
formula('Model','C21','=C9*C12+(1-C9)*C13');value('Model','B21','Среднее модели');
formula('Model','C22','=2*(C9*C12^2+(1-C9)*C13^2)-C21^2');value('Model','B22','Дисперсия модели');
sheets.Model.getRange('C9').format.fill='#FFF2CC';sheets.Model.getRange('C5:C22').setNumberFormat('0.000000');
sheets.Model.getRange('C9').dataValidation={rule:{type:'decimal',operator:'between',formula1:.000001,formula2:.343}};
value('Statistics','B5','Исходный ряд; интервалы t приближённые для ненормальных тяжёлых хвостов.');
const hdr=['n','Среднее','Var n','Var n−1','SD','CV','Полушир.90%','Полушир.95%','Полушир.99%','Низ95%','Верх95%','Среднее / n300'];
sheets.Statistics.getRange('B6:M6').values=[hdr];sheets.Statistics.getRange('B16:M16').values=[hdr];value('Statistics','B15','Модельный ряд по фиксированным uniforms');
for(const [start,col] of [[7,'C'],[17,'F']])for(const [i,n]of [10,20,50,100,200,300].entries()){let r=start+i,end=7+n,range=`Inputs!${col}8:${col}${end}`;value('Statistics',`B${r}`,n);const f=[`=AVERAGE(${range})`,`=VAR.P(${range})`,`=VAR.S(${range})`,`=SQRT(E${r})`,`=F${r}/C${r}`,`=VLOOKUP(B${r},Inputs!$H$31:$K$36,2,FALSE)*F${r}/SQRT(B${r})`,`=VLOOKUP(B${r},Inputs!$H$31:$K$36,3,FALSE)*F${r}/SQRT(B${r})`,`=VLOOKUP(B${r},Inputs!$H$31:$K$36,4,FALSE)*F${r}/SQRT(B${r})`,`=C${r}-I${r}`,`=C${r}+I${r}`,`=IFERROR(C${r}/$C$${start+5},"n.a.")`];for(let j=0;j<f.length;j++)formula('Statistics',`${String.fromCharCode(67+j)}${r}`,f[j]);}
sheets.Statistics.getRange('C7:L22').setNumberFormat('0.000');sheets.Statistics.getRange('M7:M22').setNumberFormat('0.0%');
value('Diagnostics','B5','Pearson CORREL по n−k парам; исходный и модельный ряды отдельно.');
sheets.Diagnostics.getRange('B7:F7').values=[['Лаг k','Исходный','Модель','+1,96/√n','−1,96/√n']];
for(let k=1;k<=15;k++){let r=k+7;value('Diagnostics',`B${r}`,k);for(const [out,col]of [['C','C'],['D','F']])formula('Diagnostics',`${out}${r}`,`=CORREL(Inputs!${col}8:${col}${307-k},Inputs!${col}${8+k}:${col}307)`);formula('Diagnostics',`E${r}`,'=1.96/SQRT(COUNT(Inputs!C8:C307))');formula('Diagnostics',`F${r}`,'=-E'+r)}
value('Diagnostics','B25','Полосы ориентировочные, поточечные; 15 лагов не доказывают независимость.');formula('Diagnostics','C27','=CORREL(Inputs!C8:C307,Inputs!F8:F307)');value('Diagnostics','B27','Корреляция X и Y');
sheets.Diagnostics.getRange('C8:F27').setNumberFormat('0.000');
sheets.Distribution.getRange('B7:H7').values=[['Низ','Верх','X частота','Y частота','H2 вероятность','Exp вероятность','H2 ожидаемое n']];
for(let i=0;i<16;i++){let r=8+i;value('Distribution',`B${r}`,i*20);value('Distribution',`C${r}`,(i+1)*20);for(const [out,col]of [['D','C'],['E','F']])formula('Distribution',`${out}${r}`,`=COUNTIFS(Inputs!${col}$8:${col}$307,">="&B${r},Inputs!${col}$8:${col}$307,"<"&C${r})`);formula('Distribution',`F${r}`,`=Model!$C$9*(EXP(-B${r}/Model!$C$12)-EXP(-C${r}/Model!$C$12))+(1-Model!$C$9)*(EXP(-B${r}/Model!$C$13)-EXP(-C${r}/Model!$C$13))`);formula('Distribution',`G${r}`,`=EXP(-B${r}/Model!$C$5)-EXP(-C${r}/Model!$C$5)`);formula('Distribution',`H${r}`,`=F${r}*COUNT(Inputs!$C$8:$C$307)`)}
value('Distribution','B24',320);value('Distribution','C24','∞');formula('Distribution','D24','=COUNTIF(Inputs!C8:C307,">=320")');formula('Distribution','E24','=COUNTIF(Inputs!F8:F307,">=320")');formula('Distribution','F24','=Model!C9*EXP(-320/Model!C12)+(1-Model!C9)*EXP(-320/Model!C13)');formula('Distribution','G24','=EXP(-320/Model!C5)');formula('Distribution','H24','=F24*COUNT(Inputs!C8:C307)');value('Distribution','B27','Последний интервал включает весь хвост; ожидаемые частоты не заменяют тест согласия.');
value('Summary','B5','Показатель');value('Summary','C5','Исходный');value('Summary','D5','Модельный');
for(const [i,label,col]of [[0,'Среднее','C'],[1,'Выборочная дисперсия','E'],[2,'Стандартное отклонение','F'],[3,'Коэффициент вариации','G']]){value('Summary',`B${6+i}`,label);formula('Summary',`C${6+i}`,`=Statistics!${col}12`);formula('Summary',`D${6+i}`,`=Statistics!${col}22`)}
value('Summary','B11','Объём');formula('Summary','C11','=COUNT(Inputs!C8:C307)');formula('Summary','D11','=COUNT(Inputs!F8:F307)');
value('Summary','B13','Гиперэкспоненциальная смесь согласует два момента по построению.');value('Summary','B14','Это кандидат модели, а не доказанный закон или проверка независимости.');value('Summary','B16','Редактируйте q на Model; при недопустимом q генерация недоступна.');value('Summary','B17','Исходник не меняется. Фиксированные uniforms сохраняют воспроизводимость.');
sheets.Summary.getRange('C6:D11').setNumberFormat('0.000');sheets.Summary.getRange('C11:D11').setNumberFormat('0');
function chart(sheet,type,ranges,title,start,end){const c=sheets[sheet].charts.add(type,ranges.length===1?sheets[sheet].getRange(ranges[0]):ranges.map(r=>sheets[sheet].getRange(r)));c.title=title;c.titleTextStyle.fontSize=12;c.titleTextStyle.typeface='Helvetica Neue';c.setPosition(start,end);c.xAxis={majorGridlines:null,minorGridlines:null,axisType:'textAxis',textStyle:{typeface:'Helvetica Neue',fontSize:10}};c.yAxis={...(type==="bar"?{min:0}:{}),numberFormatCode:'0.00',numberFormatSourceLinked:false,textStyle:{typeface:'Helvetica Neue',fontSize:10}};return c}
chart('Summary','bar',['B5:D6'],'Среднее','B21','G38');
sheets.Summary.getRange('H18:J19').values=[['Показатель','Исходный','Модельный'],['Дисперсия',null,null]];
formula('Summary','I19','=C7');formula('Summary','J19','=D7');
chart('Summary','bar',['H18:J19'],'Выборочная дисперсия','H21','N38');
chart('Inputs','line',['B7:C307'],'Исходный ряд: все 300 значений','H7','U25');
chart('Diagnostics','line',['B7:F22'],'Лаговая корреляция','H7','U25');
chart('Distribution','bar',['B7:B24','D7:E24','H7:H24'],'Наблюдаемые и ожидаемые частоты','J7','W25');
for(const name of names){const s=sheets[name];s.getRange('B5:N7').format.font={name:'Helvetica Neue',size:10};}
sheets.Inputs.getRange('B8:F307').format.font={name:'Helvetica Neue',size:10};
for(const [name,range]of [['Summary','B5:D5'],['Inputs','B7:F7'],['Inputs','H30:K30'],['Statistics','B6:M6'],['Statistics','B16:M16'],['Diagnostics','B7:F7'],['Distribution','B7:H7']]){sheets[name].getRange(range).format.fill='#F2F2F2';sheets[name].getRange(range).format.horizontalAlignment='center';}
await fs.mkdir('outputs/uir1',{recursive:true});await fs.mkdir('reports/figures',{recursive:true});
wb.recalculate();console.log((await wb.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#NUM!',options:{useRegex:true,maxResults:10},maxChars:1500})).ndjson);
for(const name of names){const range=({Summary:'B2:N38',Inputs:'B2:U25',Model:'B2:H22',Statistics:'B2:M24',Diagnostics:'B2:U28',Distribution:'B2:W28'})[name];await fs.writeFile(`reports/figures/${name}.png`,new Uint8Array(await(await wb.render({sheetName:name,range,scale:1.3})).arrayBuffer()));}
await(await SpreadsheetFile.exportXlsx(wb)).save('outputs/uir1/statistical_modeling.xlsx');
console.log('Exported workbook and six previews');
