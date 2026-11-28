// Excel formula generation and audit controls. No external data or fabricated statutory rates.
const scalarFormulas={
'Market sizing':['a*b','B6*c/100','B7*d/100'],
'Unit economics':['a*b','a*c','b-c','B8/b*100','a*B8-d','B10/a','IF(B8>0,ROUNDUP(d/B8,0),"Not achievable")'],
'Pricing and elasticity':['a*b','b*(c/a)^d','c*B7','(c-a)*b','(B7-b)*c','B8-B6','(a-e)*b','(c-e)*B7'],
'Inventory optimisation':['SQRT(2*a*b/c)','a/B6','ROUNDUP(a/365*d+e,0)','B7*b','(B6/2+e)*c'],
'Merger synergy tracker':['a+b*c/100','B6*e/100','B6-B7','d','B7-d','IF(B7>0,d/B7,"N/A")'],
'Merger accretion and dilution':['e*(1-f/100)','e*f/100/c','a+d+(h-i-B6*g/100)*(1-j/100)','a/b','B8/(b+B7)','(B10-B9)/B9*100'],
'Trading comparables':['a+b-c','B6/d','B6/e','a/f'],
'Precedent transactions':['a+b-c','B6/d','B6/e','(a-f)/f*100'],
'Sum of the parts':['a*b','c*d','e*f','SUM(B6:B8)','g','B9-g'],
'Debt covenants and recovery':['(b+c-d)/a','IF(B6<=f,"PASS","FAIL")','a/e','IF(B8>=g,"PASS","FAIL")','MIN(b,MAX(0,h))','MIN(c,MAX(0,h-B10))','MAX(0,h-B10-B11)'],
'IPO pricing and dilution':['(b+f)*d','c*d','B6*(1-e/100)','a+b+f','(b+f)/B9*100','B9*d'],
'Monthly management accounts':['a-c','B6/a*100','B6+b-d-e-f','B8-g','B9-h','B10-i'],
'Bank reconciliation':['a+b-c','d-e+f','B6-B7','IF(ABS(B8)<0.01,"Balanced","Investigate")'],
'VAT reconciliation':['a*b/100','c','d','B6-B7-B8'],
'Withholding tax worksheet':['a','a*b/100','B6-B7'],
'Payroll and statutory deductions':['a+b+c*d','e*f/100','h','i','B6-B7-B8-B9','e*g/100','B6+B11+j'],
'Corporate tax provision':['a+b-c','MAX(0,B6)*d/100','B7-e'],
'Import landed cost':['a*b','SUM(B6,c,d,e,f,g)','B7/h'],
'Legal fee and matter profitability':['a*b+c+d','e+f+g','B6-B7','B8/B6*100'],
'Construction valuation certificate':['a+b','B6*c/100','B6-B7','B8-d-e-f'],
'Project earned value':['c-d','c-b','c/d','c/b','a/B8'],
'Loan portfolio quality':['b/a*100','c/a*100','d/c*100'],
'Insurance claims performance':['b/a*100','c/a*100','B6+B7','a-b-c+d'],
'Shop daily sales and margin':['SUM(a,b,c,d)','B6-e','B7-f','B8-g','B8/B7*100'],
'Mobile money reconciliation':['a+c-d','g','B7-B6','b+e-f','h','B10-B9'],
'Farm crop gross margin':['a*b','B6*c','SUM(d,e,f,g)','B7-B8','B9/a'],
'Manufacturing cost and yield':['d-e','e/d*100','b+c','a+B8','B9/B6'],
'Fuel and fleet operating cost':['a/b','b*c','B7+d+e','B8/a'],
'Hotel occupancy and revenue':['c/(a*b)*100','d/c','d/(a*b)','d+e','B9-f'],
'School fees and collection':['a*b-c','B6-d','d/B6*100','d-e'],
'Clinic service performance':['a*b+c','d+e','B6-B7','B7/a'],
'Grant budget and burn rate':['a-c','a-c-d','b-c','c/a*100','c/e','IF(B10>0,B8/B10,"N/A")'],
'Monitoring and evaluation':['(c-a)/(b-a)*100','c/b*100','e/d*100','IF(c<>a,e/(c-a),"N/A")'],
'Rental property service charge':['a/b','a*c/b','d-a-e']
};
const matrixModels=new Set(['Zero based budget','Customer cohort and LTV','Commercial due diligence','Scenario and sensitivity','Three statement model','DCF valuation','Leveraged buyout','Football field valuation','Cash flow budget','Audit sample planning','Receivables ageing summary','Depreciation schedule','Share capital and ownership','Tender weighted evaluation','Microfinance repayment schedule']);
const hasLive=name=>!!scalarFormulas[name]||matrixModels.has(name);
function formulaGrid(name,rows,refs){
const a=refs[0],b=refs[1],c=refs[2],d=refs[3],e=refs[4],f=refs[5],g=refs[6],h=refs[7],i=refs[8],j=refs[9],k=refs[10],l=refs[11],m=refs[12];
let result={};const set=(r,col,v)=>result[letters(col)+r]=v, array=(r,values,start=1)=>values.forEach((v,idx)=>{if(v)set(r,start+idx,v)});
if(scalarFormulas[name]){scalarFormulas[name].forEach((s,idx)=>set(idx+6,1,s.replace(/\b[a-m]\b/g,ch=>refs[ch.charCodeAt(0)-97])));return result}
rows.forEach((v,idx)=>{let r=idx+6,p=r-1,first=idx===0;
switch(name){
case 'Zero based budget':array(r,idx===0?[a,b+'*'+c,'B6-C6']:idx===1?[d,e+'*'+f,'B7-C7']:['SUM(B6:B7)','SUM(C6:C7)','SUM(D6:D7)']);break;
case 'Customer cohort and LTV':array(r,[a+'*(1-'+d+'/100)^(A'+r+'-1)','B'+r+'*'+b+'*'+c+'/100','SUM(C$6:C'+r+')-'+e,e+'/'+a,'IF('+d+'>0,'+b+'*'+c+'/'+d+',"Unbounded")','IF(AND('+d+'>0,E'+r+'>0),F'+r+'/E'+r+',"N/A")']);break;
case 'Commercial due diligence':array(r,[a+'*(1+IF(A'+r+'="Downside",'+b+',IF(A'+r+'="Base",'+c+','+d+'))/100)^B'+r,'C'+r+'*'+e+'/100'],2);break;
case 'Scenario and sensitivity':for(let z=0;z<5;z++)set(r,z+1,a+'*(1+('+idx+'-2)*'+e+'/100)*('+b+'*(1+('+z+'-2)*'+e+'/100)-'+c+')-'+d);set(r,0,'('+idx+'-2)*'+e);break;
case 'Three statement model':{let rev=first?e:'B'+p,opwc=first?c:'N'+p,opcash=first?a:'L'+p,opppe=first?b:'M'+p,opeq=first?'('+a+'+'+b+'+'+c+'-'+d+')':'Q'+p;array(r,[rev+'*(1+'+f+'/100)','B'+r+'*'+g+'/100','C'+r+'-'+h,d+'*'+k+'/100','MAX(0,(D'+r+'-E'+r+')*'+l+'/100)','D'+r+'-E'+r+'-F'+r,'N'+r+'-'+opwc,'G'+r+'+'+h+'-H'+r,i,'I'+r+'-J'+r,opcash+'+K'+r,opppe+'+'+i+'-'+h,'B'+r+'*'+j+'/100','L'+r+'+M'+r+'+N'+r,d,opeq+'+G'+r,'O'+r+'-P'+r+'-Q'+r]);break}
case 'DCF valuation':{let n=rows.length-5,last=5+n,w=last+1,t=last+2,pv=last+3,ev=last+4;if(idx<n){let prior=first?a:'B'+p;array(r,[prior+'*(1+'+b+'/100)','B'+r+'*('+c+'-'+d+')/100','C'+r+'-MAX(0,C'+r+')*'+g+'/100+B'+r+'*('+d+'-'+e+')/100-(B'+r+'-'+prior+')*'+f+'/100','D'+r+'/(1+$B$'+w+'/100)^A'+r])}else if(idx===n)set(r,1,h+'/100*'+i+'+(1-'+h+'/100)*'+j+'*(1-'+g+'/100)');else if(idx===n+1)set(r,1,'D'+last+'*(1+'+k+'/100)/(B'+w+'/100-'+k+'/100)');else if(idx===n+2)set(r,1,'B'+t+'/(1+B'+w+'/100)^A'+last);else if(idx===n+3)set(r,1,'SUM(E6:E'+last+')+B'+pv);else set(r,1,'B'+ev+'-'+l);break}
case 'Leveraged buyout':{let n=rows.length-4,last=5+n,initial=last+1,exit=last+2,moic=last+3;if(idx<n){let prior=first?a:'B'+p,debt=first?c:'F'+p,cash=first?'0':'G'+p;array(r,[prior+'*(1+'+d+'/100)',debt+'*'+f+'/100','B'+r+'*'+e+'/100-C'+r,'MIN('+debt+',MAX(0,D'+r+'))',debt+'-E'+r,cash+'+D'+r+'-E'+r])}else if(idx===n)set(r,1,a+'*'+b+'-'+c);else if(idx===n+1)set(r,1,'B'+last+'*'+g+'-F'+last+'+G'+last);else if(idx===n+2)set(r,1,'B'+exit+'/B'+initial);else set(r,1,'IF(B'+moic+'>=0,(B'+moic+'^(1/A'+last+')-1)*100,"N/A")');break}
case 'Football field valuation':array(r,[refs[2*idx],refs[2*idx+1]]);break;
case 'Cash flow budget':array(r,[first?a:'E'+p,b+'*'+c+'/100'+(first?'':'+'+b+'*(1-'+c+'/100)'),d+'+'+e+'+'+f,'B'+r+'+C'+r+'-D'+r]);break;
case 'Audit sample planning':set(r,1,'INT('+c+'+(A'+r+'-1)*'+a+'/'+b+')');break;
case 'Receivables ageing summary':array(r,idx<5?[refs[idx],refs[idx+5],'B'+r+'*C'+r+'/100']:['SUM(B6:B10)',null,'SUM(D6:D10)']);break;
case 'Depreciation schedule':array(r,[a+'-(A'+r+'-1)*C'+r,'('+a+'-'+b+')/'+c,'B'+r+'-C'+r]);break;
case 'Share capital and ownership':array(r,idx<3?[refs[idx],'B'+r+'/$B$9*100']:idx===3?['SUM(B6:B8)','100']:[c+'*'+d]);break;
case 'Tender weighted evaluation':array(r,['IF(A'+r+'="A",'+c+','+d+')*'+a+'/100','MIN('+e+','+f+')/IF(A'+r+'="A",'+e+','+f+')*'+b,'SUM(B'+r+':C'+r+')']);break;
case 'Microfinance repayment schedule':{let op=first?a:'F'+p,rr=b+'/1200';array(r,[op,'B'+r+'*'+rr,'E'+r+'+C'+r,'IF(A'+r+'='+c+',B'+r+',IF('+b+'=0,'+a+'/'+c+',-PMT('+rr+','+c+','+a+'))-C'+r+')','MAX(0,B'+r+'-E'+r+')']);break}
}
});
return result;
}
function controlledWorkbook(source,options){
let model=options.model,ass=source.sheets.find(s=>s.name==='Assumptions'),results=source.sheets.find(s=>s.name==='Results');if(!model||!ass||!results||!hasLive(model))return null;
let inputs={name:'Inputs',role:'inputs',headers:['Assumption','Base','Best','Worst','Active'],rows:[],formulas:{},validations:[],editable:[]},rates={name:'Rates',role:'rates',headers:['Rate or percentage','Value (%)','Effective date','Source / verification reference'],rows:[],validations:[],editable:[]};
let refs=[],checks={name:'Checks',role:'checks',headers:['Control','Status','Guidance'],rows:[],formulas:{}};
const addCheck=(label,formula,guide)=>{let r=checks.rows.length+6;checks.rows.push([label,'CHECK',guide]);checks.formulas['B'+r]='IFERROR('+formula+',"ERROR")';};
const fixedCount=/^(Years|Months|Useful life years|Desired sample size|Sensitivity step \(%\))$/i;
const isRate=/\(%\)|percentage/i,statutory=/applicable|verified|contribution rate|tax rate/i;
let scenario={name:'Scenario',role:'scenario',headers:['Select scenario','Case'],rows:[['Active scenario','Base'],['Instructions','Enter your own Base, Best and Worst assumptions. Cases initially match. Rates remain unchanged.']],validations:[{type:'list',ref:'B6',f1:'"Base,Best,Worst"'}],editable:['B6']};
for(let [label,value] of ass.rows){let id=refs.length;if(isRate.test(label)&&!/growth|margin|realisation|serviceable share|obtainable share|conversion|same-month collections|equity weight|stock consideration|allowance \(%\)|sensitivity step/i.test(label)){let row=rates.rows.length+6;rates.rows.push([label,value,'','']);rates.editable.push('B'+row,'C'+row,'D'+row);(rates.dates??=[]).push('C'+row);let min=/growth|elasticity/i.test(label)?-99.99:0;let max=/growth|elasticity|rate of return/i.test(label)?10000:100;rates.validations.push({type:'decimal',ref:'B'+row,f1:min,f2:max},{type:'date',ref:'C'+row,f1:'DATE(1900,1,1)',f2:'DATE(2100,12,31)'});refs.push("'Rates'!B"+row);addCheck(label,'IF(AND(ISNUMBER('+refs[id]+'),'+refs[id]+'>='+min+','+refs[id]+'<='+max+'),"OK","ERROR")','Enter a percentage within its permitted range.');if(statutory.test(label)&&/Tax|Payroll|VAT|Withholding|Corporate/i.test(model))addCheck(label+' verification','IF(AND(ISNUMBER(Rates!C'+row+'),Rates!C'+row+'>=DATE(1900,1,1),Rates!C'+row+'<=DATE(2100,12,31),LEN(TRIM(Rates!D'+row+'))>0),"OK","ERROR")','Enter verified effective date and source before relying on this workbook.')}else{let row=inputs.rows.length+6;let fix=fixedCount.test(label);inputs.rows.push([label,value,value,value,value]);refs.push("'Inputs'!E"+row);inputs.formulas['E'+row]='IF(Scenario!B6="Best",IF(ISNUMBER(C'+row+'),C'+row+',NA()),IF(Scenario!B6="Worst",IF(ISNUMBER(D'+row+'),D'+row+',NA()),IF(ISNUMBER(B'+row+'),B'+row+',NA())))';if(!fix){inputs.editable.push('B'+row,'C'+row,'D'+row);let min=/growth|margin/i.test(label)?-99.99:/profit|net income|net debt|opening cash|baseline|elasticity/i.test(label)?-1e15:0;let max=isRate.test(label)&&!/growth/i.test(label)?100:1e15;inputs.validations.push({type:/\b(units|shares|customers|headcount|population|sample|item|rooms|students|visits)\b/i.test(label)&&!/price|cost|per|revenue|sales/i.test(label)?'whole':'decimal',ref:'B'+row+':D'+row,f1:min,f2:max});addCheck(label,'IF(AND(ISNUMBER('+refs[id]+'),'+refs[id]+'>='+min+','+refs[id]+'<='+max+'),"OK","ERROR")','Enter a valid numeric assumption.')}else addCheck(label,'IF(AND('+refs[id]+'='+Number(value)+',ISNUMBER('+refs[id]+')),"OK","ERROR")','Schedule length fixed at export; rebuild the model to change it.')}}
if(!rates.rows.length){rates.rows.push(['No rate inputs for this model','','','']);}
let calc={...results,name:'Calc',role:'calc',formulas:formulaGrid(model,results.rows,refs)};
let out={...results,name:'Results',role:'results',formulas:{}};for(let address of Object.keys(calc.formulas))out.formulas[address]="'Calc'!"+address;
let last=results.rows.length+5, end=letters(results.headers.length-1);addCheck('Scenario selection','IF(OR(Scenario!B6="Base",Scenario!B6="Best",Scenario!B6="Worst"),"OK","ERROR")','Select a valid case.');addCheck('Calculation integrity','IF(SUMPRODUCT(--ISERROR(Calc!A6:'+end+last+'))=0,"OK","ERROR")','Correct invalid inputs or formula errors.');
if(model==='Manufacturing cost and yield')addCheck('Rejected units less than production','IF(AND('+refs[4]+'>=0,'+refs[4]+'<'+refs[3]+'),"OK","ERROR")','Rejected units must be below production.');if(model==='Hotel occupancy and revenue')addCheck('Room nights within capacity','IF('+refs[2]+'<='+refs[0]+'*'+refs[1]+',"OK","ERROR")','Check occupancy data.');if(model==='Depreciation schedule')addCheck('Residual value within asset cost','IF(AND('+refs[1]+'>=0,'+refs[1]+'<='+refs[0]+'),"OK","ERROR")','Residual value cannot exceed cost.');if(model==='Bank reconciliation')addCheck('Reconciliation difference','IF(ABS(Calc!B8)<0.01,"OK","ERROR")','Adjusted balances must agree.');
if(model==='Three statement model')addCheck('Balance sheet check','IF(MAX(ABS(MAX(Calc!R6:R'+last+')),ABS(MIN(Calc!R6:R'+last+')))<0.01,"OK","ERROR")','Assets must equal debt plus equity.');
if(model==='DCF valuation'){let w=last-4;addCheck('Terminal growth below WACC','IF(Calc!B'+w+'>'+refs[10]+',"OK","ERROR")','WACC must exceed terminal growth.')}
if(model==='Tender weighted evaluation')addCheck('Weights total 100%','IF(ABS('+refs[0]+'+'+refs[1]+'-100)<0.000001,"OK","ERROR")','Enter approved weights.');
if(model==='Mobile money reconciliation')addCheck('Closing balances agree','IF(AND(ABS(Calc!B8)<0.01,ABS(Calc!B11)<0.01),"OK","ERROR")','Investigate discrepancies.');
return {sheets:[scenario,inputs,rates,calc,out,checks],statusFormula:'IF(COUNTIF(Checks!B6:B'+(checks.rows.length+5)+',"ERROR")+COUNTIF(Checks!B6:B'+(checks.rows.length+5)+',"CHECK")=0,"OK","ERROR")'}
}
