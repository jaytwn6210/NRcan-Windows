// Read the 04 measurement sources directly from the selected Word report.
const calculatorSections={
 discharge:'batterydischargeenergytestcontd',
 charge:'chargemodeandbatterymaintenancemodecontd',
 standby:'standbynobatterymodeenergyconsumption'
};
const calculatorRows={
 eb:{section:'discharge',match:/^batterydischargeenergyebwh$/},
 e24:{section:'charge',match:/^24hourchargeandmaintenanceenergye24wh$/},
 pm:{section:'charge',match:/^4hourmaintenancemodeaveragepowerpmw$/},
 psb:{section:'standby',match:/^standbynobatterymodepowerpsbw$/}
};
function calculatorDefaults(){return{eb:['--','--','--'],e24:['--','--','--'],pm:['--','--','--'],psb:['--','--','--'],duration:['24','24','24'],off:['--','--','--'],found:{}}}
function calculatorWordSections(xml,nodes){
 const headings=nodes.filter(node=>node.name==='w:p').map(node=>({node,text:wordNodeText(xml,node),normal:wordNormalize(wordNodeText(xml,node))})).filter(item=>/^(?:batterydischargeenergytest|chargemodeandbatterymaintenancemode|standbynobatterymodeenergyconsumption)(?:contd)?$|^worksheet$/.test(item.normal));
 return Object.entries(calculatorSections).flatMap(([id,title])=>headings.filter(item=>item.normal===title).map(item=>({id,start:item.node.end,end:headings.find(next=>next.node.start>=item.node.end)?.node.start??xml.length})));
}
function calculatorTableSamples(xml,rows,targetRow){
 const targetIndex=rows.indexOf(targetRow);
 for(let rowIndex=targetIndex-1;rowIndex>=Math.max(0,targetIndex-20);rowIndex--){
  const cells=rows[rowIndex].children.filter(node=>node.name==='w:tc'),columns={};
  for(let column=0;column<cells.length;column++){const match=wordNormalize(wordNodeText(xml,cells[column])).match(/^sample([123])$/);if(match)columns[Number(match[1])]=column}
  if([1,2,3].every(sample=>Object.prototype.hasOwnProperty.call(columns,sample)))return columns;
 }
 return null;
}
function calculatorExtractWord(xml,nodes){
 const result=calculatorDefaults(),sections=calculatorWordSections(xml,nodes),tables=nodes.filter(node=>node.name==='w:tbl');
 for(const [id,rule]of Object.entries(calculatorRows)){
  const matches=[];
  for(const section of sections.filter(item=>item.id===rule.section))for(const table of tables.filter(item=>item.start>=section.start&&item.end<=section.end)){
   const rows=table.children.filter(node=>node.name==='w:tr');
   for(const row of rows){const cells=row.children.filter(node=>node.name==='w:tc');if(!cells.length||!rule.match.test(wordNormalize(wordNodeText(xml,cells[0]))))continue;const columns=calculatorTableSamples(xml,rows,row);if(!columns)continue;matches.push({cells,columns,position:table.start})}
  }
  if(matches.length===1){const match=matches[0];result[id]=[1,2,3].map(sample=>wordNodeText(xml,match.cells[match.columns[sample]]).trim()||'--');result.found[id]=match.position}
 }
 return result;
}
function readCalculatorDocx(bytes){
 if(!globalThis.XLSX||!globalThis.wordXmlTree)throw Error('library');
 if(bytes[0]!==0x50||bytes[1]!==0x4b)throw Error('invalid-docx');
 let zip;try{zip=XLSX.CFB.read(bytes,{type:'array'})}catch{throw Error('invalid-docx')}
 const index=zip.FullPaths.findIndex(path=>path==='Root Entry/word/document.xml');if(index<0)throw Error('invalid-docx');
 let xml;try{xml=new TextDecoder('utf-8',{fatal:true}).decode(zip.FileIndex[index].content)}catch{throw Error('invalid-docx')}
 const nodes=wordXmlTree(xml),values=calculatorExtractWord(xml,nodes);
 if(Object.keys(values.found).length!==4)throw Error('calculator-sections');
 return{kind:'calculator-docx',values};
}
function analyzeCalculatorWorkbook(document){return document?.kind==='calculator-docx'?document.values:calculatorDefaults()}
function calculatorNumeric(value){const text=String(value??'').trim().replace(/,/g,'');return text!==''&&Number.isFinite(Number(text))?Number(text):null}
function calculatorDecimalPlaces(value){const match=String(value??'').trim().match(/\.(\d+)/);return match?match[1].length:0}
function calculatorFormatNumber(value,places){return Number.isFinite(value)?value.toFixed(Math.min(12,Math.max(0,places))):'--'}
function calculatorAverage(values){const numbers=values.map(calculatorNumeric).filter(value=>value!==null);if(!numbers.length)return'--';return calculatorFormatNumber(numbers.reduce((sum,value)=>sum+value,0)/numbers.length,Math.max(...values.map(calculatorDecimalPlaces)))}
function calculatorSum(first,second){const a=calculatorNumeric(first),b=calculatorNumeric(second);return a===null||b===null?'--':calculatorFormatNumber(a+b,Math.max(calculatorDecimalPlaces(first),calculatorDecimalPlaces(second)))}
function calculatorDecimalParts(value){const match=String(value).match(/^(-?)(\d+)(?:\.(\d+))?(?:e([+-]?\d+))?$/i);return match?{units:BigInt(match[1]+match[2]+(match[3]||'')),scale:(match[3]||'').length-Number(match[4]||0)}:null}
function calculatorRoundFraction(units,scale,divisor,digits){const shift=digits-scale,numerator=units*10n**BigInt(Math.max(shift,0)),denominator=BigInt(divisor)*10n**BigInt(Math.max(-shift,0)),absolute=numerator<0n?-numerator:numerator;let rounded=absolute/denominator;if((absolute%denominator)*2n>=denominator)rounded++;const padded=rounded.toString().padStart(digits+1,'0'),fixed=digits?padded.slice(0,-digits)+'.'+padded.slice(-digits):padded;return numerator<0n&&rounded!==0n?'-'+fixed:fixed}
function calculatorRoundedText(value,digits){if(!Number.isFinite(value))return'--';const parts=calculatorDecimalParts(value);return parts?calculatorRoundFraction(parts.units,parts.scale,1,digits):'--'}
function calculatorRoundedNumber(value,digits){const text=calculatorRoundedText(value,digits);return text==='--'?null:Number(text)}
function calculatorRoundedAverage(values,digits){const parts=values.map(calculatorNumeric).filter(value=>value!==null).map(calculatorDecimalParts);if(!parts.length)return'--';const scale=Math.max(...parts.map(part=>part.scale)),sum=parts.reduce((total,part)=>total+part.units*10n**BigInt(scale-part.scale),0n);return calculatorRoundFraction(sum,scale,parts.length,digits)}
function calculatorBackendSamples(values){const digits={eb:3,e24:3,pm:calculatorBackendPmPrecision(),psb:5};return{...values,...Object.fromEntries(Object.entries(digits).map(([field,places])=>[field,(values[field]||[]).map(value=>{const number=calculatorNumeric(value);return number===null?'--':calculatorRoundedText(number,places)})]))}}
function calculatorPageSamples(values){const digits=calculatorCustomerPrecision();return{...values,...Object.fromEntries(['pm','psb'].map(field=>[field,(values[field]||[]).map(value=>{const number=calculatorNumeric(value);return number===null?'--':calculatorRoundedText(number,digits)})]))}}
function calculatorDerivedValues(values){return{combined:[0,1,2].map(index=>calculatorSum(values.pm[index],values.psb[index])),durationFactor:['1.90','1.90','1.90'],averages:{pm:calculatorRoundedAverage(values.pm,3),psb:calculatorRoundedAverage(values.psb,4),off:'--',eb:calculatorRoundedAverage(values.eb,3),e24:calculatorRoundedAverage(values.e24,3),duration:'24'}}}
function formatCalculatorPrecisionInput(input){const number=calculatorNumeric(input.value);if(number===null)return;input.value=calculatorRoundedText(number,Number(input.dataset.calculatorPrecision))}
function setBackendValue(control,value){if(!control)return;if('value'in control)control.value=value;else control.textContent=value}
const calculatorUsageProfiles={2:{activeMaintenance:'7.82',standby:'5.29',off:'--',charge:'0.54'},3:{activeMaintenance:'6.42',standby:'0.30',off:'--',charge:'0.10'},4:{activeMaintenance:'16.84',standby:'0.91',off:'--',charge:'0.50'},5:{activeMaintenance:'6.52',standby:'1.16',off:'--',charge:'0.11'},6:{activeMaintenance:'17.15',standby:'6.85',off:'--',charge:'0.34'}};
function calculatorMeanNumber(values){const numbers=(values||[]).map(calculatorNumeric).filter(value=>value!==null);return numbers.length?numbers.reduce((sum,value)=>sum+value,0)/numbers.length:null}
function calculatorProductClass(capacity,voltage){if(capacity===null||voltage===null)return null;if(capacity<100&&voltage<4)return 2;if(capacity<100&&voltage>=4&&voltage<=10)return 3;if(capacity<100&&voltage>10)return 4;return voltage<20?5:6}
function calculatorUsageProfile(values,batteryVoltage){const capacity=calculatorRoundedNumber(calculatorMeanNumber(values.eb),3),voltage=calculatorNumeric(batteryVoltage),productClass=calculatorProductClass(capacity,voltage),profile=calculatorUsageProfiles[productClass],sampleQuantity=(values.eb||[]).filter(value=>calculatorNumeric(value)!==null).length,confidence={2:'12.71',3:'4.303',4:'3.182'}[sampleQuantity]??'—';if(!profile)return{productClass:'—',activeMaintenance:'—',standby:'—',off:'—',charge:'—',durationFactor:'—',confidence,sampleQuantity};return{productClass:String(productClass),...profile,durationFactor:calculatorFormatNumber(19*Number(profile.charge),2),confidence,sampleQuantity}}
function calculatorUecSamples(values,usage){const duration=24,charge=calculatorNumeric(usage.charge),active=calculatorNumeric(usage.activeMaintenance),standby=calculatorNumeric(usage.standby);if(charge===null||active===null||standby===null||duration<=5)return{i:[],ii:[]};const samples=[0,1,2].map(index=>{const eb=calculatorNumeric(values.eb?.[index]),e24=calculatorNumeric(values.e24?.[index]),pm=calculatorNumeric(values.pm?.[index]),psb=calculatorNumeric(values.psb?.[index]);return[eb,e24,pm,psb].some(value=>value===null)?null:{eb,e24,pm,psb}});return{i:samples.map(sample=>sample===null?null:365*(((charge*(sample.e24-(5*sample.pm)-sample.eb))*(24/duration))+(sample.pm*(active-((duration-5)*charge)))+(sample.psb*standby))/1000),ii:samples.map(sample=>sample===null?null:365*(((charge*(sample.e24-(5*sample.pm)-sample.eb))*(24/(duration-5)))+(sample.psb*standby))/1000)}}
function calculatorSamplingValues(samples,confidence){const numbers=samples.filter(Number.isFinite),factor=calculatorNumeric(confidence);if(!numbers.length||factor===null)return null;const mean=numbers.reduce((sum,value)=>sum+value,0)/numbers.length,stdev=numbers.length>1?Math.sqrt(numbers.reduce((sum,value)=>sum+((value-mean)**2),0)/(numbers.length-1)):0,ucl=mean+(factor*stdev/Math.sqrt(numbers.length)),ucl105=ucl/1.05;return{confidence,mean,stdev,ucl,ucl105,higher:Math.max(mean,ucl105),sampleMaximum:Math.max(...numbers)}}
function calculatorEquationMean(samples,sampleQuantity){if(sampleQuantity!==2&&sampleQuantity!==3)return null;const selected=(samples||[]).slice(0,sampleQuantity);return selected.length===sampleQuantity&&selected.every(Number.isFinite)?selected.reduce((sum,value)=>sum+value,0)/sampleQuantity:null}
function calculatorMaximumEnergy(productClass,averageEb){if(!Number.isFinite(productClass)||!Number.isFinite(averageEb))return null;if(productClass===2)return.144*averageEb+2.95;if(productClass===3&&averageEb<10)return 1.42;if(productClass===3)return.0255*averageEb+1.16;if(productClass===4)return.11*averageEb+3.18;if(productClass===5)return.0257*averageEb+.815;if(productClass===6)return.0778*averageEb+2.4;if(productClass===7)return.0502*averageEb+4.53;return null}
function calculatorVerdict(higher,represented,maximum){return[higher,represented,maximum].every(Number.isFinite)?(maximum>=represented&&represented>=higher?'PASS':'FAIL'):''}
function calculatorRepresentedAlerts(higher,represented,maximum){const ready=[higher,represented,maximum].every(Number.isFinite);return{higher:ready&&higher>represented,represented:ready&&(represented<higher||represented>maximum),maximum:ready&&maximum<represented}}
function calculatorCustomerPrecision(){return testSettings.customer==='other'?5:4}
function calculatorBackendPmPrecision(){return testSettings.customer==='asus'?3:5}
function calculatorUecPrecision(){return testSettings.customer==='asus'?3:9}
function calculatorBackendCustomerPrecision(){return testSettings.customer==='other'?9:3}
function calculatorBackendSamplingPrecision(){return 9}
function calculatorBackendChain(values,batteryVoltage){
 const samples=calculatorBackendSamples(values),digits={eb:3,e24:3,pm:calculatorBackendPmPrecision(),psb:5};
 const averages=Object.fromEntries(Object.keys(digits).map(field=>[field,calculatorRoundedAverage(samples[field],digits[field])]));
 const voltage=calculatorRoundedNumber(calculatorNumeric(batteryVoltage),2),usage=calculatorUsageProfile(samples,voltage);
 const durationFactor=calculatorNumeric(usage.durationFactor),activeMaintenance=calculatorNumeric(usage.activeMaintenance);
 const activeEquation=durationFactor!==null&&activeMaintenance!==null?(durationFactor<=activeMaintenance?'i':'ii'):null;
 const uecByEquation=calculatorUecSamples(samples,usage);
 const activeSamples=uecByEquation[activeEquation]??[],sampling=calculatorSamplingValues(activeSamples,usage.confidence);
 const maximumEnergy=calculatorMaximumEnergy(calculatorNumeric(usage.productClass),calculatorNumeric(averages.eb));
 const represented={higher:sampling?.higher,represented:sampling?.sampleMaximum,maximum:maximumEnergy};
 return{samples,averages,voltage,usage,activeEquation,uecByEquation,activeSamples,sampling,maximumEnergy,represented};
}
function calculatorBackendLinkedValues(values,batteryVoltage){const chain=calculatorBackendChain(values,batteryVoltage);return{mean:chain.sampling?.mean,ucl105:chain.sampling?.ucl105,higher:chain.represented.higher,represented:chain.represented.represented,maximum:chain.represented.maximum,uecSamples:chain.activeSamples}}
function calculatorDurationMissing(values,index){return calculatorNumeric(values.e24?.[index])===null||calculatorNumeric(values.pm?.[index])===null}
function calculatorDurationFactorMissing(values,linked,index){return calculatorNumeric(values.duration?.[index])===null||!Number.isFinite(linked.uecSamples[index])}
function calculatorUncertainty(values,index){return index===2&&calculatorNumeric(values.off?.[index])===null?'--':'*'}
function renderBackendResults(){
 const host=$('backend-workspace');if(!host)return;
 const chain=calculatorBackendChain(analyzeCalculatorWorkbook(state.calculator.book),state.calculator.batteryVoltage);
 const {samples,averages,voltage,usage,activeEquation,uecByEquation,sampling,represented}=chain;
 for(const control of host.querySelectorAll('[data-backend-field][data-sample]')){
  const field=control.dataset.backendField,index=Number(control.dataset.sample)-1,value=samples[field]?.[index];
  setBackendValue(control,value&&value!=='--'?value:'—');
 }
 for(const field of ['eb','e24','pm','psb'])setBackendValue(host.querySelector('[data-backend-average="'+field+'"]'),averages[field]==='--'?'—':averages[field]);
 setBackendValue(host.querySelector('[data-backend-summary="battery-voltage"]'),voltage===null?'—':calculatorRoundedText(voltage,2));
 setBackendValue(host.querySelector('[data-backend-summary="duration"]'),state.calculator.book?'24':'—');
 setBackendValue(host.querySelector('[data-backend-summary="sample-quantity"]'),usage.sampleQuantity?String(usage.sampleQuantity):'—');
 setBackendValue(host.querySelector('[data-backend-summary="battery-capacity"]'),averages.eb==='--'?'—':averages.eb);
 for(const control of host.querySelectorAll('[data-backend-profile]'))setBackendValue(control,usage[control.dataset.backendProfile]??'—');
 for(const control of host.querySelectorAll('[data-backend-output="duration-factor"]'))setBackendValue(control,usage.durationFactor);
 for(const control of host.querySelectorAll('[data-backend-uec][data-sample]')){
  const value=uecByEquation[control.dataset.backendUec]?.[Number(control.dataset.sample)-1];
  setBackendValue(control,control.dataset.backendUec!==activeEquation?'--':Number.isFinite(value)?calculatorRoundedText(value,9):'--');
 }
 for(const control of host.querySelectorAll('[data-backend-sampling][data-equation]')){
  const key=control.dataset.backendSampling,equation=control.dataset.equation;
  if(key==='mean'&&equation==='ii'){
   const value=calculatorEquationMean(uecByEquation.ii,usage.sampleQuantity);
   setBackendValue(control,Number.isFinite(value)?calculatorRoundedText(value,calculatorBackendSamplingPrecision('mean')):'—');continue;
  }
  if(equation!==activeEquation){setBackendValue(control,'--');continue}
  if(key==='confidence'){const value=calculatorNumeric(sampling?.confidence);setBackendValue(control,value===null?'—':calculatorRoundedText(value,9));continue}
  const value=key==='maximum'?chain.maximumEnergy:sampling?.[key];
  setBackendValue(control,Number.isFinite(value)?calculatorRoundedText(value,calculatorBackendSamplingPrecision(key)):'—');
 }
 const alerts=calculatorRepresentedAlerts(represented.higher,represented.represented,represented.maximum);
 for(const control of host.querySelectorAll('[data-backend-represented]')){
  const key=control.dataset.backendRepresented,value=represented[key];
  setBackendValue(control,Number.isFinite(value)?calculatorRoundedText(value,calculatorBackendSamplingPrecision()):'—');
  control.parentElement?.classList.toggle('backend-value-alert',alerts[key]);
 }
 const verdict=calculatorVerdict(represented.higher,represented.represented,represented.maximum),cell=host.querySelector('.backend-verdict-cell');
 if(cell){cell.textContent=verdict;cell.classList.toggle('pass',verdict==='PASS');cell.classList.toggle('fail',verdict==='FAIL')}
 host.dataset.imported=String(!!state.calculator.book);
}
function renderCalculatorResults(){const host=$('calculator-workspace');if(!host)return;const values=analyzeCalculatorWorkbook(state.calculator.book),derived=calculatorDerivedValues(calculatorPageSamples(values)),usage=calculatorBackendChain(values,state.calculator.batteryVoltage).usage,customerDigits=calculatorCustomerPrecision(),linked=calculatorBackendLinkedValues(values,state.calculator.batteryVoltage);for(const input of host.querySelectorAll('[data-calculator-profile]'))input.value=usage[input.dataset.calculatorProfile]??'—';for(const input of host.querySelectorAll('[data-calculator-field][data-sample]')){const field=input.dataset.calculatorField,sample=Number(input.dataset.sample),index=sample-1,rawValue=values[field]?.[index],number=calculatorNumeric(rawValue),durationMissing=field==='duration'&&calculatorDurationMissing(values,index);input.value=durationMissing?'--':(field==='pm'||field==='psb')&&number!==null?calculatorRoundedText(number,customerDigits):(rawValue??'--')}for(const input of host.querySelectorAll('[data-calculator-uncertainty][data-sample]')){const index=Number(input.dataset.sample)-1;input.value=calculatorUncertainty(values,index)}for(const input of host.querySelectorAll('[data-calculator-output][data-sample]')){const output=input.dataset.calculatorOutput,index=Number(input.dataset.sample)-1,value=output==='combined'?derived.combined[index]:usage.durationFactor,number=calculatorNumeric(value),durationFactorMissing=output==='duration-factor'&&calculatorDurationFactorMissing(values,linked,index);input.value=durationFactorMissing?'--':output==='combined'&&number!==null?calculatorRoundedText(number,customerDigits):(value??'--')}for(const input of host.querySelectorAll('[data-calculator-average]'))input.value=derived.averages[input.dataset.calculatorAverage]??'--';for(const input of host.querySelectorAll('[data-calculator-backend]')){const value=linked[input.dataset.calculatorBackend];input.value=Number.isFinite(value)?calculatorRoundedText(value,3):'--'}for(const input of host.querySelectorAll('[data-calculator-uec-sample]')){const value=linked.uecSamples[Number(input.dataset.calculatorUecSample)-1];input.value=Number.isFinite(value)?calculatorRoundedText(value,calculatorUecPrecision()):'--'}for(const input of host.querySelectorAll('[data-calculator-precision]'))if(!input.dataset.precisionReady){input.dataset.precisionReady='true';input.addEventListener('change',()=>formatCalculatorPrecisionInput(input));input.addEventListener('blur',()=>formatCalculatorPrecisionInput(input))}host.dataset.imported=String(!!state.calculator.book);renderBackendResults()}
