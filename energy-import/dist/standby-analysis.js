function standbyDateParts(cell,date1904=false){
 if(!cell||cell.v===undefined)return null;const v=cell.v;
 if(typeof v==='number'&&v>=1){const d=XLSX.SSF.parse_date_code(v,{date1904});return d?{y:d.y,m:d.m,d:d.d,h:d.H,min:d.M,s:d.S+(d.u||0),hasTime:v%1!==0||/[hs]/i.test(cell.z||'')}:null}
 const t=String(v).trim(),m=t.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:[ T]+(\d{1,2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?)?/);if(!m)return null;return{y:+m[1],m:+m[2],d:+m[3],h:+(m[4]||0),min:+(m[5]||0),s:+(m[6]||0),hasTime:m[4]!==undefined}
}
function standbyClock(cell){if(!cell)return null;if(typeof cell.v==='number'&&cell.v>=0&&cell.v<1)return cell.v*86400;const m=String(cell.v??'').trim().match(/^(\d{1,2}):(\d{2})(?::(\d{2}(?:\.\d+)?))?$/);if(!m||+m[1]>23||+m[2]>59||+(m[3]||0)>=60)return null;return +m[1]*3600 + +m[2]*60 + +(m[3]||0)}
function standbyDateText(p){return p?[p.y,String(p.m).padStart(2,'0'),String(p.d).padStart(2,'0')].join('-'):'—'}
function standbyTimeText(ms){const d=new Date(ms);return[d.getUTCHours(),d.getUTCMinutes(),d.getUTCSeconds()].map(n=>String(n).padStart(2,'0')).join(':')}
function standbyMetric(value,ref='',digits=null){if(!Number.isFinite(value))return{ref:'',value:null,text:'—',mode:'computed'};const text=digits===null?String(value):value.toFixed(digits);return{ref,mode:'computed',value,displayValue:digits===null?value:Number(text),text,format:digits===null?undefined:'0.'+'0'.repeat(digits)}}
function standbyNumeric(value){if(typeof value==='number')return Number.isFinite(value)?value:null;const text=String(value??'').trim().replace(/,/g,'');if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$/.test(text))return null;const number=Number(text);return Number.isFinite(number)?number:null}

function analyzeStandby(sheet,book,instrumentVoltageRange=null,instrumentCurrentRange=null,system='WT1',selectedVoltage=115){
 const fixed={ref:'',mode:'fixed',value:'00:10',text:'00:10'},empty={ref:'',value:null,text:'—',mode:'computed'};
 const out={duration:fixed,date:{...empty},power:{...empty},note:{...empty},cfMin:{...empty},cfMax:{...empty},thd:{...empty},cf:{...empty},pf:{...empty},mcr:{...empty},uncertainty:{...empty},upc:{...empty},uma:{...empty},upcMeasured:{...empty},judgment:{...empty}};
 const date1904=!!book?.Workbook?.WBProps?.date1904,all=Object.entries(sheet||{}).filter(([a,c])=>/^[A-Z]+[1-9]\d*$/.test(a)&&c?.v!==undefined),header=v=>String(v??'').trim().toLowerCase().replace(/[:：]$/,'').replace(/\s+/g,'');
 const dates=all.filter(([,c])=>['date','testdate','測試日期'].includes(header(c.v)));let metadata=null,dateSource='';
 for(const [addr]of dates){const pos=XLSX.utils.decode_cell(addr);for(const a of [XLSX.utils.encode_cell({r:pos.r+1,c:pos.c}),XLSX.utils.encode_cell({r:pos.r,c:pos.c+1})]){const p=standbyDateParts(sheet[a],date1904);if(p){metadata=p;dateSource=a;break}}if(metadata)break}
 if(metadata)out.date={ref:dateSource,mode:'computed',value:standbyDateText(metadata),text:standbyDateText(metadata)};
 const prefix=String(system||'WT1').trim().toLowerCase(),findAllHeader=names=>all.find(([,c])=>names.includes(header(c.v))),powerHeader=findAllHeader([prefix+':p-1']),mathHeader=findAllHeader([prefix+':math']),thdHeader=findAllHeader([prefix+':uthd-1']),pfHeader=findAllHeader([prefix+':pf-1']),voltageHeader=findAllHeader([prefix+':u-1']),currentHeader=findAllHeader([prefix+':i-1',prefix+':a-1',prefix+':current-1']);
 if(!powerHeader&&!mathHeader&&!thdHeader){out.available=false;out.warning='找不到 '+String(system).toUpperCase()+':P-1 或 '+String(system).toUpperCase()+':MATH 欄位，尚無法計算。';return out}out.available=true;out.system=String(system).toUpperCase();
 const hp=XLSX.utils.decode_cell((powerHeader||mathHeader||thdHeader)[0]),colOf=h=>h?XLSX.utils.decode_cell(h[0]).c:null,powerCol=colOf(powerHeader),mathCol=colOf(mathHeader),thdCol=colOf(thdHeader),pfCol=colOf(pfHeader),voltageCol=colOf(voltageHeader),currentCol=colOf(currentHeader),rowHeaders=all.filter(([a])=>XLSX.utils.decode_cell(a).r===hp.r),findHeader=names=>rowHeaders.find(([,c])=>names.includes(header(c.v))),dateHeader=findHeader(['date','日期','testdate','測試日期']),timeHeader=findHeader(['time','時間','timestamp','datetime','date/time','dateandtime','日期時間']),dateCol=colOf(dateHeader),timeCol=colOf(timeHeader);
 if(timeCol===null&&dateCol===null){out.warning='找不到 Time 或含時間的 Date 欄位，尚無法判定 10 分鐘範圍。';return out}
 const relevant=[hp.c,mathCol,thdCol,pfCol,voltageCol,currentCol,timeCol,dateCol].filter(c=>c!==null),dataRows=[...new Set(all.filter(([a])=>relevant.includes(XLSX.utils.decode_cell(a).c)).map(([a])=>XLSX.utils.decode_cell(a).r))].filter(r=>r>hp.r).sort((a,b)=>a-b);
 let start=null,previous=null,dayOffset=0,count=0,sum=0,cfCount=0,cfMin=Infinity,cfMax=-Infinity,cfMinRef='',cfMaxRef='',thdMax=-Infinity,thdRef='',pfMax=-Infinity,pfRef='',maxVoltage=-Infinity,maxCurrent=-Infinity;const used=[];
 const numericAt=(r,c)=>{if(c===null)return{ref:'',value:null};const ref=XLSX.utils.encode_cell({r,c}),cell=sheet[ref],value=cell?.t==='e'?null:standbyNumeric(cell?.v);return{ref,value}};
 for(const r of dataRows){
  const dateRef=dateCol===null?null:XLSX.utils.encode_cell({r,c:dateCol}),timeRef=timeCol===null?null:XLSX.utils.encode_cell({r,c:timeCol}),date=standbyDateParts(sheet[dateRef],date1904),timeDate=standbyDateParts(sheet[timeRef],date1904);let base=date||timeDate||metadata,clock=timeCol!==null?standbyClock(sheet[timeRef]):null;
  if(clock===null&&timeDate?.hasTime)clock=timeDate.h*3600+timeDate.min*60+timeDate.s;if(clock===null&&date?.hasTime)clock=date.h*3600+date.min*60+date.s;if(clock===null)continue;let timestamp=base?Date.UTC(base.y,base.m-1,base.d)+Math.round(clock*1000):Math.round(clock*1000);
  if(!date&&!timeDate){if(previous!==null&&timestamp+dayOffset<previous-12*3600000)dayOffset+=86400000;timestamp+=dayOffset}previous=timestamp;
  if(start===null){start=timestamp;if(base)out.date={ref:date?dateRef:dateSource||timeRef,mode:'computed',value:standbyDateText(base),text:standbyDateText(base)}}
  const delta=timestamp-start;if(delta<0||delta>600000)continue;
  const thd=numericAt(r,thdCol),math=numericAt(r,mathCol),pf=numericAt(r,pfCol),voltage=numericAt(r,voltageCol),current=numericAt(r,currentCol),power=numericAt(r,powerCol);
  if(thd.value!==null&&thd.value>thdMax){thdMax=thd.value;thdRef=thd.ref}
  if(math.value!==null){cfCount++;if(math.value<cfMin){cfMin=math.value;cfMinRef=math.ref}if(math.value>cfMax){cfMax=math.value;cfMaxRef=math.ref}}
  if(pf.value!==null&&pf.value>pfMax){pfMax=pf.value;pfRef=pf.ref}if(voltage.value!==null)maxVoltage=Math.max(maxVoltage,Math.abs(voltage.value));if(current.value!==null)maxCurrent=Math.max(maxCurrent,Math.abs(current.value));
  if(power.value!==null){sum+=power.value;count++;used.push(power.ref)}
 }
 out.uncertaintyInputs={maxVoltage,maxCurrent,rangeV:chargeNumeric(instrumentVoltageRange),rangeI:chargeNumeric(instrumentCurrentRange)};if(thdRef)out.thd=standbyMetric(thdMax,thdRef);
 if(cfCount){out.cfMin={...standbyMetric(cfMin,cfMinRef),displayValue:standbyCfRound(cfMin,'up'),text:standbyCfRound(cfMin,'up').toFixed(2),format:'0.00'};out.cfMax={...standbyMetric(cfMax,cfMaxRef),displayValue:standbyCfRound(cfMax,'truncate'),text:standbyCfRound(cfMax,'truncate').toFixed(2),format:'0.00'};out.cfCount=cfCount;out.cf=standbyMetric(cfMax,cfMaxRef)}
 if(pfRef)out.pf=standbyMetric(pfMax,pfRef);
 if(start!==null){const note='Start time: '+standbyTimeText(start)+'; End time: '+standbyTimeText(start+600000);out.note={ref:'',mode:'computed',value:note,text:note}}
 let mean=null;if(count){mean=Math.abs(sum/count);out.power={ref:used[0]+':'+used.at(-1),mode:'computed',value:mean,displayValue:Number(mean.toFixed(5)),text:mean.toFixed(5),format:'0.00000'};out.count=count}else out.warning='10 分鐘範圍內沒有可計算的 '+String(system).toUpperCase()+':P-1 數值。';
 if(Number.isFinite(cfMax)&&Number.isFinite(pfMax)&&pfMax!==0){const mcr=cfMax/pfMax,rangeV=chargeNumeric(instrumentVoltageRange),rangeI=chargeNumeric(instrumentCurrentRange);out.mcr=standbyMetric(mcr);if(selectedVoltage===115){const upc=.02*(1+.08*(mcr-10)),uncertainty=mean!==null&&rangeV>0&&rangeI>0&&maxVoltage>0&&maxCurrent>0&&Math.abs(pfMax)<=1?mean*(.1+.05*((rangeV*rangeI)/(maxVoltage*maxCurrent))+Math.tan(Math.acos(pfMax))*.1)*.01:null;out.uncertainty=standbyMetric(uncertainty);out.upc=standbyMetric(upc);out.uma=standbyMetric(.02);out.upcMeasured=standbyMetric(mean===null?NaN:upc*mean)}else if(mean!==null&&rangeV>0&&rangeI>0&&maxVoltage>0&&Math.abs(pfMax)<=1){const safeMaxCurrent=Math.max(.00001,Number.isFinite(maxCurrent)?maxCurrent:0),uma=mean*(.1+.05*((rangeV*rangeI)/(maxVoltage*safeMaxCurrent))+Math.tan(Math.acos(pfMax))*.1)*.01;out.uncertainty=standbyMetric(uma);out.uma=standbyMetric(uma)}out.judgment={ref:'',mode:'computed',value:mcr>10?'Ue < Uma':'Uma ≤ 0.02',text:mcr>10?'Ue < Uma':'Uma ≤ 0.02'}}
 if(start===null)out.warning='未找到有效的資料時間，尚無法計算 10 分鐘平均值。';return out
}
function standbyCfRound(value,mode){const scaled=value*100,nearest=Math.round(scaled),stable=Math.abs(scaled-nearest)<=Number.EPSILON*Math.max(1,Math.abs(scaled))*4?nearest:scaled;return(mode==='up'?Math.ceil(stable):Math.trunc(stable))/100}
