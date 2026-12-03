const chargeFields=[
 ['voltage','Input Voltage (V)',['Input Voltage','輸入電壓']],
 ['frequency','Input Frequency (Hz)',['Input Frequency','輸入頻率']],
 ['thd','THD of the input voltage (%)',['THD of the input voltage','UTHD','THD','輸入電壓總諧波失真']],
 ['cf','Crest factor of the input voltage (CF)',['Crest factor of the input voltage','Crest factor','CF','波峰因數']],
 ['dischargeStart','Discharge Start Time / 預放電啟始時間',['Discharge Start Time','預放電啟始時間','放電開始時間']],
 ['dischargeEnd','Discharge End Time / 預放電終止時間',['Discharge End Time','預放電終止時間','放電結束時間']],
 ['start','Start time of Measurement Period',['Start time of Measurement Period','量測開始時間']],
 ['initial','Initial power of the input current to the UUT (within first 10 minutes of active charging) (maximum) (W)',['Initial power of the input current to the UUT','Initial power','初始最大功率']],
 ['final','Final time',['Final time','量測結束時間']],
 ['duration','Duration of the Charge and Maintenance Mode Test, t꜀d (hours)',['Duration of the Charge and Maintenance Mode Test','測試持續時間']],
 ['pm','4 Hour Maintenance Mode Average Power, Pₘ (W)',['4 Hour Maintenance Mode Average Power','4小時維持模式平均功率','Pm']],
 ['e24','24 Hour Charge and Maintenance Energy, E₂₄ (Wh)',['24 Hour Charge and Maintenance Energy','24小時充電與維持能量','E24']],
 ['average','Charge and Maintenance Mode Average Power (W)',['Charge and Maintenance Mode Average Power','充電與維持模式平均功率']],
 ['uncertainty','Power Measurement Uncertainty (W)',['Power Measurement Uncertainty','功率量測不確定度']],
 ['powerCf','CF',['CF']],
 ['powerPf','PF',['PF']],
 ['mcr','MCR',['MCR']],
 ['upc','Upc',['Upc']],
 ['uma','Uma (W)',['Uma']],
 ['upcMeasured','Upc x measured value (W)',['Upc x measured value']],
 ['judgment','Judgment',['Judgment']],
 ['cfMin','Minimum CF',['Minimum CF','最小CF']],['cfMax','Maximum CF',['Maximum CF','最大CF']]
];
const testSettings={inputVoltage:null,customer:null};
const importedColumnFirst=1,importedColumnLast=24;
function isImportedDataAddress(address){if(!/^[A-Z]+[1-9]\d*$/.test(address))return false;const column=XLSX.utils.decode_cell(address).c;return column>=importedColumnFirst&&column<=importedColumnLast}
function importedDataEntries(sheet){return Object.entries(sheet||{}).filter(([address])=>isImportedDataAddress(address))}
const chargeFixedValues=Object.freeze({voltage:115,frequency:60,duration:24});
const normalizeCharge=v=>String(v??'').toLowerCase().replace(/[₂₄]/g,c=>c==='₂'?'2':'4').replace(/[^a-z0-9\u3400-\u9fff]/g,'');
function buildExportWorkbook(pageId,s){if(!s.book)throw Error('No workbook');const out=XLSX.utils.book_new();out.Workbook={WBProps:structuredClone(s.book.Workbook?.WBProps||{})};if(pageId==='charge'){let name='充電結果表',i=1;while(s.book.SheetNames.includes(name))name='充電結果表_'+i++;XLSX.utils.book_append_sheet(out,buildChargeResultSheet(s),name)}if(extraReports[pageId]){let title=pageId==='standby'?'待機結果表':'放電結果表',base=title,i=1;while(s.book.SheetNames.includes(title))title=base+'_'+i++;XLSX.utils.book_append_sheet(out,buildExtraResultSheet(pageId,s),title)}for(const name of s.book.SheetNames)XLSX.utils.book_append_sheet(out,structuredClone(s.book.Sheets[name]),name);return out}
function chargeNumeric(value){if(typeof value==='number')return Number.isFinite(value)?value:null;const t=String(value??'').trim().replace(/,/g,'');if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)\s*(?:%|V|Hz|W|Wh|hours?)?$/i.test(t))return null;const n=parseFloat(t);return Number.isFinite(n)?n:null}

function roundDisplayNumber(value,digits,truncate=false){if(!Number.isFinite(value))return null;const sign=value<0?-1:1,[mantissa,exp='0']=Math.abs(value).toString().split('e');let scaled=Number(mantissa+'e'+(Number(exp)+digits));const nearest=Math.round(scaled);if(Math.abs(scaled-nearest)<=Number.EPSILON*Math.max(1,Math.abs(scaled))*4)scaled=nearest;const integer=truncate?Math.trunc(scaled):Math.round(scaled);return sign*Number(integer+'e-'+digits)}
function formatReportValue(field,digits,{truncate=false,minimum=null}={}){if(typeof field.value!=='number'||!Number.isFinite(field.value))return field;const base=minimum===null?field.value:Math.max(minimum,field.value),number=roundDisplayNumber(base,digits,truncate);return{...field,displayValue:number,text:number.toFixed(digits),format:'0.'+'0'.repeat(digits)}}
