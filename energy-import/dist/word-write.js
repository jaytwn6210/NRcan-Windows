// Preserve the existing DOCX and update only the selected report fields.
const wordNamespace='http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const wordWritePageIds=['charge','standby','discharge','calculator'];
const wordWriteStates=Object.fromEntries(wordWritePageIds.map(pageId=>[pageId,{pageId,handle:null,name:'',bytes:null,target:null,sample:null,chargeSystem:null,chargeBook:null,dischargeSource:null,busy:false,completed:false,preview:null}]));
let wordWriteState=wordWriteStates.charge;
function wordXmlEscape(v){return String(v??'').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g,'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;')}
function wordXmlDecode(v){return v.replace(/&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos);/gi,(_,e)=>e[0]==='#'?String.fromCodePoint(e[1].toLowerCase()==='x'?parseInt(e.slice(2),16):parseInt(e.slice(1),10)):({amp:'&',lt:'<',gt:'>',quot:'"',apos:"'"})[e.toLowerCase()])}
function wordXmlTree(xml){
 if(/<!DOCTYPE|<!ENTITY|<!\[CDATA\[/i.test(xml)||!xml.includes(wordNamespace))throw Error('Word 文件 XML 格式不支援。');
 const nodes=[],stack=[],tokens=/<!--[^]*?-->|<\?[^]*?\?>|<\/?[A-Za-z_](?:[^<>"']|"[^"]*"|'[^']*')*>/g;
 for(const m of xml.matchAll(tokens)){
  const tag=m[0];if(tag.startsWith('<?')||tag.startsWith('<!--'))continue;
  const name=tag.match(/^<\/?([\w:.-]+)/)[1];
  if(tag.startsWith('</')){const node=stack.pop();if(!node||node.name!==name)throw Error('Word XML 結構不完整。');node.closeStart=m.index;node.end=m.index+tag.length}
  else {const node={name,start:m.index,openEnd:m.index+tag.length,end:m.index+tag.length,closeStart:m.index+tag.length,parent:stack.at(-1)||null,children:[]};if(node.parent)node.parent.children.push(node);nodes.push(node);if(!tag.endsWith('/>'))stack.push(node)}
 }
 if(stack.length)throw Error('Word XML 結構不完整。');return nodes;
}
function wordDescendants(node,name){const out=[];function walk(n){for(const c of n.children){if(c.name===name)out.push(c);walk(c)}}walk(node);return out}
function wordNodeText(xml,node){return wordDescendants(node,'w:t').filter(n=>{for(let p=n.parent;p&&p!==node;p=p.parent)if(['w:del','w:moveFrom'].includes(p.name))return false;return true}).map(n=>wordXmlDecode(xml.slice(n.openEnd,n.closeStart))).join('')}
function wordNormalize(v){return String(v).toLowerCase().replace(/[’‘]/g,"'").replace(/[^a-z0-9]/g,'')}
function inspectChargeWord(bytes,pageId='charge'){
 if(pageId==='calculator')return inspectCalculatorWord(bytes);
 if(!['charge','standby','discharge'].includes(pageId))throw Error('此頁面尚未設定 Word 寫入位置。');
 let zip;try{zip=XLSX.CFB.read(bytes,{type:'array'})}catch(e){throw Error('無法讀取 Word。請選擇未加密的 .docx 檔案。')}
 const index=zip.FullPaths.findIndex(p=>p==='Root Entry/word/document.xml');if(index<0)throw Error('此檔案不是有效的 .docx Word 文件。');
 const xml=new TextDecoder('utf-8',{fatal:true}).decode(zip.FileIndex[index].content),nodes=wordXmlTree(xml);
 if(nodes.some(n=>n.name==='w:documentProtection')||zip.FullPaths.some(p=>p.includes('_xmlsignatures/')))throw Error('此 Word 含保護或數位簽章，無法直接寫入。');
 const settingsIndex=zip.FullPaths.findIndex(p=>p==='Root Entry/word/settings.xml');if(settingsIndex>=0&&/<w:documentProtection\b[^>]*w:enforcement=["'](?:1|true|on)["']/.test(new TextDecoder().decode(zip.FileIndex[settingsIndex].content)))throw Error('此 Word 已啟用文件保護，請先解除保護。');
 const rules=pageId==='discharge'?[/^batterydischargeenergy/,/^testdate/,/^dischargetime/,/^dischargecurrent/]:pageId==='standby'?[/^testdate/,/^testduration/,/^standbynobatterymodepower/,/^powermeasurementuncertainty/,/^cf$/, /^pf$/, /^mcr$/, /^upc$/, /^umaw$/, /^upcxmeasuredvaluew$/, /^judgment$/]:[/^inputvoltagev$/, /^input(?:frequency|frquency)hz$/, /^thdoftheinputvoltage/, /^crestfactoroftheinputvoltage/, /^dischargestarttime/, /^dischargeendtime/, /^starttimeofmeasurementperiod/, /^initialpoweroftheinputcurrenttotheuut/, /^finaltime/, /^durationofthechargeandmaintenancemodetest/, /^4hourmaintenancemodeaveragepower/, /^24hourchargeandmaintenanceenergy/, /^chargeandmaintenancemodeaveragepower/, /^powermeasurementuncertainty/, /^cf$/, /^pf$/, /^mcr$/, /^upc$/, /^umaw$/, /^upcxmeasuredvaluew$/, /^judgment$/];
 // Locate the discharge continuation section before considering any result table.
 const sectionHeadings=['charge','discharge'].includes(pageId)?nodes.filter(n=>n.name==='w:p').map(node=>({node,text:wordNodeText(xml,node)})).filter(h=>/^(?:batterydischargeenergytest|chargemodeandbatterymaintenancemode|standbynobatterymodeenergyconsumption)(?:contd)?$/.test(wordNormalize(h.text))):[];
 const dischargeSections=sectionHeadings.filter(h=>wordNormalize(h.text)==='batterydischargeenergytestcontd').map(h=>({heading:h.text,start:h.node.end,end:sectionHeadings.find(next=>next.node.start>=h.node.end)?.node.start??xml.length}));
 const chargeSections=sectionHeadings.filter(h=>wordNormalize(h.text)==='chargemodeandbatterymaintenancemodecontd').map(h=>({heading:h.text,start:h.node.end,end:sectionHeadings.find(next=>next.node.start>=h.node.end)?.node.start??xml.length}));
 if(pageId==='discharge'&&!dischargeSections.length)throw Error('找不到 BATTERY DISCHARGE ENERGY TEST (CONT’D) 章節，未寫入任何內容。');
 if(pageId==='charge'&&!chargeSections.length)throw Error('找不到 CHARGE MODE AND BATTERY MAINTENANCE MODE (CONT’D) 章節，未寫入任何內容。');
 const candidates=[];
 for(const table of nodes.filter(n=>n.name==='w:tbl')){
  const section=pageId==='discharge'?dischargeSections.find(s=>table.start>=s.start&&table.end<=s.end):pageId==='charge'?chargeSections.find(s=>table.start>=s.start&&table.end<=s.end):null;
  if(['charge','discharge'].includes(pageId)&&!section)continue;
  const rows=table.children.filter(n=>n.name==='w:tr');if(rows.length!==rules.length+1)continue;
  const cells=rows.map(r=>r.children.filter(n=>n.name==='w:tc'));if(cells.some(c=>c.length!==4))continue;
  if(![1,2,3].every(i=>wordNormalize(wordNodeText(xml,cells[0][i]))==='sample'+i))continue;
  if(!rules.every((rule,i)=>rule.test(wordNormalize(wordNodeText(xml,cells[i+1][0])))))continue;
  const preceding=nodes.filter(n=>n.name==='w:p'&&n.end<=table.start).slice(pageId==='standby'?-100:-10).map(n=>wordNodeText(xml,n));
  const heading=section?.heading||preceding.findLast(t=>wordNormalize(t).startsWith(pageId==='discharge'?'batterydischargeenergytest':pageId==='standby'?'standbynobatterymodeenergyconsumption':'chargemodeandbatterymaintenancemode'));if(!heading)continue;
  if(cells.flat().some(c=>wordDescendants(c,'w:vMerge').length||wordDescendants(c,'w:gridSpan').some(n=>!/w:val=["']1["']/.test(xml.slice(n.start,n.end)))))continue;
  candidates.push({table,cells,heading,sectionEnd:section?.end});
 }
 const continued=candidates.filter(t=>wordNormalize(t.heading).endsWith('contd')),matches=continued.length?continued:candidates;
 const name=pageId==='discharge'?'放電':pageId==='standby'?'待機':'充電';
 if(matches.length!==1)throw Error(matches.length?'找到多個相同的'+name+'結果表，請確認 Word 僅有一個指定的 Sample 1～3 表格。':'找不到指定的'+name+'結果表。請確認對應章節有 Sample 1～3 及完整 '+rules.length+' 個欄位。');
 const selected=matches[0];let noteCell=null,noteHeaderCell=null;
 if(pageId!=='charge'){
  const nextTable=nodes.find(n=>n.name==='w:tbl'&&n.start>=selected.table.end),firstRow=nextTable?.children.find(n=>n.name==='w:tr'),firstCells=firstRow?.children.filter(n=>n.name==='w:tc')||[];
  if((pageId==='discharge'&&(!nextTable||nextTable.end>selected.sectionEnd))||firstCells.length!==1||!/^Note\s*[:：]/i.test(wordNodeText(xml,firstCells[0])))throw Error('找不到'+name+'結果表下方的共用 Note 欄位，未寫入任何內容。');
  const bodyRow=nextTable.children.filter(n=>n.name==='w:tr')[1],bodyCells=bodyRow?.children.filter(n=>n.name==='w:tc')||[];
  if(bodyCells.length!==1)throw Error('找不到 Note: 下方的空白框，未寫入任何內容。');
  noteHeaderCell=firstCells[0];noteCell=bodyCells[0];
 }
 return{zip,xml,documentIndex:index,pageId,noteCell,noteHeaderCell,...selected};
}
function inspectCalculatorWord(bytes){
 let zip;try{zip=XLSX.CFB.read(bytes,{type:'array'})}catch(e){throw Error('無法讀取 Word。請選擇未加密的 .docx 檔案。')}
 const documentIndex=zip.FullPaths.findIndex(path=>path==='Root Entry/word/document.xml');if(documentIndex<0)throw Error('此檔案不是有效的 .docx Word 文件。');
 const xml=new TextDecoder('utf-8',{fatal:true}).decode(zip.FileIndex[documentIndex].content),nodes=wordXmlTree(xml);
 if(nodes.some(node=>node.name==='w:documentProtection')||zip.FullPaths.some(path=>path.includes('_xmlsignatures/')))throw Error('此 Word 含保護或數位簽章，無法直接寫入。');
 const settingsIndex=zip.FullPaths.findIndex(path=>path==='Root Entry/word/settings.xml');if(settingsIndex>=0&&/<w:documentProtection\b[^>]*w:enforcement=["'](?:1|true|on)["']/.test(new TextDecoder().decode(zip.FileIndex[settingsIndex].content)))throw Error('此 Word 已啟用文件保護，請先解除保護。');
 const worksheetHeadings=nodes.filter(node=>node.name==='w:p'&&wordNormalize(wordNodeText(xml,node))==='worksheet');
 if(worksheetHeadings.length!==1)throw Error(worksheetHeadings.length?'找到多個 WORKSHEET 章節，無法判斷寫入位置。':'找不到 WORKSHEET 章節，未寫入任何內容。');
 const worksheetStart=worksheetHeadings[0].end,tables=nodes.filter(node=>node.name==='w:tbl'&&node.start>=worksheetStart),tableRows=table=>table.children.filter(node=>node.name==='w:tr').map(row=>row.children.filter(node=>node.name==='w:tc'));
 const definitions=[
  {id:'profile',rows:3,columns:[3,5,5],labels:[[0,0,/^productclassno$/],[1,1,/^activemaintenancetam$/],[1,2,/^standbytsb$/],[1,3,/^offtoff$/],[1,4,/^numberperday$/]]},
  {id:'measurement',rows:8,columns:4,labels:[[0,0,/^measurement$/],[1,0,/^batterydischargeenergyebwh$/],[2,0,/^24hourchargeandmaintenanceenergye24wh$/],[3,0,/^durationofthechargeandmaintenancemodetesttcdhours$/],[4,0,/^maintenancemodepowerpmw$/],[5,0,/^nobatterymodepowerstandbymodepsbw$/],[6,0,/^offmodepowerpoffw$/],[7,0,/^powermeasurementuncertaintywseestandardtestingconditionsitema$/]]},
  {id:'calculation',rows:4,columns:4,labels:[[0,0,/^calculation$/],[1,0,/^maintenancemodepowerandnobatterymodepowerstandbymodepmpsbw$/],[2,0,/^unitenergyconsumptionueckwh$/],[3,0,/^tcd5n$/]]},
  {id:'represented',rows:7,columns:2,labels:[[0,0,/^representedvalues$/],[1,0,/^maintenancemodepowerpmw$/],[2,0,/^nobatterymodepowerstandbymodepsbw$/],[3,0,/^offmodepowerpoffw$/],[4,0,/^batterydischargeenergyebwh$/],[5,0,/^24hourchargeandmaintenanceenergye24wh$/],[6,0,/^durationofthechargeandmaintenancemodetesttcdhours$/]]},
  {id:'sampling',rows:3,columns:[1,3,3],labels:[[0,0,/^thesamplingplancalculationfollowing10cfr4291and42937$/],[1,0,/^samplemean$/],[1,1,/^ucl105$/],[1,2,/^thehigherofsamplemeanorucl105$/]]},
  {id:'range',rows:2,columns:5,labels:[[0,0,/^basedonsamplingplanthehigherofsamplemeanorucl105$/],[0,2,/^therepresentedvalueisxdeclaredbymanufacturerthemaximumueccalculatedresultunitkwh$/],[0,4,/^basedontable54themaximumenergyconsumptionunitkwh$/]]}
 ];
 const found={};
 for(const definition of definitions){
  const matches=tables.map(table=>({table,cells:tableRows(table)})).filter(({cells})=>cells.length===definition.rows&&cells.every((row,index)=>row.length===(Array.isArray(definition.columns)?definition.columns[index]:definition.columns))&&definition.labels.every(([row,column,rule])=>rule.test(wordNormalize(wordNodeText(xml,cells[row][column])))));
  if(matches.length!==1)throw Error(matches.length?'WORKSHEET 中找到多個 '+definition.id+' 表格，無法判斷寫入位置。':'WORKSHEET 缺少完整的 '+definition.id+' 表格，未寫入任何內容。');found[definition.id]=matches[0];
 }
 const ordered=definitions.map(definition=>found[definition.id].table.start);if(ordered.some((start,index)=>index&&start<=ordered[index-1]))throw Error('WORKSHEET 表格順序不符，未寫入任何內容。');
 const entries=[];
 const add=(group,label,cell)=>entries.push({group,label,cell});
 ['Product Class No.','Active + maintenance','Standby','Off','Number per day'].forEach((label,index)=>add('產品資料',label,found.profile.cells[2][index]));
 for(let row=1;row<=7;row++)for(let sample=1;sample<=3;sample++)add('MEASUREMENT',wordNodeText(xml,found.measurement.cells[row][0]).trim()+' / Sample '+sample,found.measurement.cells[row][sample]);
 for(let row=1;row<=3;row++)for(let sample=1;sample<=3;sample++)add('CALCULATION',wordNodeText(xml,found.calculation.cells[row][0]).trim()+' / Sample '+sample,found.calculation.cells[row][sample]);
 for(let row=1;row<=6;row++)add('REPRESENTED VALUES',wordNodeText(xml,found.represented.cells[row][0]).trim(),found.represented.cells[row][1]);
 for(let column=0;column<=2;column++)add('Sampling plan',wordNodeText(xml,found.sampling.cells[1][column]).trim(),found.sampling.cells[2][column]);
 for(const column of [0,2,4])add('Certification range',wordNodeText(xml,found.range.cells[0][column]).trim(),found.range.cells[1][column]);
 if(entries.length!==47)throw Error('WORKSHEET 欄位數量不符，未寫入任何內容。');
 return{zip,xml,documentIndex,pageId:'calculator',entries,...found};
}
function wordCalculatorValues(){
 const host=$('calculator-workspace'),values=[],read=selector=>{const input=host?.querySelector(selector);if(!input)throw Error('05 計算表欄位不完整，無法寫入 Word。');return input.value??input.textContent??''},add=(group,label,selector)=>values.push({group,label,text:read(selector)});
 for(const [key,label]of [['productClass','Product Class No.'],['activeMaintenance','Active + maintenance'],['standby','Standby'],['off','Off'],['charge','Number per day']])add('產品資料',label,`[data-calculator-profile="${key}"]`);
 for(const [field,label]of [['eb','Battery discharge energy'],['e24','24 hour charge and maintenance energy'],['duration','Duration'],['pm','Maintenance Mode Power'],['psb','No Battery Mode Power'],['off','Off Mode Power']])for(let sample=1;sample<=3;sample++)add('MEASUREMENT',label+' / Sample '+sample,`[data-calculator-field="${field}"][data-sample="${sample}"]`);
 for(let sample=1;sample<=3;sample++)add('MEASUREMENT','Power Measurement Uncertainty / Sample '+sample,`[data-calculator-uncertainty][data-sample="${sample}"]`);
 for(const [output,label,selector]of [['combined','Maintenance Mode Power + No Battery Mode Power','[data-calculator-output="combined"]'],['uec','Unit Energy Consumption','[data-calculator-uec-sample]'],['duration-factor','(tcd-5) × n','[data-calculator-output="duration-factor"]']])for(let sample=1;sample<=3;sample++)add('CALCULATION',label+' / Sample '+sample,`${selector}[data-sample="${sample}"],${selector}[data-calculator-uec-sample="${sample}"]`);
 for(const [key,label]of [['pm','Maintenance Mode Power'],['psb','No Battery Mode Power'],['off','Off Mode Power'],['eb','Battery discharge energy'],['e24','24 hour charge and maintenance energy'],['duration','Duration']])add('REPRESENTED VALUES',label,`[data-calculator-average="${key}"]`);
 for(const [key,label]of [['mean','Sample mean'],['ucl105','UCL/1.05'],['higher','Higher of sample mean or UCL/1.05']])add('Sampling plan',label,`.calculator-sampling [data-calculator-backend="${key}"]`);
 for(const [key,label]of [['higher','Higher of sample mean or UCL/1.05'],['represented','Represented value'],['maximum','Maximum Energy Consumption']])add('Certification range',label,`.calculator-range [data-calculator-backend="${key}"]`);
 if(values.length!==47)throw Error('05 計算表欄位數量不符，無法寫入 Word。');return values;
}
function wordChargeValues(pageId=wordWriteState.pageId,sample=wordWriteState.sample,chargeSystem=wordWriteState.chargeSystem){
 if(pageId==='calculator')return wordCalculatorValues();
 if(pageId==='standby'){
  const report=extractExtraReport(pageId,state[pageId]),values=chargeSystem==='WT2'?report.wt2:report,ids=['date','duration','power','uncertainty','cf','pf','mcr','upc','uma','upcMeasured','judgment'];
  const results=ids.map(id=>({id,label:id==='uncertainty'?'Power Measurement Uncertainty (W) (See STANDARD TESTING CONDITIONS item (A))':extraReports.standby.fields.find(field=>field[0]===id)[1],text:values[id].text}));
  results.push({id:'note',label:'Note（共用欄位）',text:report.note.text});return results;
 }
 if(pageId==='discharge'){const source=window.dischargeFileSource?.(wordWriteStates.discharge.dischargeSource)||state.discharge,values=extractExtraReport(pageId,{...source,cutoffVoltage:state.discharge.cutoffVoltage}),ids=['energy','date','duration','current','note'];return ids.map(id=>{const label=extraReports[pageId].fields.find(field=>field[0]===id)[1];return{id,label:id==='note'?'Note（共用欄位）':label,text:id==='note'?values.note.text+'； End time: '+values.end.text+([1,2,3].includes(sample)?' (Sample '+sample+')':''):values[id].text}})}
 const values=getChargeReport(state.charge,chargeSystem);return chargeFields.slice(0,21).map(([id,label])=>({id,label:chargeReportLabels[id]||label,text:values[id].text}));
}
function patchChargeWord(bytes,sample,values,pageId='charge'){
 if(pageId==='calculator')return patchCalculatorWord(bytes,values);
 if(![1,2,3].includes(sample)||values.length!==(pageId==='discharge'?5:pageId==='standby'?12:21))throw Error('請先選擇 Sample 1、Sample 2 或 Sample 3。');
 const target=inspectChargeWord(bytes,pageId),changes=[],count=pageId==='discharge'?4:pageId==='standby'?11:21;
 function changeCell(cell,text,note=false,allowParagraphs=false){const desc=wordDescendants(cell,'w:p');
  if(!desc.length||(!allowParagraphs&&desc.length!==1)||['w:tbl','w:sdt','w:fldChar','w:fldSimple','w:instrText','w:drawing','w:pict','w:object','w:del','w:ins','w:bookmarkStart'].some(tag=>wordDescendants(cell,tag).length))throw Error('選定欄位含複雜內容，無法保留格式寫入。');
  for(const [i,p]of desc.entries()){const ppr=p.children.find(n=>n.name==='w:pPr'),r=wordDescendants(p,'w:r')[0],rpr=r?.children.find(n=>n.name==='w:rPr');
  const content=(ppr?target.xml.slice(ppr.start,ppr.end):'')+(note&&i===0?'<w:r>'+(rpr?target.xml.slice(rpr.start,rpr.end):'')+'<w:t xml:space="preserve">Note: </w:t></w:r>':'')+'<w:r>'+((note||allowParagraphs)?'<w:rPr><w:b w:val="0"/><w:bCs w:val="0"/><w:color w:val="000000"/></w:rPr>':rpr?target.xml.slice(rpr.start,rpr.end):'')+'<w:t xml:space="preserve">'+wordXmlEscape(i===0?text:'')+'</w:t></w:r>';
  if(target.xml.slice(p.start,p.openEnd).endsWith('/>'))changes.push({start:p.start,end:p.end,value:target.xml.slice(p.start,p.openEnd-2)+'>'+content+'</w:p>'});
  else changes.push({start:p.openEnd,end:p.closeStart,value:content});
  }
 }
 function changeNoteLines(cell,lines){
  const desc=wordDescendants(cell,'w:p');
  if(!desc.length||['w:tbl','w:sdt','w:fldChar','w:fldSimple','w:instrText','w:drawing','w:pict','w:object','w:del','w:ins','w:bookmarkStart'].some(tag=>wordDescendants(cell,tag).length))throw Error('選定 Note 欄位含複雜內容，無法保留格式寫入。');
  const tcPr=cell.children.find(n=>n.name==='w:tcPr'),source=desc[0],pPr=source.children.find(n=>n.name==='w:pPr'),r=wordDescendants(source,'w:r')[0],rPr=r?.children.find(n=>n.name==='w:rPr');
  const paragraphProperties=pPr?target.xml.slice(pPr.start,pPr.end):'',baseRunProperties=(rPr?target.xml.slice(rPr.openEnd,rPr.closeStart):'').replace(/<w:(?:b|bCs|color)\b[^>]*\/?\s*>/g,''),runProperties='<w:rPr>'+baseRunProperties+'<w:b w:val="0"/><w:bCs w:val="0"/><w:color w:val="000000"/></w:rPr>';
  const body=(tcPr?target.xml.slice(tcPr.start,tcPr.end):'')+lines.map(text=>'<w:p>'+paragraphProperties+'<w:r>'+runProperties+'<w:t xml:space="preserve">'+wordXmlEscape(text)+'</w:t></w:r></w:p>').join('');
  changes.push({start:cell.openEnd,end:cell.closeStart,value:body});
 }
 for(let i=0;i<count;i++)changeCell(target.cells[i+1][sample],values[i].text);
 if(pageId==='standby'||pageId==='discharge'){
  const lines=wordDescendants(target.noteCell,'w:p').map(paragraph=>wordNodeText(target.xml,paragraph).trim()).filter(Boolean),samplePattern=new RegExp('\\(\\s*Sample\\s*'+sample+'\\s*\\)\\s*$','i');
  let noteText=values[count].text;if(noteText!=='--'){if(!/\(\s*Sample\s*[123]\s*\)\s*$/i.test(noteText))noteText+=' (Sample '+sample+')';
  const existingIndex=lines.findIndex(text=>samplePattern.test(text));if(existingIndex>=0)lines[existingIndex]=noteText;else lines.push(noteText);
  changeNoteLines(target.noteCell,lines)}
  if(!/^Note\s*[:：]\s*$/i.test(wordNodeText(target.xml,target.noteHeaderCell)))changeCell(target.noteHeaderCell,'',true,true);
 }
 let xml=target.xml;for(const c of changes.sort((a,b)=>b.start-a.start))xml=xml.slice(0,c.start)+c.value+xml.slice(c.end);
 const documentEntry=target.zip.FileIndex[target.documentIndex];documentEntry.content=new TextEncoder().encode(xml);documentEntry.size=documentEntry.content.length;
 return new Uint8Array(XLSX.CFB.write(target.zip,{fileType:'zip',type:'array',compression:true}));
}
function patchCalculatorWord(bytes,values){
 if(!Array.isArray(values)||values.length!==47)throw Error('05 計算表欄位數量不符，未寫入任何內容。');
 const target=inspectCalculatorWord(bytes),changes=[];
 function changeCell(cell,text){
  const paragraphs=wordDescendants(cell,'w:p');if(paragraphs.length!==1||['w:tbl','w:sdt','w:fldChar','w:fldSimple','w:instrText','w:drawing','w:pict','w:object','w:del','w:ins','w:bookmarkStart'].some(tag=>wordDescendants(cell,tag).length))throw Error('WORKSHEET 目的欄位含複雜內容，無法保留格式寫入。');
  const paragraph=paragraphs[0],paragraphProperties=paragraph.children.find(node=>node.name==='w:pPr'),run=wordDescendants(paragraph,'w:r')[0],runProperties=run?.children.find(node=>node.name==='w:rPr'),content=(paragraphProperties?target.xml.slice(paragraphProperties.start,paragraphProperties.end):'')+'<w:r>'+(runProperties?target.xml.slice(runProperties.start,runProperties.end):'')+'<w:t xml:space="preserve">'+wordXmlEscape(text)+'</w:t></w:r>';
  if(target.xml.slice(paragraph.start,paragraph.openEnd).endsWith('/>'))changes.push({start:paragraph.start,end:paragraph.end,value:target.xml.slice(paragraph.start,paragraph.openEnd-2)+'>'+content+'</w:p>'});else changes.push({start:paragraph.openEnd,end:paragraph.closeStart,value:content});
 }
 for(let index=0;index<target.entries.length;index++)changeCell(target.entries[index].cell,values[index].text);
 let xml=target.xml;for(const change of changes.sort((first,second)=>second.start-first.start))xml=xml.slice(0,change.start)+change.value+xml.slice(change.end);
 const documentEntry=target.zip.FileIndex[target.documentIndex];documentEntry.content=new TextEncoder().encode(xml);documentEntry.size=documentEntry.content.length;
 return new Uint8Array(XLSX.CFB.write(target.zip,{fileType:'zip',type:'array',compression:true}));
}
function wordWriterMessage(text,error=false){const el=$('word-write-message');el.textContent=text;el.classList.toggle('error',error)}
function inspectSharedWordTargets(bytes){return Object.fromEntries(wordWritePageIds.map(pageId=>[pageId,inspectChargeWord(bytes,pageId)]))}
function assignSharedWordTarget(handle,name,bytes,targets,resetSelections=true){for(const pageId of wordWritePageIds){const state=wordWriteStates[pageId];state.handle=handle;state.name=name;state.bytes=bytes;state.target=targets[pageId];state.completed=false;state.preview=null;if(resetSelections){state.sample=null;state.chargeSystem=null;state.chargeBook=null;state.dischargeSource=null}}}
function clearSharedWordTargetState(){for(const state of Object.values(wordWriteStates)){state.handle=null;state.name='';state.bytes=null;state.target=null;state.sample=null;state.chargeSystem=null;state.chargeBook=null;state.dischargeSource=null;state.completed=false;state.preview=null}}
function resetSharedWordTarget(){if(Object.values(wordWriteStates).some(state=>state.busy))return;clearSharedWordTargetState();refreshWordWriter();wordWriterMessage('已重置共用 Word 目標檔案。僅清除程式內的選擇紀錄，原始 Word 檔案未修改。')}
function syncWordChargeSystem(w){if(!['charge','standby'].includes(w.pageId))return[];const book=state[w.pageId].book,secondBook=state[w.pageId].second?.book,systems=[...new Set([...detectWTSystems(book,w.pageId==='charge'),...(secondBook?['WT2']:[])])];if(w.chargeBook!==book||w.chargeSecondBook!==secondBook){w.chargeBook=book;w.chargeSecondBook=secondBook;w.chargeSystem=systems.length===1?systems[0]:null}else if(!systems.includes(w.chargeSystem))w.chargeSystem=systems.length===1?systems[0]:null;return systems}
function refreshWordWriter(){
 const w=wordWriteState,calculator=w.pageId==='calculator',sourcePage=['charge','standby'].includes(w.pageId),discharge=w.pageId==='discharge',systems=syncWordChargeSystem(w),dischargeFile=discharge&&window.dischargeFileSource?.(w.dischargeSource),wtFile=sourcePage&&window.wtFileSource?.(w.pageId,w.chargeSystem),sourceReady=discharge?!!([1,2].includes(w.dischargeSource)&&dischargeFile?.book):!sourcePage||systems.includes(w.chargeSystem),sampleReady=calculator||[1,2,3].includes(w.sample),ready=!!w.target&&sampleReady&&sourceReady&&!!(discharge?dischargeFile?.book:sourcePage?wtFile?.book:state[w.pageId].book)&&configurationComplete();
 $('word-writer').dataset.page=w.pageId;
 $('word-writer-description').textContent=calculator?'將 05 Battery Charger Calculator 標註的 47 個值寫入 Word 最後一頁 WORKSHEET 的相對應欄位。':discharge?'先選檔案 1 或檔案 2，再選 Sample 1、2 或 3；預覽確認後，將該組放電能量、日期、時間、電流及 Note 寫入 Word。':w.pageId==='standby'?'依序選擇 WT1／WT2 資料來源及 Sample，將附件表格對應的 11 個待機結果寫入選定 Sample，並更新下方共用 Note。':'先搜尋 CHARGE MODE AND BATTERY MAINTENANCE MODE (CONT’D) 章節，再依序選擇 WT1／WT2 資料來源及 Sample，寫入該系統的 21 個 Result 值。';
 $('word-target-section').textContent=calculator?'WORKSHEET（文件最後一頁）':w.pageId==='discharge'?"BATTERY DISCHARGE ENERGY TEST (CONT'D)":w.pageId==='standby'?'STANDBY (NO BATTERY) MODE ENERGY CONSUMPTION':"CHARGE MODE AND BATTERY MAINTENANCE MODE (CONT'D)";
 const fileName=$('word-file-name');fileName.textContent=w.name?'已選定：'+w.name:'尚未選擇共用 Word 目標檔案';fileName.classList.toggle('selected',!!w.name);$('word-choose-file').disabled=w.busy;$('word-reset-file').disabled=w.busy||!w.name;$('word-write-close').disabled=w.busy;
 const sourceBox=$('word-charge-systems'),sourceDisabled=w.busy||!w.target||!(state[w.pageId].book||state[w.pageId].second?.book)||!configurationComplete();sourceBox.hidden=!sourcePage;sourceBox.disabled=sourceDisabled;
 for(const input of document.querySelectorAll('input[name="word-charge-system"]')){input.disabled=sourceDisabled||!systems.includes(input.value);input.checked=input.value===w.chargeSystem}
 const dischargeBox=$('word-discharge-sources');dischargeBox.hidden=!discharge;dischargeBox.disabled=w.busy||!w.target||!configurationComplete();
 for(const input of document.querySelectorAll('input[name="word-discharge-source"]')){input.disabled=dischargeBox.disabled||!window.dischargeFileSource?.(Number(input.value))?.book;input.checked=Number(input.value)===w.dischargeSource}
 const sampleBox=document.querySelector('.word-samples'),samplesDisabled=w.busy||!w.target||!(discharge?dischargeFile?.book:sourcePage?wtFile?.book:state[w.pageId].book)||!configurationComplete()||!sourceReady;sampleBox.hidden=calculator;sampleBox.disabled=samplesDisabled;
 for(const input of document.querySelectorAll('input[name="word-sample"]')){input.disabled=samplesDisabled;input.checked=Number(input.value)===w.sample}
 const submit=$('word-write-submit');submit.disabled=!ready||w.busy;submit.classList.toggle('write-complete',w.completed&&!w.busy);submit.textContent=w.busy?'正在寫入…':w.completed?'完成寫入':calculator?'寫入 WORKSHEET':w.sample?(discharge&&sourceReady?'寫入檔案 '+w.dischargeSource+' 至 Sample '+w.sample:sourcePage&&w.chargeSystem?'寫入 '+w.chargeSystem+' 至 Sample '+w.sample:'寫入 Sample '+w.sample):'寫入選定 Sample';
 const preview=$('word-write-preview');preview.replaceChildren();$('word-write-preview-wrap').hidden=!ready;
 w.preview=null;if(!ready)return;
 const values=wordChargeValues(),head=preview.createTHead().insertRow();for(const title of ['測試項目','Word 原有內容','即將寫入 '+(discharge?'檔案 '+w.dischargeSource+' → ':sourcePage?w.chargeSystem+' → ':'')+'Sample '+w.sample]){const th=document.createElement('th');th.textContent=title;head.append(th)}
 if(calculator)head.cells[2].textContent='即將寫入 WORKSHEET';
 const old=calculator?w.target.entries.map(entry=>wordNodeText(w.target.xml,entry.cell)):w.target.cells.slice(1).map(row=>wordNodeText(w.target.xml,row[w.sample]));if(!calculator&&w.pageId!=='charge')old.push(wordDescendants(w.target.noteCell,'w:p').map(paragraph=>wordNodeText(w.target.xml,paragraph).trim()).filter(Boolean).join('\n'));const body=preview.createTBody();let occupied=false;
 for(let i=0;i<values.length;i++){const row=body.insertRow();for(const text of [values[i].label,old[i]||'空白',values[i].text])row.insertCell().textContent=text;if(old[i].trim())occupied=true}
 $('word-replace-notice').hidden=calculator?!occupied:sourcePage&&!occupied;$('word-replace-notice').textContent=calculator?'本次將更新 WORKSHEET 的 47 個資料欄位；原文件其他內容與格式維持不變。':discharge?'檔案 '+w.dischargeSource+' 將更新 Sample '+w.sample+' 的 4 個結果及 Note；重寫同一 Sample 會更新原行。':w.chargeSystem+' 將寫入 Sample '+w.sample+'；'+(occupied?'此欄已有內容，按下寫入將更新 '+(w.pageId==='standby'?11:21)+' 個結果。':'此欄目前為空白。');
 w.preview=JSON.stringify(values);
}
function openWordWriter(){if(!wordWritePageIds.includes(current)||!configurationComplete()||!(current==='discharge'?(state.discharge.book||window.dischargeFileSource?.(2)?.book):state[current].book||state[current].second?.book)||(current==='discharge'&&parseDischargeCutoff(state.discharge.cutoffVoltage)===null))return;wordWriteState=wordWriteStates[current];wordWriteState.completed=false;refreshWordWriter();wordWriterMessage(wordWriteState.target?(current==='calculator'?'共用 Word 目標檔案已就緒。請確認最後一頁 WORKSHEET 的 47 個欄位對照。':current==='discharge'?'共用 Word 目標檔案已就緒。請選擇檔案 1／2 與 Sample 1／2／3。':['charge','standby'].includes(current)?'共用 Word 目標檔案已就緒。請選擇匯入資料來源，再選擇 Sample。':'共用 Word 目標檔案已就緒。請確認 Sample 與下方欄位對照；未取得的數值會依畫面寫入 —。'):'先選擇共用 Word 目標檔案；完成後 01～04 的 Word 寫入流程會自動共用。');$('word-writer').showModal()}
function wordTopLevelContext(){try{return typeof window==='undefined'||window.self===window.top}catch(_){return false}}
function wordDirectWriteSupported(handle){return!!handle&&typeof handle.createWritable==='function'&&wordTopLevelContext()}
function chooseWordFileInput(){return new Promise((resolve,reject)=>{const input=document.createElement('input');input.type='file';input.accept='.docx,application/vnd.openxmlformats-officedocument.wordprocessingml.document';input.hidden=true;input.onchange=()=>{const file=input.files&&input.files[0];input.remove();file?resolve(file):reject(Object.assign(Error('未選擇 Word 檔案。'),{name:'AbortError'}))};input.oncancel=()=>{input.remove();reject(Object.assign(Error('已取消選擇。'),{name:'AbortError'}))};document.body.append(input);input.click()})}
function downloadUpdatedWord(bytes,name){const outputName=(name||'節能測試報告.docx').replace(/\.docx$/i,'-已更新.docx'),url=URL.createObjectURL(new Blob([bytes],{type:'application/vnd.openxmlformats-officedocument.wordprocessingml.document'})),link=document.createElement('a');link.href=url;link.download=outputName;link.hidden=true;document.body.append(link);link.click();link.remove();setTimeout(()=>URL.revokeObjectURL(url),1000);return outputName}
async function chooseWordTarget(){
 const w=wordWriteState;if(w.busy)return;
 try{
  w.busy=true;refreshWordWriter();
  const directPicker=typeof window.showOpenFilePicker==='function'&&wordTopLevelContext(),handle=directPicker?(await window.showOpenFilePicker({id:'energy-word-report',multiple:false,excludeAcceptAllOption:true,types:[{description:'Word 報告 (.docx)',accept:{'application/vnd.openxmlformats-officedocument.wordprocessingml.document':['.docx']}}]}))[0]:null;
  const file=handle?await handle.getFile():await chooseWordFileInput();if(!/\.docx$/i.test(file.name))throw Error('請選擇 .docx Word 報告。');if(file.size>50*1024*1024)throw Error('Word 檔案超過 50 MB。');
  const bytes=new Uint8Array(await file.arrayBuffer()),targets=inspectSharedWordTargets(bytes);assignSharedWordTarget(handle,file.name,bytes,targets);wordWriterMessage('已選定共用 Word 目標檔案「'+file.name+'」。01～04 的 Word 寫入流程將共用此檔案。');
 }catch(e){if(e.name!=='AbortError')wordWriterMessage(e.message||'無法開啟 Word 檔案。',true)}finally{w.busy=false;refreshWordWriter()}
}
async function writeChargeToWord(){
 const w=wordWriteState,calculator=w.pageId==='calculator',sourcePage=['charge','standby'].includes(w.pageId),discharge=w.pageId==='discharge',selectedDischarge=discharge&&window.dischargeFileSource?.(w.dischargeSource),selectedWT=sourcePage&&window.wtFileSource?.(w.pageId,w.chargeSystem);if(w.busy||!w.bytes||!w.target||(!calculator&&![1,2,3].includes(w.sample))||!configurationComplete()||!(discharge?([1,2].includes(w.dischargeSource)&&selectedDischarge?.book):sourcePage?selectedWT?.book:state[w.pageId].book)||(sourcePage&&!syncWordChargeSystem(w).includes(w.chargeSystem))||(discharge&&parseDischargeCutoff(state.discharge.cutoffVoltage)===null))return;
 const values=wordChargeValues();if(JSON.stringify(values)!==w.preview){refreshWordWriter();wordWriterMessage('測試結果已更新，請確認最新對照內容後再按寫入。');return}
 const sample=w.sample,chargeSystem=sourcePage?w.chargeSystem:null;let writer;
 try{
  w.completed=false;w.busy=true;refreshWordWriter();const directWrite=wordDirectWriteSupported(w.handle);let fresh=w.bytes;
  if(directWrite){if(w.handle.requestPermission&&await w.handle.requestPermission({mode:'readwrite'})!=='granted')throw Error('未取得此 Word 檔案的寫入權限。');const file=await w.handle.getFile();fresh=new Uint8Array(await file.arrayBuffer());if(fresh.length!==w.bytes.length||fresh.some((b,i)=>b!==w.bytes[i])){assignSharedWordTarget(w.handle,w.name,fresh,inspectSharedWordTargets(fresh),false);throw Error('Word 檔案已被更新，已重新讀取共用目標。請確認最新內容後再按寫入。')}}
  const result=patchChargeWord(fresh,sample,values,w.pageId);let outputName=w.name;if(directWrite){writer=await w.handle.createWritable();await writer.write(result);await writer.close();writer=null}else outputName=downloadUpdatedWord(result,w.name);
  assignSharedWordTarget(directWrite?w.handle:null,outputName,result,inspectSharedWordTargets(result),false);w.completed=true;const delivery=directWrite?'已直接更新原檔。':'瀏覽器限制直接寫入，已下載更新檔「'+outputName+'」。';if(calculator)wordWriterMessage('已將 05 的 47 個資料欄位寫入最後一頁的 WORKSHEET。'+delivery);else if(sourcePage){const systems=syncWordChargeSystem(w);w.sample=null;if(systems.length>1)w.chargeSystem=null;wordWriterMessage('已將 '+chargeSystem+' 的 '+(w.pageId==='standby'?'11 個待機結果與共用 Note':'21 個測試結果')+'寫入 Sample '+sample+'。'+delivery+(systems.length>1?' 請重新選擇 WT1 或 WT2 資料來源。':' 資料來源已自動選定，請選擇下一個 Sample。'))}else{w.sample=null;wordWriterMessage('已將檔案 '+w.dischargeSource+' 的 4 個放電結果與共用 Note 寫入 Sample '+sample+'。'+delivery+' 請選擇下一個 Sample。')}
 }catch(e){if(writer)try{await writer.abort()}catch(_){}wordWriterMessage(e.name==='NotAllowedError'?'瀏覽器未允許寫入此檔案，請重新選擇 Word 並允許編輯。':e.name==='NoModificationAllowedError'?'Word 檔案目前無法寫入，請先關閉開啟中的 Word 報告後重試。':e.message||'寫入失敗，請重試。',true)}finally{w.busy=false;refreshWordWriter()}
}
function initializeWordWriter(){
 const dischargeBox=document.createElement('fieldset');dischargeBox.id='word-discharge-sources';dischargeBox.className='word-systems';dischargeBox.hidden=true;dischargeBox.disabled=true;const legend=document.createElement('legend');legend.textContent='選擇 02 放電結果來源';dischargeBox.append(legend);for(const number of [1,2]){const label=document.createElement('label'),input=document.createElement('input');input.type='radio';input.name='word-discharge-source';input.value=String(number);label.append(input,'檔案 '+number);dischargeBox.append(label)}$('word-charge-systems').after(dischargeBox);
 $('word-choose-file').onclick=chooseWordTarget;$('word-reset-file').onclick=resetSharedWordTarget;$('word-write-submit').onclick=writeChargeToWord;$('word-write-close').onclick=()=>{if(!wordWriteState.busy)$('word-writer').close()};
 $('word-writer').addEventListener('cancel',e=>{if(wordWriteState.busy)e.preventDefault()});
 for(const input of document.querySelectorAll('input[name="word-sample"]'))input.onchange=()=>{if(input.checked&&!input.disabled&&wordWriteState.target){wordWriteState.sample=Number(input.value);wordWriteState.completed=false;refreshWordWriter()}};
 for(const input of document.querySelectorAll('input[name="word-charge-system"]'))input.onchange=()=>{if(input.checked&&!input.disabled&&['charge','standby'].includes(wordWriteState.pageId)&&wordWriteState.target){wordWriteState.chargeSystem=input.value;wordWriteState.sample=null;wordWriteState.completed=false;refreshWordWriter();wordWriterMessage('已選擇 '+input.value+' 資料。請選擇要寫入的 Sample 1、2 或 3。')}};
 for(const input of document.querySelectorAll('input[name="word-discharge-source"]'))input.onchange=()=>{if(input.checked&&!input.disabled&&wordWriteState.pageId==='discharge'&&wordWriteState.target){wordWriteState.dischargeSource=Number(input.value);wordWriteState.sample=null;wordWriteState.completed=false;refreshWordWriter();wordWriterMessage('已選擇檔案 '+input.value+'。請選擇要寫入的 Sample 1、2 或 3。')}};
}
