import fs from 'node:fs/promises';import path from 'node:path';import {fileURLToPath} from 'node:url';
import {FileBlob,SpreadsheetFile} from 'file:///C:/Users/klimi/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/@oai/artifact-tool/dist/artifact_tool.mjs';
const dir=path.dirname(fileURLToPath(import.meta.url)),p=JSON.parse(await fs.readFile(path.join(dir,'plan.json'),'utf8')),mode=process.argv[2]||'build';
const w=await SpreadsheetFile.importXlsx(await FileBlob.load(['before','final','fix','targeted'].includes(mode)?p.output:p.base));
if(mode==='fix'){
 w.worksheets.getItem('data scaled').getRange('C3:D3').clear({applyTo:'contents'});
 const note=p.notes[8].includes('Two obsolete broken scaling examples')?p.notes[8]:p.notes[8]+' Two obsolete broken scaling examples were cleared.';p.notes[8]=note;
 w.worksheets.getItem('Comments').getRange('A12').values=[[note]];w.recalculate();
 const edits={'data scaled':{C3:null,D3:null},Comments:{A12:note},framework:{}};
 for(let i=0;i<p.framework.length;i++)if(['I41','I42'].includes(p.framework[i][0])){
  const row=p.framework[i],r=i+2;row[12]='online news traffic per inhabitant';row[2]=row[1]+' measured per inhabitant. The precise traffic-count unit is not established from the supplied workbook.';
  for(const [addr,value]of [[`C${r}`,row[2]],[`M${r}`,row[12]]]){w.worksheets.getItem('framework').getRange(addr).values=[[value]];edits.framework[addr]=value;}
 }
 await fs.writeFile(path.join(dir,'plan.json'),JSON.stringify(p,null,2));await fs.writeFile(path.join(dir,'targeted-edits.json'),JSON.stringify(edits,null,2));console.log('Authored targeted formula cleanup');
}else if(mode==='build'){
 const f=w.worksheets.getItem('framework');f.getRange('A2:U77').unmerge();f.getRange('A2:U77').clear({applyTo:'contents'});f.getRange('A2:U57').values=p.framework;
 f.getRange('B1:B57').format.columnWidth=45;f.getRange('C1:C57').format.columnWidth=65;f.getRange('J1:J57').format.columnWidth=40;f.getRange('M1:M57').format.columnWidth=34;f.getRange('U1:U57').format.columnWidth=54;
 f.getRange('B2:C57').format.wrapText=true;f.getRange('J2:J57').format.wrapText=true;f.getRange('M2:M57').format.wrapText=true;f.getRange('U2:U57').format.wrapText=true;
 for(let i=0;i<p.framework.length;i++){
  const row=p.framework[i],r=i+2;f.getRange(`A${r}:U${r}`).format.rowHeight=15*Math.ceil(Math.max(String(row[1]||'').length/45,String(row[2]||'').length/65,2))+5;
  if(p.new_codes.includes(row[0]))f.getRange(`A${r}:U${r}`).format.fill='#C6EFCE';
 }
 const data=w.worksheets.getItem('data');data.getUsedRange().clear({applyTo:'contents'});data.getRange('A2:Q2').values=[['unit code','year',...p.codes]];data.getRange('A3:Q4322').values=p.rows;
 data.getRange('A1:Q4322').format.font={name:'Arial',size:10};data.getRange('A1:Q4322').format.rowHeight=14;data.getRange('A1:Q2').format.rowHeight=22;data.getRange('A1:Q2').format.fill='#EF7D26';data.getRange('A1:Q2').format.font={name:'Arial',size:10,bold:true};
 data.getRange('A1:A4322').format.columnWidth=12;data.getRange('B1:B4322').format.columnWidth=12;data.getRange('C1:Q4322').format.columnWidth=14;data.getRange('C3:Q4322').setNumberFormat('0.00');data.getRange('C3:Q4322').format.horizontalAlignment='right';data.freezePanes.freezeRows(2);data.freezePanes.freezeColumns(2);
 for(const[sn,edits]of Object.entries(p.edits))for(const[addr,value]of Object.entries(edits))w.worksheets.getItem(sn).getRange(addr).values=[[value]];
 w.worksheets.getItem('indice').getRange('K2').values=[[p.protected_description]];
 const c=w.worksheets.getItem('Comments');c.getRange('A3:S50').clear({applyTo:'contents'});
 for(let i=0;i<p.notes.length;i++){const r=i+4,range=c.getRange(`A${r}:H${r}`);range.merge();range.values=[[p.notes[i]]];range.format.wrapText=true;range.format.font={name:'Arial',size:10};range.format.rowHeight=18*Math.ceil(p.notes[i].length/85)+12;}
 w.worksheets.getItem('data scaled').getRange('C3:D3').clear({applyTo:'contents'});w.recalculate();await(await SpreadsheetFile.exportXlsx(w)).save(path.join(dir,'authored.xlsx'));console.log('Authored DHL redo');
}else{
 const targets=mode==='targeted'?[['framework','B31:D32'],['Comments','A12:H12']]:mode==='before'?[['framework','A1:F14'],['data','A1:I7']]:[['framework','A1:F17'],['framework','K2:Q9'],['framework','A25:F32'],['data','A1:I7'],['data','J1:Q7'],['Comments','A4:H7'],['Comments','A8:H14'],['indice','L1:O2']];
 for(let i=0;i<targets.length;i++){const[sheetName,range]=targets[i],blob=await w.render({sheetName,range,scale:1,format:'png'});await fs.writeFile(path.join(dir,`${mode}-${i}.png`),new Uint8Array(await blob.arrayBuffer()));}
 console.log('Rendered '+mode);
}
