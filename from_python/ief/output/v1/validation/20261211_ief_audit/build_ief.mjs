import fs from 'node:fs/promises';import path from 'node:path';import {fileURLToPath} from 'node:url';
process.on('uncaughtException',e=>{console.error(e.message);console.error(String(e.stack).split('\n').filter(x=>x.includes('build_ief.mjs')).join('\n'));process.exit(1);});
import {FileBlob,SpreadsheetFile} from 'file:///C:/Users/klimi/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/@oai/artifact-tool/dist/artifact_tool.mjs';
const dir=path.dirname(fileURLToPath(import.meta.url)),p=JSON.parse(await fs.readFile(path.join(dir,'plan.json'),'utf8')),mode=process.argv[2]||'build';
const w=await SpreadsheetFile.importXlsx(await FileBlob.load(mode==='final'?p.output:path.join(dir,'staging.xlsx')));
if(mode==='build'){
 const f=w.worksheets.getItem('framework');f.getRange('A2:X63').values=p.framework;
 for(let i=0;i<p.framework.length;i++){
  const row=p.framework[i],r=i+2;
  if(p.new_codes.includes(row[0])){f.getRange(`A${r}:X${r}`).copyFrom(f.getRange('A61:X61'),'all');f.getRange(`A${r}:X${r}`).values=[row];f.getRange(`A${r}:X${r}`).format.fill='#C6EFCE';f.getRange(`A${r}:X${r}`).format.rowHeight=60;f.getRange(`A${r}:X${r}`).format.verticalAlignment='center';f.getRange(`B${r}:C${r}`).format.wrapText=true;f.getRange(`J${r}:K${r}`).format.wrapText=true;f.getRange(`N${r}`).format.wrapText=true;}
 }
 f.getRange('P7:P18').format.wrapText=true;f.getRange('P1:P63').format.columnWidth=34;
 f.getRange('X2:X63').format.wrapText=true;f.getRange('X1:X63').format.columnWidth=60;
 f.getRange('J1:J63').format.columnWidth=36;f.getRange('K1:K63').format.columnWidth=70;f.getRange('N1:N63').format.columnWidth=35;f.getRange('N2:N63').format.wrapText=true;
 const data=w.worksheets.getItem('data');data.getRange('A3:Y186').clear({applyTo:'contents'});data.getRange('A2:S2').values=[['unit code','year',...p.aggregate_codes]];data.getRange('A3:S186').values=p.rows;
 data.getRange('P2:S186').copyFrom(data.getRange('K2:N186'),'all');data.getRange('A2:S2').values=[['unit code','year',...p.aggregate_codes]];data.getRange('A3:S186').values=p.rows;
 data.getRange('C3:S186').setNumberFormat('0.0');data.getRange('C3:S186').format.horizontalAlignment='right';data.getRange('A3:S186').format.rowHeight=14;data.getRange('C1:S186').format.columnWidth=15;data.freezePanes.freezeRows(2);data.freezePanes.freezeColumns(2);
 for(const[sn,edits]of Object.entries(p.edits))for(const[addr,value]of Object.entries(edits))w.worksheets.getItem(sn).getRange(addr).values=[[value]];
 const country=w.worksheets.getItem('countries');country.getRange('A247:I247').values=[p.country_row];country.getRange('A247:I247').format.font={name:'Arial',size:10};country.getRange('M2').formulas=[['=IF(L2="","",IFNA(VLOOKUP(L2,$G$2:$H$247,2,0),"n/a"))']];
 w.worksheets.getItem('data scaled').getRange('A3:D3').clear({applyTo:'contents'});
 const c=w.worksheets.getItem('Comments');c.getRange('A3:S30').clear({applyTo:'contents'});
 for(let i=0;i<p.notes.length;i++){const r=i+4,range=c.getRange(`A${r}:H${r}`);range.merge();range.values=[[p.notes[i]]];range.format.font={name:'Arial',size:10};range.format.wrapText=true;range.format.rowHeight=18*Math.ceil(p.notes[i].length/85)+12;}
 w.recalculate();console.log((await w.inspect({kind:'table',range:'data!A2:J5',include:'values',tableMaxRows:4,tableMaxCols:10,maxChars:1500})).ndjson);
 await(await SpreadsheetFile.exportXlsx(w)).save(path.join(dir,'authored.xlsx'));console.log('Authored IEF corrections');
}else{
 if(mode==='final'){
  const c=w.worksheets.getItem('countries'),results=[];
  for(const [input,expected]of [['Kosovo','XKX'],['Unlisted test name','n/a'],[null,'']]){
   c.getRange('L2').values=[[input]];w.recalculate();const actual=c.getRange('M2').values[0][0];if(actual!==expected&&!(input===null&&actual===null))throw Error('Country lookup test failed: '+JSON.stringify({input,actual,expected}));results.push({input,actual,expected});
  }
  await fs.writeFile(path.join(dir,'lookup-tests.json'),JSON.stringify(results,null,2));
 }
 const targets=mode==='before'?[['data','A1:I6'],['framework','O1:T9']]:[['framework','A60:F63'],['framework','P1:T8'],['framework','X18:X23'],['Comments','A4:H5'],['framework','J62:N63'],['framework','N35:N36']];
 for(let i=0;i<targets.length;i++){const[sheetName,range]=targets[i],blob=await w.render({sheetName,range,scale:1,format:'png'});await fs.writeFile(path.join(dir,`${mode==='final'?'final-revised':mode}-${i}.png`),new Uint8Array(await blob.arrayBuffer()));}
 console.log('Rendered '+mode);
}
