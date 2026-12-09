import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {createRequire} from 'node:module';
const requireRuntime=createRequire('C:/Users/klimi/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/runtime-entry.mjs');
const {FileBlob,SpreadsheetFile}=await import(pathToFileURL(requireRuntime.resolve('@oai/artifact-tool')).href);
const directory=path.dirname(fileURLToPath(import.meta.url));
const p=JSON.parse(await fs.readFile(path.join(directory,'prepared.json'),'utf8'));
const workbook=await SpreadsheetFile.importXlsx(await FileBlob.load(p.Base));
const columnName=n=>{let s='';while(n){n--;s=String.fromCharCode(65+n%26)+s;n=Math.floor(n/26);}return s;};
if(process.argv.includes('--preview')) {
  for(const [sheetName,range,label] of [['data scores','A1:L7','data'],['framework','A1:F8','framework']]) {
    const preview=await workbook.render({sheetName,range,scale:1,format:'png'});
    await fs.writeFile(path.join(directory,'tests',`base-${label}.png`),new Uint8Array(await preview.arrayBuffer()));
  }
  console.log('Rendered the current LPI base before editing.');
  process.exit(0);
}
const frame=workbook.worksheets.getItem('framework');
for(let r=384;r<p.Sheets.framework.length;r++) frame.getRangeByIndexes(r,0,1,21).copyFrom(frame.getRange('A2:U2'),'all');
for(const [name,values] of Object.entries(p.Sheets)) {
  const sheet=workbook.worksheets.getItem(name);
  if(name==='data scores') sheet.getUsedRange().clear({applyTo:'contents'});
  sheet.getRangeByIndexes(0,0,values.length,values[0].length).values=values;
}
const missing=new Set(p.Mapping.MissingComponents);
const fresh=new Set(p.Mapping.NewComponents);
for(let r=1;r<p.Sheets.framework.length;r++) {
  const code=p.Sheets.framework[r][0];
  if(missing.has(code)) frame.getRangeByIndexes(r,0,1,21).format.fill='#FFC7CE';
  if(fresh.has(code)) frame.getRangeByIndexes(r,0,1,21).format.fill='#C6EFCE';
}
frame.getRange('B385:C395').format.wrapText=true;
frame.getRange('A385:F395').format.autofitRows();
const data=workbook.worksheets.getItem('data scores');
const lastColumn=columnName(p.Sheets['data scores'][0].length);
const lastRow=p.Sheets['data scores'].length;
data.getRange(`A2:${lastColumn}${lastRow}`).format.font={name:'Arial',size:10,color:'#000000'};
data.getRange(`A2:${lastColumn}${lastRow}`).format.rowHeight=14;
data.getRange(`A1:${lastColumn}2`).format={fill:'#EF7D29',font:{name:'Arial',size:10,bold:true,color:'#FFFFFF'}};
data.getRange(`A1:A${lastRow}`).format.columnWidth=12;
data.getRange(`B1:B${lastRow}`).format.columnWidth=9;
data.getRange(`C1:${lastColumn}${lastRow}`).format.columnWidth=23;
data.getRange(`C3:${lastColumn}${lastRow}`).setNumberFormat('0.###############');
data.getRange(`C3:${lastColumn}${lastRow}`).format.horizontalAlignment='right';
data.getRange(`B3:B${lastRow}`).setNumberFormat('0');
data.freezePanes.freezeRows(2); data.freezePanes.freezeColumns(2);
const indice=workbook.worksheets.getItem('indice');
indice.getRange('G2:S2').format.wrapText=true;
indice.getRange('A2:S2').format.rowHeight=150;
const comments=workbook.worksheets.getItem('Comments');
comments.getRange('A1:S1').merge();comments.getRange('A1:S1').values=[['Comments']];
comments.getRange('A1:S1').format={fill:'#004494',font:{name:'Arial',size:24,color:'#FFFFFF'},rowHeight:40};
for(let r=2;r<p.Sheets.Comments.length;r++) {
  const range=comments.getRangeByIndexes(r,0,1,19);range.merge();range.values=[[p.Sheets.Comments[r][0]]];
  range.format={font:{name:'Arial',size:10,color:'#000000'},wrapText:true,rowHeight:42};
}
workbook.recalculate();
const exported=await SpreadsheetFile.exportXlsx(workbook);
await exported.save(path.join(directory,'tests','authored.xlsx'));
console.log(`Authored ${lastRow-2} rows and ${p.DataCodes.length} data columns.`);
