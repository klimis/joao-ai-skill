import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {createRequire} from 'node:module';
const runtimeRequire=createRequire('C:/Users/klimi/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/runtime-entry.mjs');
const {FileBlob,SpreadsheetFile}=await import(pathToFileURL(runtimeRequire.resolve('@oai/artifact-tool')).href);
const directory=path.resolve(path.dirname(fileURLToPath(import.meta.url)),'..');
const prepared=JSON.parse(await fs.readFile(path.join(directory,'prepared.json'),'utf8'));
const workbook=await SpreadsheetFile.importXlsx(await FileBlob.load(prepared.base));
const data=workbook.worksheets.getItem('data');
const finalColumn=String.fromCharCode(64+prepared.data[1].length);
const rows=prepared.data.length;
for(let r=519;r<rows;r++) data.getRangeByIndexes(r,0,1,13).copyFrom(data.getRange('A3:M3'),'all');
data.getRange(`A2:Y${Math.max(rows,519)}`).clear({applyTo:'contents'});
data.getRangeByIndexes(0,0,rows,prepared.data[1].length).values=prepared.data;
data.getRange(`A3:A${rows}`).setNumberFormat('@');
data.getRange(`B3:B${rows}`).setNumberFormat('0');
data.getRange(`C3:${finalColumn}${rows}`).setNumberFormat('0.###############');
data.getRange(`C3:${finalColumn}${rows}`).format.horizontalAlignment='right';
data.getRange(`A1:A${rows}`).format.columnWidth=18;
data.getRange(`B1:B${rows}`).format.columnWidth=10;
data.getRange(`C1:${finalColumn}${rows}`).format.columnWidth=23;
for(let r=2;r<rows;r++) {
  if(prepared.aggregates.includes(prepared.data[r][0])) data.getRangeByIndexes(r,0,1,prepared.data[1].length).format.fill='#FFF2CC';
}
const framework=workbook.worksheets.getItem('framework');
framework.getRangeByIndexes(0,0,prepared.framework.length,24).values=prepared.framework;
for(let r=1;r<prepared.framework.length;r++) {
  const code=prepared.framework[r][0];
  if(prepared.mapping.MissingComponents.includes(code)) framework.getRangeByIndexes(r,0,1,24).format.fill='#FFC7CE';
  if(code==='IOI_INT') framework.getRangeByIndexes(r,0,1,24).format.fill='#C6EFCE';
}
const indice=workbook.worksheets.getItem('indice');
indice.getRange('D2').values=[[prepared.indice[1][3]]];
indice.getRange('M2').values=[[prepared.indice[1][12]]];
const comments=workbook.worksheets.getItem('Comments');
for(let r=2;r<prepared.comments.length;r++) {
  comments.getRangeByIndexes(r,0,1,19).merge();
  const range=comments.getRangeByIndexes(r,0,1,19);
  range.values=[[prepared.comments[r][0]]];
  range.format.font={name:'Arial',size:10};
  range.format.wrapText=true;
  range.format.rowHeight=42;
}
workbook.recalculate();
for(const [sheetName,range] of [['data',`A1:${finalColumn}9`],['framework','A1:B12'],['Comments','A1:F7'],['indice','A1:F2']]) {
  const preview=await workbook.render({sheetName,range,scale:1,format:'png'});
  await fs.writeFile(path.join(directory,'tests',`authored-${sheetName}.png`),new Uint8Array(await preview.arrayBuffer()));
}
const inspected=await workbook.inspect({kind:'table',range:'data!A2:M6',include:'values,formulas',tableMaxRows:5,tableMaxCols:13,maxChars:4000});
await fs.writeFile(path.join(directory,'tests','artifact-inspection.ndjson'),inspected.ndjson);
const exported=await SpreadsheetFile.exportXlsx(workbook);
await exported.save(path.join(directory,'tests','authored.xlsx'));
console.log(`Authored ${rows-2} rows and ${prepared.codes.length} data components.`);
