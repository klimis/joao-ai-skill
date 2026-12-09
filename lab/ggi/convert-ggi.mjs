import fs from 'node:fs/promises';
import path from 'node:path';
import {createRequire} from 'node:module';
import {pathToFileURL} from 'node:url';
const require=createRequire(import.meta.url);
const deps=path.join(process.env.USERPROFILE,'.cache/codex-runtimes/codex-primary-runtime/dependencies/node');
const {Workbook, SpreadsheetFile}=await import(pathToFileURL(require.resolve('@oai/artifact-tool',{paths:[deps]})).href);
const dir=path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/,'$1'));
const p=JSON.parse(await fs.readFile(path.join(dir,'tests/prepared.json'),'utf8'));
const wb=Workbook.create();
for(const name of ['framework','data','indice','Comments'])wb.worksheets.add(name);
async function render(sheet,range,file){try{const b=await wb.render({sheetName:sheet,range,scale:1,format:'png'});await fs.writeFile(path.join(dir,'tests',file),new Uint8Array(await b.arrayBuffer()));}catch(e){console.log('Render limitation',sheet,String(e).slice(0,200));}}
const fw=wb.worksheets.getItem('framework');
fw.getRange('A1:X70').values=p.framework;
const data=wb.worksheets.getItem('data');
// Full-size Artifact Tool export exceeded its 4 GB JS heap. Author metadata
// and a representative data preview here; the native package adapter streams
// the complete matrix and exact CSV numeric literals without this limitation.
data.getRange('A1:BS10').values=p.data.slice(0,10);
const n=p.data.length;
// Package these authored values into the native template with package-ggi.py.
// This retains the original native styles without formatting a million cells.
wb.worksheets.getItem('indice').getRange('R2').values=[[p.methodNote]];
const comments=wb.worksheets.getItem('Comments');
comments.getRange('A4:A8').values=p.comments;
wb.recalculate();
console.log((await wb.inspect({kind:'table',range:'data!A2:AD5',tableMaxRows:4,tableMaxCols:30,maxChars:2000})).ndjson);
await (await SpreadsheetFile.exportXlsx(wb)).save(path.join(dir,'tests/authored.xlsx'));
console.log('Authored workbook saved');
