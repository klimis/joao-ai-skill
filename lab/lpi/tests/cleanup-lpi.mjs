import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {createRequire} from 'node:module';
const requireRuntime=createRequire('C:/Users/klimi/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/runtime-entry.mjs');
const {FileBlob,SpreadsheetFile}=await import(pathToFileURL(requireRuntime.resolve('@oai/artifact-tool')).href);
const directory=path.dirname(fileURLToPath(import.meta.url));
const p=JSON.parse(await fs.readFile(path.join(directory,'cleanup-plan.json'),'utf8'));
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(process.argv.includes('--review') ? p.Output : p.Input));
const columnName=n=>{let s='';while(n){n--;s=String.fromCharCode(65+n%26)+s;n=Math.floor(n/26);}return s;};
if(process.argv.includes('--review')) {
  console.log((await wb.inspect({kind:'sheet',include:'id,name',maxChars:2500})).ndjson);
  console.log((await wb.inspect({kind:'table',range:'data!A1:M5',include:'values,formulas',tableMaxRows:5,tableMaxCols:13,maxChars:4000})).ndjson);
  const image=await wb.render({sheetName:'data',range:'A1:M7',scale:1,format:'png'});
  await fs.writeFile(path.join(directory,'cleanup-final-data.png'),new Uint8Array(await image.arrayBuffer()));
} else {
  const sheet=wb.worksheets.getItem(p.OldDataSheet);
  const before=await wb.render({sheetName:p.OldDataSheet,range:'A1:F7',scale:1,format:'png'});
  await fs.writeFile(path.join(directory,'cleanup-before-data.png'),new Uint8Array(await before.arrayBuffer()));
  if(process.argv.includes('--preview')) { console.log('Rendered the saved LPI data before editing.'); process.exit(0); }
  for(let i=0;i<p.RetainedColumns.length;i++) {
    const old=p.RetainedColumns[i]-1;
    if(old!==i) sheet.getRangeByIndexes(0,i,p.MaxRow,1).copyFrom(sheet.getRangeByIndexes(0,old,p.MaxRow,1),'all');
  }
  sheet.getRangeByIndexes(0,p.RetainedColumns.length,p.MaxRow,p.MaxColumn-p.RetainedColumns.length).clear({applyTo:'all'});
  sheet.getRangeByIndexes(0,0,p.Values.length,p.RetainedColumns.length).values=p.Values;
  wb.recalculate();
  const result=await SpreadsheetFile.exportXlsx(wb);
  await result.save(path.join(directory,'cleanup-authored.xlsx'));
  console.log(`Authored compact data A1:${columnName(p.RetainedColumns.length)}${p.MaxRow}; native packaging preserves the retained cells' original formatting and workbook features.`);
}
