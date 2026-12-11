import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {FileBlob,SpreadsheetFile} from 'file:///C:/Users/klimi/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/@oai/artifact-tool/dist/artifact_tool.mjs';
const run=path.dirname(fileURLToPath(import.meta.url));
const plan=JSON.parse(await fs.readFile(path.join(run,'edit-plan.json'),'utf8'));
const mode=process.argv[2]||'original';
const file=mode==='build'?plan.base:mode==='reviewed'?plan.output:plan.export;
console.log('Loading',file);
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(file));
if(mode==='build'){
 const fw=wb.worksheets.getItem('framework');fw.getRange('A2:U795').clear({applyTo:'contents'});fw.getRange('A2:U38').values=plan.framework;
 const data=wb.worksheets.getItem('data');data.getRange('A2:AL581').clear({applyTo:'contents'});data.getRange('A2:AL581').values=plan.data;
 for(const [name,edits]of Object.entries(plan.edits))for(const [ref,v]of Object.entries(edits)){
  const range=wb.worksheets.getItem(name).getRange(ref);
  if(v===null)range.clear({applyTo:'contents'});else range.values=[[v]];
 }
 const notes=wb.worksheets.getItem('Comments');notes.getRange('A3:S100').clear({applyTo:'contents'});notes.getRange(`A4:A${plan.comments.length+3}`).values=plan.comments;
 wb.worksheets.getItem('countries').getRange('M2').formulas=[['=IF(L2="","",VLOOKUP(L2,$G$2:$H$246,2,0))']];
 for(const name of ['countries','(list)']){
  const sheet=wb.worksheets.getItem(name);const rows=sheet.getUsedRange().values;
  for(let r=0;r<rows.length;r++)for(let c=0;c<rows[r].length;c++)if(typeof rows[r][c]==='string'&&/^(xxk|xkk|xkx)$/i.test(rows[r][c]))sheet.getCell(r,c).values=[['XKX']];
 }
 wb.recalculate();const out=await SpreadsheetFile.exportXlsx(wb);await out.save(plan.candidate);console.log('Candidate authored');
}else{
 if(mode==='reviewed'){
  const countries=wb.worksheets.getItem('countries');countries.getRange('L2').values=[['Democratic Republic of the Congo']];wb.recalculate();
  const mapped=countries.getRange('M2').values[0][0];countries.getRange('L2').values=[[null]];wb.recalculate();const blank=countries.getRange('M2').values[0][0];
  if(mapped!=='COD'||(blank!==''&&blank!==null))throw Error('Country lookup engine check failed: '+JSON.stringify({mapped,blank}));
  await fs.writeFile(path.join(run,'engine-checks.json'),JSON.stringify({countryLookup:{mapped,blank},artifactEngine:true,nativeExcel:false},null,2));
 }
 const ranges=mode==='original'?[['data','A1:L8'],['framework','K1:Q8']]:[['data','A1:J8'],['data','A40:F46'],['framework','A1:F7'],['framework','K1:Q10'],['framework','N18:U22'],['indice','L1:N2'],['levels','A1:D6'],['Comments','A4:H7']];
 for(const [i,[sheetName,range]]of ranges.entries()){
  const result=await wb.render({sheetName,range,scale:1,format:'png'});await fs.writeFile(path.join(run,`${mode}-${i}.png`),new Uint8Array(await result.arrayBuffer()));
 }
 console.log((await wb.inspect({kind:'region',sheetId:'data',range:'A1:J6',maxChars:2200,tableMaxRows:6,tableMaxCols:10})).ndjson);
}
