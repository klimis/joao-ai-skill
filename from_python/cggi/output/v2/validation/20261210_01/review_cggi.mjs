import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {FileBlob,SpreadsheetFile} from 'file:///C:/Users/klimi/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/@oai/artifact-tool/dist/artifact_tool.mjs';
const dir=path.dirname(fileURLToPath(import.meta.url));
const plan=JSON.parse(await fs.readFile(path.join(dir,'edit-plan.json'),'utf8'));
const mode=process.argv[2]||'original';
const input=mode==='original'?plan.original:mode==='build'?plan.base:path.resolve(dir,'../../export_newversion.xlsx');
const w=await SpreadsheetFile.importXlsx(await FileBlob.load(input));
if(mode==='build'){
 const data=w.worksheets.getItem('data');
 data.getRange('A3:Y547').clear({applyTo:'contents'});
 data.getRange(`A3:J${plan.rows.length+2}`).values=plan.rows;
 for(const [sn,edits] of Object.entries(plan.edits)){
  const s=w.worksheets.getItem(sn);
  if(sn==='Comments')s.getRange('A3:S30').clear({applyTo:'contents'});
  for(const [addr,value] of Object.entries(edits)){
   if(value && typeof value==='object')s.getRange(addr).formulas=[[value.formula]];
   else s.getRange(addr).values=[[value]];
  }
 }
 w.recalculate();
 await (await SpreadsheetFile.exportXlsx(w)).save(path.join(dir,'candidate.xlsx'));
 console.log('Authored candidate');
}else{
 const targets=mode==='description'?[['indice','K1:K2'],['Comments','A9:H9']]:mode==='original'?[['data','A1:J8'],['framework','P1:T10']]:[['data','A1:J8'],['framework','P1:T10'],['framework','U9:X13'],['indice','L1:O2'],['Comments','A4:H7'],['Comments','A8:H12']];
 if(mode==='reviewed'){
  const s=w.worksheets.getItem('countries');
  s.getRange('L2').values=[['Azerbaijan']];w.recalculate();
  const populated=s.getRange('M2').values[0][0];
  s.getRange('L2').values=[[null]];w.recalculate();const blank=s.getRange('M2').values[0][0];
  if(populated!=='AZE'||blank!=='')throw new Error(JSON.stringify({populated,blank}));
  await fs.writeFile(path.join(dir,'engine-checks.json'),JSON.stringify({populated,blank,passed:true},null,2));
 }
 for(let i=0;i<targets.length;i++){
  const [sheetName,range]=targets[i];
  const blob=await w.render({sheetName,range,scale:1,format:'png'});
  await fs.writeFile(path.join(dir,`${mode}-${i}.png`),new Uint8Array(await blob.arrayBuffer()));
 }
 console.log(`Rendered ${mode}`);
}
