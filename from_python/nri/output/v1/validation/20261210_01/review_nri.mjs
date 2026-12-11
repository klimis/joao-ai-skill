import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {FileBlob,SpreadsheetFile} from 'file:///C:/Users/klimi/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/@oai/artifact-tool/dist/artifact_tool.mjs';
const dir=path.dirname(fileURLToPath(import.meta.url));
const p=JSON.parse(await fs.readFile(path.join(dir,'edit-plan.json'),'utf8'));
const mode=process.argv[2]||'original';
const file=mode==='original'?p.original:mode==='build'?p.base:path.resolve(dir,'../../export_newversion.xlsx');
const w=await SpreadsheetFile.importXlsx(await FileBlob.load(file));
const letters=n=>{let s='';while(n){n--;s=String.fromCharCode(65+n%26)+s;n=Math.floor(n/26);}return s;};
if(mode==='build'){
 const f=w.worksheets.getItem('framework');f.getRange('A2:U795').clear({applyTo:'contents'});f.getRange(`A2:U${p.framework.length+1}`).values=p.framework;
 for(let i=0;i<p.framework.length;i++)if(p.new_codes.includes(p.framework[i][0]))f.getRange(`A${i+2}:U${i+2}`).format.fill='#C6EFCE';
 const d=w.worksheets.getItem('data');d.getRange('A2:BT136').clear({applyTo:'contents'});
 d.getRange('A2:BT2').values=[['unit code','year',...p.framework.map(f=>f[0])]];d.getRange(`A3:BT${p.rows.length+2}`).values=p.rows;
 d.getRange(`C3:BT${p.rows.length+2}`).setNumberFormat('0.00');
 for(const [sn,edits] of Object.entries(p.edits))for(const [addr,value] of Object.entries(edits)){
  if(value&&typeof value==='object')w.worksheets.getItem(sn).getRange(addr).formulas=[[value.formula]];
  else w.worksheets.getItem(sn).getRange(addr).values=[[value]];
 }
 w.worksheets.getItem('indice').getRange('K2').values=[[p.protected_description]];
 const c=w.worksheets.getItem('Comments');c.getRange('A3:S50').clear({applyTo:'contents'});
 for(let i=0;i<p.notes.length;i++)c.getRange(`A${i+4}`).values=[[p.notes[i]]];
 w.recalculate();await(await SpreadsheetFile.exportXlsx(w)).save(path.join(dir,'candidate.xlsx'));console.log('Authored candidate');
}else{
 const targets=mode==='tail'?[['Comments','A20:H25'],['indice','H1:K2'],['framework','A40:F46'],['framework','A55:F59']]:mode==='original'?[['data','A1:H8'],['framework','A30:F38']]:[['data','A1:J8'],['data','R1:Z8'],['framework','A30:F39'],['framework','N18:U22'],['indice','L1:N2'],['Comments','A4:H7'],['Comments','A8:H12'],['levels','A1:D6']];
 if(mode==='reviewed'){
  const c=w.worksheets.getItem('countries');c.getRange('L2').values=[['Trinidad and Tobago']];w.recalculate();const populated=c.getRange('M2').values[0][0];
  c.getRange('L2').values=[[null]];w.recalculate();const blank=c.getRange('M2').values[0][0];
  if(populated!=='TTO'||blank!=='')throw new Error(JSON.stringify({populated,blank}));
  await fs.writeFile(path.join(dir,'engine-checks.json'),JSON.stringify({populated,blank,passed:true},null,2));
 }
 for(let i=0;i<targets.length;i++){const[sheetName,range]=targets[i];const blob=await w.render({sheetName,range,scale:1,format:'png'});await fs.writeFile(path.join(dir,`${mode}-${i}.png`),new Uint8Array(await blob.arrayBuffer()));}
 console.log(`Rendered ${mode}`);
}
