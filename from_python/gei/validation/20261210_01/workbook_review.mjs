import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {FileBlob, SpreadsheetFile} from 'file:///C:/Users/klimi/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/@oai/artifact-tool/dist/artifact_tool.mjs';
const run = path.dirname(fileURLToPath(import.meta.url));
const root=path.resolve(run,'../..');
const mode=process.argv[2]||'before';
const plan=mode==='before'?null:JSON.parse(await fs.readFile(path.join(run,'edit-plan.json'),'utf8'));
const file=mode==='after'?plan.output:mode==='build'?plan.base:path.join(root,(await fs.readdir(root)).find(f=>f.endsWith('.xlsx')&&!f.includes('_newversion')));
console.log('Loading',file);
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(file));
function letter(n){let out='';for(;n;n=Math.floor((n-1)/26))out=String.fromCharCode(65+(n-1)%26)+out;return out;}
if(mode==='build'){
 const fw=wb.worksheets.getItem('framework');
 fw.getRange('A2:U'+Math.max(115,plan.framework.length+1)).clear({applyTo:'contents'});
 fw.getRange(`A2:U${plan.framework.length+1}`).values=plan.framework;
 for(let i=0;i<plan.framework.length;i++){
  const c=plan.framework_colors[plan.framework[i][0]];
  if(c!=='neutral')fw.getRange(`A${i+2}:U${i+2}`).format.fill=c==='red'?'#FFC7CE':'#C6EFCE';
 }
 fw.getRange('A1:A'+(plan.framework.length+1)).format.columnWidth=27;
 fw.getRange('M1:M'+(plan.framework.length+1)).format.columnWidth=55;
 fw.getRange('U1:U'+(plan.framework.length+1)).format.columnWidth=75;
 fw.getRange(`B2:U${plan.framework.length+1}`).format.wrapText=true;
 const data=wb.worksheets.getItem('data');
 data.getRange('A2:DL30').clear({applyTo:'contents'});
 data.getRange(`A2:${letter(plan.data[0].length)}${plan.data.length+1}`).values=plan.data;
 data.getRange(`C2:${letter(plan.data[0].length)}30`).format.columnWidth=22;
 data.getRange(`C2:${letter(plan.data[0].length)}2`).format.wrapText=true;
 data.getRange('A2:AW2').format.rowHeight=30;
 const eu=plan.data.findIndex(r=>r[0]==='EU27')+2;
 data.getRange(`A${eu}:AW${eu}`).format.fill='#FFF2CC';
 const indice=wb.worksheets.getItem('indice');
 indice.getRange('A2:S2').values=[plan.indice_row];
 for(const [sheet,edits] of Object.entries(plan.edits))for(const [cell,value]of Object.entries(edits))wb.worksheets.getItem(sheet).getRange(cell).values=[[value]];
 const comments=wb.worksheets.getItem('Comments');
 comments.getRange(`A4:A${plan.comments.length+3}`).values=plan.comments;
 comments.getRange(`A4:A${plan.comments.length+3}`).format.wrapText=true;
 wb.worksheets.getItem('breakdowns').getRange('A2:C11').clear({applyTo:'contents'});
 wb.worksheets.getItem('countries').getRange('M2').formulas=[['=IF(L2="","",VLOOKUP(L2,$G$2:$H$246,2,0))']];
 for(const sheetName of ['countries','(list)']){
  const sheet=wb.worksheets.getItem(sheetName);
  const range=sheet.getUsedRange();const values=range.values;
  for(let r=0;r<values.length;r++)for(let c=0;c<values[r].length;c++)if(typeof values[r][c]==='string'&&/^(xxk|xkk|xkx)$/i.test(values[r][c]))sheet.getCell(r,c).values=[['XKX']];
 }
 wb.recalculate();
 const output=await SpreadsheetFile.exportXlsx(wb);await output.save(plan.candidate);
 console.log('Authored candidate',plan.candidate);process.exit(0);
}
console.log((await wb.inspect({kind:'region',sheetId:'data',range:'A1:M6',maxChars:2500,tableMaxRows:6,tableMaxCols:13})).ndjson);
if(mode==='after'&&!process.argv[3]){
 const countries=wb.worksheets.getItem('countries');
 countries.getRange('L2').values=[['Austria']];wb.recalculate();
 const populated=countries.getRange('M2').values[0][0];
 countries.getRange('L2').values=[[null]];wb.recalculate();
 const empty=countries.getRange('M2').values[0][0];
 console.log('Lookup engine test',JSON.stringify({populated,empty}));
 if(populated!=='AUT'||(empty!==''&&empty!==null))throw Error('Lookup engine test failed');
 await fs.writeFile(path.join(run,'engine-checks.json'),JSON.stringify({artifact_engine:'passed',countryLookup:{populated,empty},nativeExcel:false},null,2));
}
const views=mode==='after'?[['data','A1:I8'],['framework','A20:F27'],['framework','M22:Q26'],['levels','A1:D6'],['indice','A1:F2'],['Comments','A4:H8']]:[['data','A1:M8'],['framework','A1:F10']];
for (const [i,[sheet,range]] of views.entries()) {
 if(process.argv[3]&&sheet!==process.argv[3])continue;
 const image=await wb.render({sheetName:sheet,range,scale:1,format:'png'});
 await fs.writeFile(path.join(run,`${mode==='after'?'reviewed':'original'}-${sheet}-${mode==='after'?i:''}.png`),new Uint8Array(await image.arrayBuffer()));
}
console.log('Original previews saved.');
