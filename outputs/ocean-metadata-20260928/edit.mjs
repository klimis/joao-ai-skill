import fs from 'node:fs/promises';
import {FileBlob,SpreadsheetFile} from '@oai/artifact-tool';
const dir=import.meta.dirname;
const inputs=JSON.parse(await fs.readFile(`${dir}/inputs.json`,'utf8'));
const sources=inputs['temp-descriptors.xlsx'].rows.slice(1).filter(s=>s[0]);
const aliases={
 'Aquaitc food production in the EU':'Aquatic food production',
 'Value Added at factor cost of Blue Economy':'Value added at factor cost',
 'Contribution of the Blue Economy to the total MS economy':'Contribution to national economies',
 'Labour productivity of blue economy sectors':'Labour productivity',
 'Offshore renewable energy generation capacity':'Offshore renewable energy capacity',
 'Aquatic food self-sufficiency ratio':'Aquatic food self-sufficiency',
 'Labour producvitity in coastal regions':'Labour productivity in coastal regions',
 'Economic motivation for raising coastal flood defenses':'Economic motivation for raising coastal flood defences',
 'Future return period of present day 100 year event for different warming levels':'Future return period of present-day 100-year coastal extreme events',
 'Greenhouse-gas emissions in coastal region':'Greenhouse-gas emissions in coastal regions',
 'Ports passanger and freight flows':'Port passenger and freight flows',
 'Consumer Values':'Consumer values'
};
const matches=[]; const used=new Set();
for(const [file,obj] of Object.entries(inputs)){
 if(file.startsWith('temp'))continue;
 const rows=obj.rows;
 for(let i=1;i<rows.length;i++){
  if(!rows[i][2])continue;
  const label=aliases[rows[i][2]]??rows[i][2];
  const found=sources.filter(s=>s[0]===label&&s[3]===rows[i][0]);
  if(found.length===1){matches.push({file,row:i+1,oldLabel:rows[i][2],label:found[0][0],priority:rows[i][0],description:found[0][1],measurement:found[0][2]});used.add(found[0][0]);}
  else throw Error(`Unmatched target ${file} ${i+1} ${rows[i][2]}`);
 }
}
console.log('UNMATCHED SOURCE',JSON.stringify(sources.filter(s=>!used.has(s[0])).map(s=>s[0])));
console.log('COUNTS',Object.keys(inputs).filter(f=>!f.startsWith('temp')).map(f=>[f,matches.filter(m=>m.file===f).length]));
await fs.writeFile(`${dir}/matches.json`,JSON.stringify(matches,null,2));
if(matches.length!==28||used.size!==28)throw Error('Expected one-to-one mapping for all 28 descriptors');
if(process.argv.includes('--inspect')){
 const wb=await SpreadsheetFile.importXlsx(await FileBlob.load('C:/Users/klimi/Desktop/ocean/Priority 1 - New.xlsx'));
 console.log((await wb.inspect({kind:'sheet',include:'id,name',maxChars:2000})).ndjson);
 console.log(wb.help('range.insert',{include:'index,notes,examples',maxChars:4000}).ndjson);
 await fs.writeFile(`${dir}/before.png`,new Uint8Array(await (await wb.render({sheetName:'Metadata',range:'C1:F4',scale:1})).arrayBuffer()));
}
if(process.argv.includes('--previews')||process.argv.includes('--edit')){
 for(let i=2;i<=4;i++){
  const file=`Priority ${i} - New.xlsx`;
  const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(`${dir}/meta${i}.zip`));
  const s=wb.worksheets.getItem('Metadata');
  if(process.argv.includes('--edit')){
   if(i!==3){
    const rows=inputs[file].rows.length,cols=inputs[file].rows[0].length;
    for(let c=cols-1;c>=4;c--)s.getRangeByIndexes(0,c+1,rows,1).copyFrom(s.getRangeByIndexes(0,c,rows,1),'all');
    s.getRangeByIndexes(0,4,rows,1).copyFrom(s.getRangeByIndexes(0,3,rows,1),'all');
    s.getRangeByIndexes(0,4,rows,1).clear({applyTo:'contents'});
    s.getRange('E1').values=[['measurement']];
    s.getRange('E:E').format.columnWidth=60;
   }
   for(const m of matches.filter(m=>m.file===file))s.getRange(`C${m.row}:E${m.row}`).values=[[m.label,m.description,m.measurement]];
   wb.recalculate();
   for(const m of matches.filter(m=>m.file===file)){
    if(JSON.stringify(s.getRange(`C${m.row}:E${m.row}`).values[0])!==JSON.stringify([m.label,m.description,m.measurement]))throw Error('Verification failed');
   }
   await (await SpreadsheetFile.exportXlsx(wb)).save(`${dir}/staged${i}.xlsx`);
  }
  const prefix=process.argv.includes('--edit')?'after':'before';
  await fs.writeFile(`${dir}/${prefix}${i}.png`,new Uint8Array(await (await wb.render({sheetName:'Metadata',range:'C1:F3',scale:1})).arrayBuffer()));
  console.log(prefix,i,'done');
 }
}
