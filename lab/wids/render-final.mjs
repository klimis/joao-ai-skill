import fs from 'node:fs/promises';
import {fileURLToPath} from 'node:url';
import {FileBlob,SpreadsheetFile} from '@oai/artifact-tool';
const dir=new URL('.',import.meta.url);
const plan=JSON.parse(await fs.readFile(new URL('conversion-plan.json',dir),'utf8'));
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(fileURLToPath(new URL(plan.base.replace(/\.xlsx$/,'_newversion.xlsx'),dir))));
for(const [name,range] of [['framework','A1:F7'],['data','A14:H20']]){
 const pic=await wb.render({sheetName:name,range,scale:1,format:'png'});
 await fs.writeFile(new URL(`tests/final-${name}.png`,dir),new Uint8Array(await pic.arrayBuffer()));
}
console.log('Saved output rendered.');
