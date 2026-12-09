import fs from 'node:fs/promises';
import {fileURLToPath} from 'node:url';
import {FileBlob,SpreadsheetFile} from '@oai/artifact-tool';
const root=new URL('../',import.meta.url);
const name='data-hub_index_scoreboard_template_Mobile Connectivity Index 2024_newversion.xlsx';
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(fileURLToPath(new URL(name,root))));
console.log((await wb.inspect({kind:'table',range:'data!A2:H5',include:'values',tableMaxRows:4,tableMaxCols:8,maxChars:2000})).ndjson);
for(const [sheetName,range,label] of [['data','S2:AB12','indicators'],['levels','A1:D5','levels']]){
 const preview=await wb.render({sheetName,range,scale:1,format:'png'});
 await fs.writeFile(new URL(`./${label}.png`,import.meta.url),new Uint8Array(await preview.arrayBuffer()));
}
