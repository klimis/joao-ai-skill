import fs from 'node:fs/promises';
import {fileURLToPath} from 'node:url';
import {FileBlob,SpreadsheetFile} from '@oai/artifact-tool';
const base=process.argv.includes('--base');
const name=base?'data-hub_Public Integrity_index_2024.xlsx':'data-hub_Public Integrity_index_2024_newversion.xlsx';
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(fileURLToPath(new URL('../'+name,import.meta.url))));
for(const [sheetName,range,label] of [['data scores','A1:K10','data'],['framework','A14:F20','framework']]){
 const blob=await wb.render({sheetName,range,scale:1,format:'png'});
 await fs.writeFile(new URL(`./${base?'base-':''}${label}.png`,import.meta.url),new Uint8Array(await blob.arrayBuffer()));
}
