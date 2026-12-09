import fs from 'node:fs/promises';
import {fileURLToPath} from 'node:url';
import {FileBlob,SpreadsheetFile} from '@oai/artifact-tool';
const path=fileURLToPath(new URL('../data-hub_index_scoreboard_template_Happy Planet Index 2024 source_newversion.xlsx',import.meta.url));
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(path));
for(const [sheetName,range] of [['data','A1:F12'],['framework','A1:F7'],['levels','A1:D3']]){
 const blob=await wb.render({sheetName,range,scale:1,format:'png'});
 await fs.writeFile(new URL(`./${sheetName}.png`,import.meta.url),new Uint8Array(await blob.arrayBuffer()));
}
