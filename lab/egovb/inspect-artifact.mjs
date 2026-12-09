import fs from 'node:fs/promises';
import {fileURLToPath} from 'node:url';
import {FileBlob,SpreadsheetFile} from '@oai/artifact-tool';
const dir=new URL('.',import.meta.url);
const file=process.argv[2]??'data-hub_index_scoreboard_template_eGovernment Benchmark 2024.xlsx';
const prefix=process.argv[2]?'final':'before';
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(fileURLToPath(new URL(file,dir))));
console.log((await wb.inspect({kind:'region',sheetId:'data',range:'A1:G6',maxChars:1600,tableMaxRows:6,tableMaxCols:7})).ndjson);
await fs.mkdir(new URL('tests/',dir),{recursive:true});
for (const [sheet,range] of (prefix==='final'?[['data','A1:F7'],['framework','A6:F11'],['breakdowns','A1:C13'],['levels','A1:C6'],['Comments','A4:A8']]:[['data','A1:G7'],['framework','A1:F7'],['breakdowns','A1:C4']])){
 const image=await wb.render({sheetName:sheet,range,scale:1.4,format:'png'});
 await fs.writeFile(new URL(`tests/${prefix}-${sheet}.png`,dir),new Uint8Array(await image.arrayBuffer()));
}
