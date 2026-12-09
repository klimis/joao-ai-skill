import fs from 'node:fs/promises';
import {FileBlob,SpreadsheetFile} from '@oai/artifact-tool';
const dir='C:/Users/klimi/Desktop/work/lab/ourdata';
const final=process.argv.includes('--final');
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(`${dir}/data-hub_index_scoreboard_template_2025${final?'_newversion':''}.xlsx`));
const support=process.argv.includes('--support');
const views=support?[['Comments','A1:C7'],['Comments','A8:C12'],['indice','G1:J2'],['categories','A17:C25']]:final?[['framework','A1:F5'],['framework','L1:T5'],['data','A1:F14'],['indice','A1:F2'],['indice','K1:S2'],['developers','A1:E2'],['levels','A1:D3']]:[['framework','A1:F5'],['data','A1:F8']];
for(let i=0;i<views.length;i++){
 const [sheetName,range]=views[i];
 const img=await wb.render({sheetName,range,scale:1,format:'png'});
 await fs.writeFile(`${dir}/tests/${support?'support':final?'final':'baseline'}-${i}.png`,new Uint8Array(await img.arrayBuffer()));
}
console.log(`Rendered ${views.length} views`);
