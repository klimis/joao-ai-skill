import fs from 'node:fs/promises';
import {fileURLToPath} from 'node:url';
import {FileBlob, SpreadsheetFile} from 'file:///C:/Users/klimi/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/@oai/artifact-tool/dist/artifact_tool.mjs';
const root=new URL('../',import.meta.url);
const path=name=>fileURLToPath(new URL(name,root));
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(path('data-hub_Commitment to Development_index_2023_newversion.xlsx')));
console.log((await wb.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!',options:{useRegex:true,maxResults:20},maxChars:1500})).ndjson);
for (const [sheetName,range,file] of [['data scores','A1:K12','saved-data.png'],['data scores','AR2:BA12','saved-last-indicators.png'],['framework','A77:F80','saved-framework.png'],['Comments','A3:A10','saved-notes.png']]) {
 const image=await wb.render({sheetName,range,format:'png',scale:1.2});
 await fs.writeFile(path('tests/'+file),new Uint8Array(await image.arrayBuffer()));
}
console.log('Saved workbook reopened and rendered');
