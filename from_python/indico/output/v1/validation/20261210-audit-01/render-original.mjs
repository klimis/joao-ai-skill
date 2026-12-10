import fs from 'node:fs/promises';
import path from 'node:path';
import {FileBlob,SpreadsheetFile} from 'file:///C:/Users/klimi/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/@oai/artifact-tool/dist/artifact_tool.mjs';
const run=path.dirname(new URL(import.meta.url).pathname).replace(/^\/C:/,'C:');
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(path.resolve(run,'../../export.xlsx')));
for(const [sheetName,range,name] of [['data','A1:K9','original-data'],['framework','A55:F65','original-framework']]){
 const image=await wb.render({sheetName,range,format:'png',scale:1.2});
 await fs.writeFile(path.join(run,name+'.png'),new Uint8Array(await image.arrayBuffer()));
}
console.log('Original previews saved');
