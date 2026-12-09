import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath} from 'node:url';
import {FileBlob,SpreadsheetFile} from 'file:///C:/Users/klimi/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/@oai/artifact-tool/dist/artifact_tool.mjs';
const run=fileURLToPath(new URL('./',import.meta.url));
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(path.join(run,'verified-candidate.xlsx')));
for(const [sheetName,range,file] of [
 ['data','A1:K12','saved-data.png'],['data','A267:K268','saved-kosovo.png'],['framework','A18:F24','saved-governance.png'],
 ['framework','A43:D49','saved-labels.png'],['Comments','A3:A8','saved-notes.png']]){
 const image=await wb.render({sheetName,range,format:'png',scale:1.2});
 await fs.writeFile(path.join(run,file),new Uint8Array(await image.arrayBuffer()));
}
console.log((await wb.inspect({kind:'match',searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!',options:{useRegex:true,maxResults:10},maxChars:1200})).ndjson);
console.log('Packaged workbook reopened and visually rendered');
