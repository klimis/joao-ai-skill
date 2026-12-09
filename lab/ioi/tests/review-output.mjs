import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {createRequire} from 'node:module';
const runtimeRequire=createRequire('C:/Users/klimi/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/runtime-entry.mjs');
const {FileBlob,SpreadsheetFile}=await import(pathToFileURL(runtimeRequire.resolve('@oai/artifact-tool')).href);
const directory=path.resolve(path.dirname(fileURLToPath(import.meta.url)),'..');
const prepared=JSON.parse(await fs.readFile(path.join(directory,'prepared.json'),'utf8'));
const workbook=await SpreadsheetFile.importXlsx(await FileBlob.load(prepared.output));
const aggregateStart=prepared.data.findIndex(r=>r[0]==='EU27')+1;
const views=[['data','A1:M9','data'],['data',`A${aggregateStart-1}:M${aggregateStart+2}`,'aggregates'],['framework','A1:F12','framework'],['Comments','A1:S7','comments'],['indice','A1:F2','indice']];
for(const [sheetName,range,label] of views) {
  const preview=await workbook.render({sheetName,range,scale:1,format:'png'});
  await fs.writeFile(path.join(directory,'tests',`final-${label}.png`),new Uint8Array(await preview.arrayBuffer()));
}
const scans=[];
for(const range of [`data!A1:M${prepared.data.length}`,'framework!A1:X12','indice!A1:S2','Comments!A1:S7']) {
  const result=await workbook.inspect({kind:'match',range,searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!',options:{useRegex:true,maxResults:30},maxChars:3000});
  scans.push({range,result:result.ndjson});
}
await fs.writeFile(path.join(directory,'tests','final-artifact-scans.json'),JSON.stringify(scans,null,2));
console.log('Reopened and rendered the final packaged workbook.');
