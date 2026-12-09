import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {createRequire} from 'node:module';
const runtimeRequire=createRequire('C:/Users/klimi/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/runtime-entry.mjs');
const {FileBlob,SpreadsheetFile}=await import(pathToFileURL(runtimeRequire.resolve('@oai/artifact-tool')).href);
const directory=path.resolve(path.dirname(fileURLToPath(import.meta.url)),'..');
const p=JSON.parse(await fs.readFile(path.join(directory,'prepared.json'),'utf8'));
const workbook=await SpreadsheetFile.importXlsx(await FileBlob.load(p.Output));
const euRow=p.Sheets.data.findIndex(r=>r[0]==='EU27')+1;
const views=[['data','A1:S8','data'],['data',`A${euRow-1}:G${euRow+1}`,'aggregate'],['framework','A1:F19','framework-top'],['framework','A33:F54','framework-indicators'],['indice','A1:F2','indice'],['indice','G1:K2','indice-sources'],['developers','A1:E2','developers'],['categories','A1:D22','categories'],['levels','A1:D5','levels'],['data scaled','A1:D3','scaled'],['breakdowns','A1:C4','breakdowns'],['Comments','A1:S12','comments']];
for(const [sheetName,range,label] of views) {
  if(process.argv.includes('--scan-only')) continue;
  if(process.argv.includes('--code-only') && !['data','framework-top','framework-indicators','indice','categories','comments'].includes(label)) continue;
  if(process.argv.includes('--changed-only') && !['data','scaled','comments'].includes(label)) continue;
  const preview=await workbook.render({sheetName,range,scale:1,format:'png'});
  await fs.writeFile(path.join(directory,'tests',`final-${label}.png`),new Uint8Array(await preview.arrayBuffer()));
}
const checks=[];
function columnName(n) { let label=''; while(n>0) { n--; label=String.fromCharCode(65+n%26)+label; n=Math.floor(n/26); } return label; }
for(const [name,values] of Object.entries(p.Sheets)) {
  const lastColumn=columnName(values[0].length);
  const range=`'${name}'!A1:${lastColumn}${values.length}`;
  const result=await workbook.inspect({kind:'match',range,searchTerm:'#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!',options:{useRegex:true,maxResults:10},maxChars:1500});
  checks.push({range,result:result.ndjson});
}
await fs.writeFile(path.join(directory,'tests','rendered-error-scans.json'),JSON.stringify(checks,null,2));
console.log(`Rendered ${views.length} saved-file views across all 9 authored sheets and scanned their errors.`);
