import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {createRequire} from 'node:module';
const requireRuntime=createRequire('C:/Users/klimi/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/runtime-entry.mjs');
const {FileBlob,SpreadsheetFile}=await import(pathToFileURL(requireRuntime.resolve('@oai/artifact-tool')).href);
const directory=path.dirname(fileURLToPath(import.meta.url));
const p=JSON.parse(await fs.readFile(path.join(directory,'..','prepared.json'),'utf8'));
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(p.Output));
for(const [sheetName,range,label] of [['data scores','A1:F7','data-legacy'],['data scores','M1:V7','data-current'],['framework','A385:F395','framework-new'],['framework','A12:F17','framework-existing'],['indice','G1:K2','metadata-links'],['indice','L1:S2','metadata-counts'],['Comments','A1:S14','comments']]){
  const preview=await wb.render({sheetName,range,scale:1,format:'png'});
  await fs.writeFile(path.join(directory,`final-${label}.png`),new Uint8Array(await preview.arrayBuffer()));
}
console.log('Reopened final workbook and rendered seven ranges for visual review.');
