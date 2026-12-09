import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {createRequire} from 'node:module';
const runtimeRequire=createRequire('C:/Users/klimi/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/runtime-entry.mjs');
const {FileBlob,SpreadsheetFile}=await import(pathToFileURL(runtimeRequire.resolve('@oai/artifact-tool')).href);
const directory = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const file = (await fs.readdir(directory)).find(n => n.endsWith('.xlsx') && !n.includes('source') && !n.includes('_newversion'));
const workbook = await SpreadsheetFile.importXlsx(await FileBlob.load(path.join(directory, file)));
for (const [sheetName, range] of [['data','A1:M9'],['framework','A1:F12']]) {
  const preview = await workbook.render({sheetName,range,scale:1,format:'png'});
  await fs.writeFile(path.join(directory,'tests',`base-${sheetName}.png`),new Uint8Array(await preview.arrayBuffer()));
}
console.log('Rendered original data and framework.');
