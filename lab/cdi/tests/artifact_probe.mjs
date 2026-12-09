import fs from 'node:fs/promises';
import {fileURLToPath} from 'node:url';
import {FileBlob, SpreadsheetFile} from 'file:///C:/Users/klimi/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/@oai/artifact-tool/dist/artifact_tool.mjs';
const root = new URL('../',import.meta.url);
const wb = await SpreadsheetFile.importXlsx(await FileBlob.load(fileURLToPath(new URL('data-hub_Commitment to Development_index_2023.xlsx',root))));
console.log((await wb.inspect({kind:'sheet',include:'id,name',maxChars:2500})).ndjson);
const img = await wb.render({sheetName:'data scores',range:'A1:K12',format:'png',scale:1.5});
await fs.writeFile(new URL('tests/base-data.png',root),new Uint8Array(await img.arrayBuffer()));
console.log('Base rendered');
