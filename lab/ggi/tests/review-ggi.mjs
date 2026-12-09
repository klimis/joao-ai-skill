import fs from 'node:fs/promises';import path from 'node:path';import {createRequire} from 'node:module';import {pathToFileURL} from 'node:url';
const require=createRequire(import.meta.url),deps=path.join(process.env.USERPROFILE,'.cache/codex-runtimes/codex-primary-runtime/dependencies/node');
const {FileBlob,SpreadsheetFile}=await import(pathToFileURL(require.resolve('@oai/artifact-tool',{paths:[deps]})).href);
const dir=path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/,'$1'));
const overall=process.argv.includes('--overall');
const aggregates=process.argv.includes('--aggregates');
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(path.join(dir,aggregates?'aggregate-visual-check.xlsx':overall?'overall-visual-check.xlsx':'visual-check.xlsx')));
const views=aggregates?[['data','A2:K8','aggregate-data.png'],['data','L2:X8','aggregate-categories.png'],['Comments','A4:S5','aggregate-comments.png'],['indice','R1:R2','aggregate-indice.png']]:overall?[['data','A2:H8','overall-data.png'],['framework','A2:F2','overall-framework.png'],['Comments','A4:S5','overall-comments.png'],['indice','R1:R2','overall-indice.png']]:[['data','V1:AC8','data-after.png'],['framework','K23:Q26','framework-after.png'],['Comments','A4:S8','comments-after.png'],['indice','R1:R2','indice-after.png']];
for(const [sheet,range,file] of views){
 const image=await wb.render({sheetName:sheet,range,scale:1,format:'png'});await fs.writeFile(path.join(dir,file),new Uint8Array(await image.arrayBuffer()));console.log(file);
}
