import fs from 'node:fs/promises';import path from 'node:path';import {createRequire} from 'node:module';import {pathToFileURL} from 'node:url';
const require=createRequire(import.meta.url),deps=path.join(process.env.USERPROFILE,'.cache/codex-runtimes/codex-primary-runtime/dependencies/node');
const {Workbook,SpreadsheetFile,FileBlob}=await import(pathToFileURL(require.resolve('@oai/artifact-tool',{paths:[deps]})).href);
const dir=path.dirname(new URL(import.meta.url).pathname.replace(/^\/([A-Za-z]:)/,'$1'));
if(process.argv.includes('--review')){
 const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(path.join(dir,'tests/visual-check.xlsx')));
 for(const [sheet,range,file] of [['data','A2:H8','data-preview.png'],['framework','K19:T21','units-preview.png'],['framework','A146:F148','new-framework-preview.png'],['levels','A1:D4','levels-preview.png'],['indice','A1:F2','indice-preview.png'],['Comments','A4:S7','notes-preview.png']]){
  const blob=await wb.render({sheetName:sheet,range,format:'png',scale:1});await fs.writeFile(path.join(dir,'tests',file),new Uint8Array(await blob.arrayBuffer()));console.log(file);
 }
}else{
 const p=JSON.parse(await fs.readFile(path.join(dir,'tests/prepared.json'),'utf8'));
 const wb=Workbook.create();
 const fw=wb.worksheets.add('framework');fw.getRangeByIndexes(0,0,p.framework.length,24).values=p.framework;
 const levels=wb.worksheets.add('levels');levels.getRange('C4').values=[['x']];
 const indice=wb.worksheets.add('indice');indice.getRange('D2').values=[[2026]];indice.getRange('L2:M2').values=[[123,193]];indice.getRange('R2').values=[[p.methodNote]];
 // A stable download-page URL from the supplied template, avoiding the old
 // specific SDR2025-data.xlsx link after the release update.
 indice.getRange('I2').values=[['https://dashboards.sdgindex.org/']];
 const notes=wb.worksheets.add('Comments');notes.getRange('A4:A7').values=p.comments;
 wb.recalculate();await (await SpreadsheetFile.exportXlsx(wb)).save(path.join(dir,'tests/authored.xlsx'));
 console.log('Authored metadata');
}
