import fs from 'node:fs/promises';
import path from 'node:path';
import {FileBlob,SpreadsheetFile} from 'file:///C:/Users/klimi/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/@oai/artifact-tool/dist/artifact_tool.mjs';
const run=path.dirname(new URL(import.meta.url).pathname).replace(/^\/C:/,'C:');
const p=JSON.parse(await fs.readFile(path.join(run,'authoring-payload.json'),'utf8'));
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(p.base));
const data=wb.worksheets.getItem('data');
data.getRange('A2:BV161').clear({applyTo:'contents'});
data.getRange('A3:BD160').copyFrom(data.getRange('A3:BD3'),'all');
data.getRange('A1:BD1').merge();
data.getRange('A1').values=[[p.data[0][0]]];
data.getRange('A1:BD1').format.fill='#ED7D31';
data.getRange('A1:BD1').format.font={bold:true,color:'#FFFFFF'};
data.getRange('A1:BD1').format.rowHeightPx=32;
data.getRange('A2:BD160').values=p.data.slice(1);
data.getRange('A2:BD2').format.columnWidthPx=125;
data.getRange('C3:BD160').setNumberFormat('0.00######');
data.getRange('B3:B160').setNumberFormat('0');
const fw=wb.worksheets.getItem('framework');
fw.getRange('A2:U75').clear({applyTo:'contents'});
fw.getRange('A1:U75').values=p.framework;
for(const row of p.newRows)fw.getRange(`A${row}:U${row}`).format.fill='#C6EFCE';
fw.getRange('B2:C75').format.wrapText=true;
fw.getRange('B1:B75').format.columnWidthPx=360;
fw.getRange('C1:C75').format.columnWidthPx=500;
fw.getRange('D1:D75').format.columnWidthPx=130;
fw.getRange('E1:E75').format.columnWidthPx=170;
fw.getRange('F1:F75').format.columnWidthPx=65;
fw.getRange('M1:N75').format.columnWidthPx=125;
fw.getRange('U2:U75').format.wrapText=true;
fw.getRange('U1:U75').format.columnWidthPx=350;
fw.getRange('A2:U75').format.autofitRows();
const lev=wb.worksheets.getItem('levels');
lev.getRange('C2:C6').values=[[null],[null],[null],[null],['x']];
const ind=wb.worksheets.getItem('indice');
for(const c of ['D','L','M','R'])ind.getRange(`${c}2`).values=[[p.meta[c]]];
const comments=wb.worksheets.getItem('Comments');
for(let i=0;i<p.comments.length;i++){
 const row=i+4,range=comments.getRange(`A${row}:S${row}`);
 range.merge();comments.getRange(`A${row}`).values=[[p.comments[i]]];
 range.format.wrapText=true;range.format.rowHeightPx=65;
}
wb.recalculate();
await(await SpreadsheetFile.exportXlsx(wb)).save(path.join(run,'authored.xlsx'));
for(const [sheetName,range,name] of [['data','A1:K9','reviewed-data'],['framework','A59:F63','reviewed-framework'],['Comments','A4:S7','reviewed-comments']]){
 const img=await wb.render({sheetName,range,format:'png',scale:1.1});
 await fs.writeFile(path.join(run,name+'.png'),new Uint8Array(await img.arrayBuffer()));
}
console.log('Authored and rendered reviewed sheets');
