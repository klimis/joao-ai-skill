import fs from 'node:fs/promises';
import {fileURLToPath} from 'node:url';
import {FileBlob, SpreadsheetFile} from 'file:///C:/Users/klimi/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/@oai/artifact-tool/dist/artifact_tool.mjs';
const root = new URL('../',import.meta.url);
const path = name=>fileURLToPath(new URL(name,root));
const input = JSON.parse(await fs.readFile(path('build-input.json'),'utf8'));
const wb = await SpreadsheetFile.importXlsx(await FileBlob.load(path(input.base)));
const fw = wb.worksheets.getItem('framework');
fw.getRange('A79:U80').copyFrom(fw.getRange('A14:U14'),'all');
fw.getRange('A1:U80').values=input.framework;
for (let i=1;i<input.framework.length;i++) {
  const code=input.framework[i][0];
  if(input.new.includes(code)) fw.getRange(`A${i+1}:U${i+1}`).format.fill='#C6EFCE';
  if(input.missing.includes(code)) fw.getRange(`A${i+1}:U${i+1}`).format.fill='#FFC7CE';
}
const data=wb.worksheets.getItem('data scores');
data.getRange('A3:BA42').clear({applyTo:'contents'});
data.getRange('L2:BA2').copyFrom(data.getRange('C2'),'all');
data.getRange('L3:BA40').copyFrom(data.getRange('C3'),'all');
data.getRange('L2:BA40').format.columnWidth=13;
data.getRange('C3:BA40').setNumberFormat('0.00');
data.getRange('C3:C40').setNumberFormat('0');
data.getRange('A2:BA2').values=[['unit code','year',...input.data_codes]];
data.getRange('A3:BA40').values=input.records.map(r=>[r.Country,r.Year,...input.data_codes.map(code=>r.Values[code]??'n/a')]);
data.getRange('A1').values=[['2025 normalized scores (0–100)']];
data.freezePanes.freezeRows(2); data.freezePanes.freezeColumns(2);
const levels=wb.worksheets.getItem('levels');
levels.getRange('A1:D6').values=input.levels;
const idx=wb.worksheets.getItem('indice');
idx.getRange('D2').values=[[2025]];
idx.getRange('H2:I2').values=[['https://www.cgdev.org/publication/commitment-development-index-2025','https://www.cgdev.org/cdi#/']];
idx.getRange('K2:M2').values=[['The CDI ranks 38 of the world’s most powerful countries on policies that affect global prosperity. It examines eight policy areas and scores countries relative to their size.',42,38]];
idx.getRange('R2').values=[['2025 release. Column F percentage fractions are expressed on the 0–100 scale. Individual indicator values are normalized scores, not raw measurements. Overall scores use the published website precision.']];
const comments=wb.worksheets.getItem('Comments');
comments.getRange('A3:A10').values=[
 ['2025 release sources and conversion notes'],
 ['Overall scores: https://www.cgdev.org/cdi#/ (2025, All countries, income-adjusted rankings OFF). Retrieved 8 December 2026.'],
 ['Component and indicator scores: the 2025 ranking tables in the eight supplied component workbooks. Development Finance uses the sheet named " 2025".'],
 ['All 50 column F score blocks are included. Stored percentage fractions are multiplied by 100. Every imported value retains its available precision.'],
 ['The 42 indicator series contain normalized scores. No raw metrics or synthetic scores for broader groupings are included.'],
 ['Migration now has separate Migrants and Refugees groupings. The old combined SC7 grouping is retained in red. New SC24 and SC25 groupings are green.'],
 ['The 38 overall scores retain the integer precision published by CGD. All 304 component scores match the website percentages when rounded for display.'],
 ['Only the requested 2025 release is imported. Source workbooks and unrelated template sheets are preserved.']
];
comments.getRange('A3:A10').format.wrapText=true;
comments.getRange('A3:A10').format.columnWidth=120;
comments.getRange('A3:A10').format.autofitRows();
wb.recalculate();
console.log((await wb.inspect({kind:'table',range:'data scores!A2:K8',include:'values',tableMaxRows:7,tableMaxCols:11,maxChars:2000})).ndjson);
for(const [name,range,file] of [
 ['data scores','A1:K12','data-preview.png'],
 ['data scores','L2:U12','indicator-preview.png'],
 ['framework','A77:F80','framework-new-preview.png'],
 ['framework','A19:F23','framework-missing-preview.png'],
 ['levels','A1:D6','levels-preview.png'],
 ['indice','A1:I2','metadata-preview.png'],
 ['Comments','A3:A10','notes-preview.png']]) {
 try { const image=await wb.render({sheetName:name,range,format:'png',scale:1.3});await fs.writeFile(path('tests/'+file),new Uint8Array(await image.arrayBuffer())); }
 catch(e) { console.log('Render issue',name,e.message); }
}
await (await SpreadsheetFile.exportXlsx(wb)).save(path('tests/cdi-authored.xlsx'));
console.log('Authored workbook saved');
