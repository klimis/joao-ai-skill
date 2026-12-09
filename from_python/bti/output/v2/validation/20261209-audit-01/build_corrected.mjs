import fs from 'node:fs/promises';
import {fileURLToPath} from 'node:url';
import path from 'node:path';
import {FileBlob,SpreadsheetFile} from 'file:///C:/Users/klimi/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/@oai/artifact-tool/dist/artifact_tool.mjs';
const run=fileURLToPath(new URL('./',import.meta.url));
const plan=JSON.parse(await fs.readFile(path.join(run,'correction-plan.json'),'utf8'));
const inspection=JSON.parse(await fs.readFile(path.join(run,'workbook-inspection.json'),'utf8'));
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(inspection.export.path));
for(const [sheetName,range,file] of [['data','A1:K12','original-data.png'],['framework','A18:F24','original-governance.png']]){
 const image=await wb.render({sheetName,range,format:'png',scale:1.2});
 await fs.writeFile(path.join(run,file),new Uint8Array(await image.arrayBuffer()));
}
const data=wb.worksheets.getItem('data');
data.getRange('A265:X276').copyFrom(data.getRange('A264:X264'),'all');
data.getRange('A3:Y276').clear({applyTo:'contents'});
data.getRange('A3:X276').values=plan.records.map(r=>[r.country,r.year,...plan.codes.map(c=>r.values[c])]);
data.getRange('C3:X276').setNumberFormat('0.00');
const xxkRows=[];
for(let i=0;i<plan.records.length;i++) if(plan.records[i].country==='XKX'){
 const rn=i+3;xxkRows.push(rn);
}
for(const c of plan.changes) wb.worksheets.getItem(c.sheet).getRange(c.cell).values=[[c.value]];
wb.worksheets.getItem('countries').getRange('M63').values=[['XKX']];
const framework=wb.worksheets.getItem('framework');
framework.getRange('A7:U7').format.autofitRows();
framework.getRange('A20:U20').format.autofitRows();
framework.getRange('A48:U48').format.autofitRows();
const comments=wb.worksheets.getItem('Comments');
comments.getRange('A3:A8').values=[
 ['BTI 2024 and 2026: independent validation'],
 ['All 137 source countries and 22 aggregate score series are included for both releases. Ranking columns and raw indicator values are excluded as instructed.'],
 ['Kosovo: XXK, XKK and XKX are recognized equivalent input identifiers. By user instruction, this workbook always saves Kosovo as XKX in data and the country lookup. The original source and base files are preserved.'],
 ['Level of Difficulty is a separate input to the Governance Index. Governance Performance covers Steering Capability, Resource Efficiency, Consensus-Building and International Cooperation. Higher difficulty scores mean greater constraints; the scores themselves have not been inverted.'],
 ['Methodology: https://bti-project.org/en/methodology ; codebook: https://bti-project.org/fileadmin/api/content/en/downloads/codebooks/BTI2026_Codebook.pdf'],
 ['The unused data scaled sheet retains two inherited formulas with broken references. Its errors do not feed the imported data table.']
];
comments.getRange('A3:A8').format.columnWidth=120;
comments.getRange('A3:A8').format.wrapText=true;
comments.getRange('A3:A8').format.autofitRows();
wb.recalculate();
for(const [sheetName,range,file] of [
 ['data','A1:K12','corrected-data.png'],
 ['framework','A18:F24','corrected-governance.png'],
 ['framework','A43:D49','corrected-labels.png'],
 ['Comments','A3:A8','corrected-notes.png'],
 ['data',`A${xxkRows[0]}:K${xxkRows[1]}`,'corrected-kosovo.png']]){
 const image=await wb.render({sheetName,range,format:'png',scale:1.2});
 await fs.writeFile(path.join(run,file),new Uint8Array(await image.arrayBuffer()));
}
await(await SpreadsheetFile.exportXlsx(wb)).save(path.join(run,'authored.xlsx'));
console.log(JSON.stringify({authored:'authored.xlsx',rows:plan.records.length,scores:plan.records.length*plan.codes.length,kosovoRows:xxkRows}));
