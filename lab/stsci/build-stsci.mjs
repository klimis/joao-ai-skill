import fs from 'node:fs/promises';
import path from 'node:path';
import {fileURLToPath,pathToFileURL} from 'node:url';
import {createRequire} from 'node:module';
const runtimeRequire=createRequire('C:/Users/klimi/.cache/codex-runtimes/codex-primary-runtime/dependencies/node/node_modules/runtime-entry.mjs');
const {FileBlob,SpreadsheetFile}=await import(pathToFileURL(runtimeRequire.resolve('@oai/artifact-tool')).href);
const directory=path.dirname(fileURLToPath(import.meta.url));
const p=JSON.parse(await fs.readFile(path.join(directory,'prepared.json'),'utf8'));
const workbook=await SpreadsheetFile.importXlsx(await FileBlob.load(p.Template));
await fs.mkdir(path.join(directory,'tests'),{recursive:true});
if(process.argv.includes('--preview')) {
  for(const [sheetName,range] of [['data','A1:K3'],['framework','A1:F8'],['levels','A1:D5']]) {
    const preview=await workbook.render({sheetName,range,scale:1,format:'png'});
    await fs.writeFile(path.join(directory,'tests',`template-${sheetName}.png`),new Uint8Array(await preview.arrayBuffer()));
  }
  console.log('Rendered the supplied blank template before editing.');
  process.exit(0);
}
const block=(sheet,address)=>sheet.getRange(address);
const bodyStyle={font:{name:'Arial',size:10,color:'#000000'},verticalAlignment:'center'};
for(const [name,values] of Object.entries(p.Sheets)) {
  const sheet=workbook.worksheets.getItem(name);
  if(name==='categories') {
    block(sheet,'C2:X45').clear({applyTo:'contents'});
  } else {
    const old=sheet.getUsedRange();
    old.clear({applyTo:'contents'});
  }
  sheet.getRangeByIndexes(0,0,values.length,values[0].length).values=values;
}
const framework=workbook.worksheets.getItem('framework');
block(framework,'A2:X54').format={...bodyStyle,fill:'#C6EFCE',rowHeight:28};
block(framework,'B2:C54').format.wrapText=true;
block(framework,'A1:A54').format.columnWidth=17;
block(framework,'B1:B54').format.columnWidth=65;
block(framework,'C1:C54').format.columnWidth=72;
block(framework,'D1:D54').format.columnWidth=14;
block(framework,'E1:E54').format.columnWidth=17;
block(framework,'F1:F54').format.columnWidth=9;
block(framework,'J2:K54').format.wrapText=true;
block(framework,'N2:N54').format.columnWidth=14;
block(framework,'P2:T54').setNumberFormat('0.###############');
// Every new code has the native template's level/parent validations after packaging.
framework.freezePanes.freezeRows(1);
block(framework,'A2:F54').format.autofitRows();

const data=workbook.worksheets.getItem('data');
const dataEnd=p.Sheets.data.length;
block(data,`A2:S${dataEnd}`).format={...bodyStyle,fill:'#F2F2F2',rowHeight:14};
block(data,'A2:S2').format={fill:'#EF7D29',font:{name:'Arial',size:10,bold:true,color:'#FFFFFF'},horizontalAlignment:'center',verticalAlignment:'center',rowHeight:14};
block(data,'A1:S1').format={fill:'#EF7D29',font:{name:'Arial',size:10,bold:true,color:'#FFFFFF'}};
block(data,`A1:A${dataEnd}`).format.columnWidth=14;
block(data,`B1:B${dataEnd}`).format.columnWidth=9;
block(data,`C1:S${dataEnd}`).format.columnWidth=23;
block(data,`C3:S${dataEnd}`).setNumberFormat('0.###############');
block(data,`C3:S${dataEnd}`).format.horizontalAlignment='right';
block(data,`A3:A${dataEnd}`).setNumberFormat('@');
block(data,`B3:B${dataEnd}`).setNumberFormat('0');
for(let r=2;r<dataEnd;r++) if(p.Sheets.data[r][0]==='EU27') data.getRangeByIndexes(r,0,1,19).format.fill='#FFF2CC';
data.freezePanes.freezeRows(2);
data.freezePanes.freezeColumns(2);

const levels=workbook.worksheets.getItem('levels');
block(levels,'A2:C5').format={...bodyStyle,rowHeight:18};
block(levels,'A1:A5').format.columnWidth=18;
const indice=workbook.worksheets.getItem('indice');
block(indice,'A2:S2').format={...bodyStyle,wrapText:true,rowHeight:105};
block(indice,'A1:A2').format.columnWidth=12;
block(indice,'B1:B2').format.columnWidth=40;
block(indice,'C1:F2').format.columnWidth=15;
block(indice,'G1:J2').format.columnWidth=45;
block(indice,'K1:K2').format.columnWidth=65;
block(indice,'O1:Q2').format.columnWidth=45;
block(indice,'R1:R2').format.columnWidth=65;
block(indice,'S1:S2').format.columnWidth=30;
const developers=workbook.worksheets.getItem('developers');
block(developers,'A2:E2').format={...bodyStyle,wrapText:true,rowHeight:60};
block(developers,'A1:A2').format.columnWidth=14;
block(developers,'B1:B2').format.columnWidth=62;
block(developers,'C1:C2').format.columnWidth=45;
block(developers,'D1:D2').format.columnWidth=85;

const comments=workbook.worksheets.getItem('Comments');
block(comments,'A1:S1').merge();
block(comments,'A1:S1').values=[['Comments']];
block(comments,'A1:S1').format={fill:'#004494',font:{name:'Arial',size:24,color:'#FFFFFF'},rowHeight:40};
for(let r=2;r<p.Sheets.Comments.length;r++) {
  const range=comments.getRangeByIndexes(r,0,1,19);
  range.merge();
  range.values=[[p.Sheets.Comments[r][0]]];
  range.format={...bodyStyle,wrapText:true,rowHeight:42};
}
const scaled=workbook.worksheets.getItem('data scaled');
block(scaled,'A2:B2').format.font={name:'Arial',size:10,color:'#FFFFFF',bold:true};
workbook.recalculate();
const exported=await SpreadsheetFile.exportXlsx(workbook);
await exported.save(path.join(directory,'tests','authored.xlsx'));
console.log(`Authored first version: ${dataEnd-2} rows, ${p.DataCodes.length} aggregate series, ${p.Sheets.framework.length-1} framework components.`);
