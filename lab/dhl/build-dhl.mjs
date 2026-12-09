import fs from 'node:fs/promises';
import {fileURLToPath} from 'node:url';
import {FileBlob,SpreadsheetFile} from '@oai/artifact-tool';
const dir=new URL('.',import.meta.url),p=JSON.parse(await fs.readFile(new URL('conversion-plan.json',dir),'utf8'));
const final=process.argv.includes('--final'),before=process.argv.includes('--before');
const name=final?p.base.replace(/\.xlsx$/,'_newversion.xlsx'):p.base;
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(fileURLToPath(new URL(name,dir))));
await fs.mkdir(new URL('tests/',dir),{recursive:true});
if(!before&&!final){
 const f=wb.worksheets.getItem('framework'),data=wb.worksheets.getItem('data'),comments=wb.worksheets.getItem('Comments');
 for(let i=1;i<p.framework.length;i++)if(p.missingComponents.includes(p.framework[i][0]))f.getRange(`A${i+1}:U${i+1}`).format.fill='#FFC7CE';
 data.getUsedRange().clear({applyTo:'all'});
 const n=p.data.length;
 data.getRange(`A1:I${n}`).values=p.data.map(r=>Array.from({length:9},(_,i)=>r[i]??null));
 data.getRange(`A1:I${n}`).format.font={name:'Arial',size:10};
 data.getRange(`A1:I${n}`).format.columnWidth=14;
 data.getRange(`A1:I${n}`).format.rowHeight=18;
 data.getRange('A1:I2').format.fill='#EF7D26';
 data.getRange('A1:I2').format.font={name:'Arial',size:10,bold:true};
 data.getRange('A1:I2').format.rowHeight=24;
 data.getRange(`C3:I${n}`).setNumberFormat('0.00');
 data.getRange(`C3:I${n}`).format.horizontalAlignment='right';
 data.freezePanes.freezeRows(2);data.freezePanes.freezeColumns(2);
 comments.getUsedRange().clear({applyTo:'contents'});
 const notes=[['Comments'],['Source: global-connectedness-scores-ranks-2001-2024.xlsx. All seven source sheets imported using guide.txt.'],['Data covers source years 2001–2024 for 180 countries and territories. Publication/edition year is not provided; indice metadata remains from the base.'],['Score blocks are B:Y, except Information B:I (2017–2024). The repeated year blocks contain ranks and are excluded.'],['Mapping: Global Connectedness → DHL; Depth → C1; Breadth → C2; Trade → D1; Capital → D2; Information → D3; People → D4. Template codes and hierarchy retained.'],['39 components absent from the source are retained in red: D5–D8 and I1–I35. Red indicates absence from this file, not confirmed removal from the methodology.'],['Blank scores and unavailable country/component/year combinations are n/a. Scores are copied at full precision, displayed to two decimals, without rescaling.']];
 comments.getRange(`A1:A${notes.length}`).values=notes;
 comments.getRange(`A1:A${notes.length}`).format.columnWidth=105;
 comments.getRange(`A1:A${notes.length}`).format.wrapText=true;
 comments.getRange('A2:A7').format.rowHeight=48;
 comments.getRange('A2:A7').format.font={name:'Arial',size:10,color:'#000000'};
 wb.recalculate();
 await fs.writeFile(new URL('tests/inspection.ndjson',dir),(await wb.inspect({kind:'table',range:'data!A1:I6',include:'values,formulas',tableMaxRows:6,tableMaxCols:9})).ndjson);
 await (await SpreadsheetFile.exportXlsx(wb)).save(fileURLToPath(new URL('tests/authored.xlsx',dir)));
}
for(const [sheetName,range] of [['framework','A1:F14'],['data','A1:I8'],...(!before?[['Comments','A1:A7']]:[])]){
 const pic=await wb.render({sheetName,range,scale:1,format:'png'});
 await fs.writeFile(new URL(`tests/${before?'before':final?'final':'after'}-${sheetName}.png`,dir),new Uint8Array(await pic.arrayBuffer()));
}
console.log(before?'Base inspected':final?'Final output rendered':'Updated sheets authored');
