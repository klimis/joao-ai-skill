import fs from 'node:fs/promises';
import {fileURLToPath} from 'node:url';
import {FileBlob,SpreadsheetFile} from '@oai/artifact-tool';
const dir=new URL('.',import.meta.url),plan=JSON.parse(await fs.readFile(new URL('conversion-plan.json',dir),'utf8'));
const wb=await SpreadsheetFile.importXlsx(await FileBlob.load(fileURLToPath(new URL(plan.base,dir))));
await fs.mkdir(new URL('tests/',dir),{recursive:true});
if(process.argv.includes('--before')){
 for(const [name,range] of [['framework','A1:F5'],['data','A1:H7']]){const p=await wb.render({sheetName:name,range,scale:1,format:'png'});await fs.writeFile(new URL(`tests/before-${name}.png`,dir),new Uint8Array(await p.arrayBuffer()));}
}else{
 const fw=wb.worksheets.getItem('framework'),data=wb.worksheets.getItem('data'),levels=wb.worksheets.getItem('levels'),meta=wb.worksheets.getItem('indice'),categories=wb.worksheets.getItem('categories'),comments=wb.worksheets.getItem('Comments');
 fw.getUsedRange().clear({applyTo:'contents'});
 fw.getRange('A1:U7').values=[plan.header,...plan.framework];
 fw.getRange('A3:U7').format.fill='#C6EFCE';
 fw.getRange('A2:U7').format.font={name:'Arial',size:10};
 fw.getRange('A1:A7').format.columnWidth=14;fw.getRange('B1:B7').format.columnWidth=34;fw.getRange('C1:C7').format.columnWidth=64;fw.getRange('D1:E7').format.columnWidth=17;
 fw.getRange('C2:C7').format.wrapText=true;fw.getRange('A2:U2').format.rowHeight=70;fw.getRange('A3:U7').format.rowHeight=32;
 fw.getRange('U1:U7').format.columnWidth=65;fw.getRange('U2:U7').format.wrapText=true;fw.freezePanes.freezeRows(1);
 data.getUsedRange().clear({applyTo:'all'});
 const matrix=[['Data year 2025; edition 2026'],['unit code','year',...plan.codes],...plan.records.map(r=>[r.country,r.year,...r.values])];
 data.getRange(`A1:H${matrix.length}`).values=matrix.map(r=>Array.from({length:8},(_,i)=>r[i]??null));
 data.getRange(`A1:H${matrix.length}`).format.font={name:'Arial',size:10};data.getRange('A1:H2').format.fill='#EF7D26';data.getRange('A1:H2').format.font={name:'Arial',size:10,bold:true};
 data.getRange(`A1:H${matrix.length}`).format.columnWidth=14;data.getRange('A1:H2').format.rowHeight=24;
 data.getRange(`A3:H${matrix.length}`).format.rowHeight=20;data.getRange(`C3:H${matrix.length}`).setNumberFormat('0.0');
 for(let i=0;i<plan.records.length;i++)if(plan.records[i].country==='EU27')data.getRange(`A${i+3}:H${i+3}`).format.fill='#FFF2CC';
 data.freezePanes.freezeRows(2);data.freezePanes.freezeColumns(2);
 levels.getRange('A2:C4').clear({applyTo:'contents'});levels.getRange('A2:C3').values=[['Index',1,'x'],['Dimension',2,'x']];
 meta.getRange('D2').values=[[2026]];meta.getRange('K2').values=[[plan.framework[0][2]]];meta.getRange('L2').clear({applyTo:'contents'});meta.getRange('M2').values=[[plan.countryCount]];
 meta.getRange('R2').values=[['2026 edition; source data year 2025. The framework was replaced under guide.txt. Five dimension scores and the supplied overall score are imported without recalculation. Underlying indicator count is not provided.']];
 categories.getRange('D2:H100').clear({applyTo:'contents'});categories.getRange('D2:H2').values=[plan.codes.slice(1)];
 comments.getRange('A4:A8').values=[['guide.txt applied: retain WIDS overall component, remove all 28 old child components, and add five level-2 dimensions in green.'],['Edition is 2026; data year is 2025. The data year column uses 2025 as specified in guide.txt.'],['EU Average is retained as EU27 and highlighted yellow. It is a regional aggregate, not a country.'],['Source country labels contain * or ** markers. Their definitions are not supplied. Preserved labels: '+plan.footnotes.map(x=>x.sourceLabel).join('; ')],['Blank source scores become n/a. Source: Women in Digital Index source.xlsx, Sheet1. Final Score is copied exactly, not calculated from dimension scores.']];
 comments.getRange('A4:A8').format.columnWidth=105;comments.getRange('A4:A8').format.wrapText=true;comments.getRange('A4:A6').format.rowHeight=40;comments.getRange('A7').format.rowHeight=85;comments.getRange('A8').format.rowHeight=45;
 wb.recalculate();
 for(const [name,range] of [['framework','A1:F7'],['data','A1:H10'],['levels','A1:C4'],['categories','A1:H5'],['indice','A1:F2'],['Comments','A4:A8']]){const p=await wb.render({sheetName:name,range,scale:1.1,format:'png'});await fs.writeFile(new URL(`tests/after-${name}.png`,dir),new Uint8Array(await p.arrayBuffer()));}
 await (await SpreadsheetFile.exportXlsx(wb)).save(fileURLToPath(new URL('tests/authored.xlsx',dir)));
 console.log('Updated sheets authored and rendered.');
}
