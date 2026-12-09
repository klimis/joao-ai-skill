import fs from 'node:fs/promises';
const dir=new URL('.',import.meta.url);
const input=JSON.parse((await fs.readFile(new URL('extracted.json',dir),'utf8')).replace(/^\uFEFF/,''));
const meta=new Map(input.Metadata.slice(1).map(r=>[r.Cells.A.toLowerCase(),r.Cells.B]));
const legacy={e_gov_0_score:'EGOVB',e_gov_1_UC:'UC',e_gov_2_TR:'TR',e_gov_3_KE:'KE',e_gov_4_CB:'CB',e_gov_1a_UC_OA:'UC_1',e_gov_1b_uc_mf:'UC_2',e_gov_1c_uc_us:'UC_3',e_gov_2a_TR_SD:'TR_1',e_gov_2b_tr_pd:'TR_2',e_gov_2c_tr_de:'TR_3',e_gov_3a_KE_EID:'KE_1',e_gov_3b_KE_EDOC:'KE_2',e_gov_3c_KE_AS:'KE_3',e_gov_3d_KE_DP:'KE_4',e_gov_4a_CB_OA:'CB_1',e_gov_4b_CB_US:'CB_2',e_gov_4c_CB_EID:'CB_3',e_gov_4d_CB_EDOC:'CB_4'};
const canonicalVariables=new Map([...input.Metadata.slice(1).map(r=>[r.Cells.A.toLowerCase(),r.Cells.A]),...Object.keys(legacy).map(v=>[v.toLowerCase(),v])]);
for(const r of input.SourceRows.slice(1))r.Cells.C=canonicalVariables.get(r.Cells.C.toLowerCase())??r.Cells.C;
const canonicalBreakdowns=new Map(['EGOV_LIFE_EVENTS','EGOV_LIFE_EVENTS_2023',...Array.from({length:9},(_,i)=>`e_gov_EVENTS_${i+1}`),'e_gov_Bus','e_gov_Cit'].map(v=>[v.toLowerCase(),v]));
for(const r of input.SourceRows.slice(1))r.Cells.D=canonicalBreakdowns.get(r.Cells.D.toLowerCase())??r.Cells.D;
const kept=input.SourceRows.slice(1).filter(r=>r.Cells.D!=='EGOV_LIFE_EVENTS_2023');
const excluded=input.SourceRows.length-1-kept.length;
const variables=[...new Set(kept.map(r=>r.Cells.C))];
const base=input.BaseFramework.slice(1).map(r=>({...r.Cells}));
const framework=base.map(c=>({cells:c,status:Object.keys(legacy).some(v=>legacy[v]===c.A&&variables.includes(v))?'existing':'missing'}));
const sourceToCode=new Map(Object.entries(legacy));
const numbered=new Map();
for(const row of input.Metadata.slice(1)){
 const m=row.Cells.B?.match(/^(\d+(?:\.\d+)*)\.?(?:\s+)(.*)$/);
 if(m&&variables.includes(row.Cells.A)){numbered.set(m[1],row.Cells.A==='e_gov_0_score'?'EGOVB':row.Cells.A);}
}
for(const row of input.Metadata.slice(1)){
 const variable=row.Cells.A;if(!variables.includes(variable)||sourceToCode.has(variable))continue;
 const numberedLabel=row.Cells.B.match(/^(\d+(?:\.\d+)*)\.?(?:\s+)(.*)$/);
 const depth=numberedLabel?numberedLabel[1].split('.').length:2;
 const name=numberedLabel?numberedLabel[2]:row.Cells.B;
 const parent=numberedLabel?(depth===1?'EGOVB':numbered.get(numberedLabel[1].split('.').slice(0,-1).join('.'))):'';
 if(numberedLabel&&depth>1&&!parent)throw Error(`No metadata parent for ${variable}`);
 const level=['','Key Dimension','Indicator','Sub-indicator','Sub-sub-indicator'][depth];
 if(!level)throw Error(`Unsupported depth: ${depth}`);
 const cells={A:variable,B:name,C:'',D:level,E:parent,F:String(framework.length+1),J:'Metadata',K:'1',N:'score',P:'0',Q:'100',U:`Source code: ${variable}. ${numberedLabel?'Hierarchy from Metadata numbering.':'Supplementary measure; no parent is specified in Metadata.'}`};
 framework.push({cells,status:'new'});sourceToCode.set(variable,variable);
}
for(const v of variables)if(!sourceToCode.has(v))throw Error(`Unmapped source variable ${v}`);
const countryMap=new Map();
for(const r of input.BaseCountries.slice(1))for(const k of ['B','C','D','E'])if(r.Cells[k]&&r.Cells.D)countryMap.set(r.Cells[k],r.Cells.D);
const exceptions=['EU','EUplus'];
for(const x of exceptions)countryMap.set(x,x);
countryMap.set('EUPlus','EUplus');
const breakdownCodes=[...new Set(kept.map(r=>r.Cells.D))];
const orderedBreakdowns=['EGOV_LIFE_EVENTS',...Array.from({length:9},(_,i)=>`e_gov_EVENTS_${i+1}`),'e_gov_Bus','e_gov_Cit'];
if(breakdownCodes.some(c=>!orderedBreakdowns.includes(c)))throw Error('Unexpected breakdown');
const breakdowns=orderedBreakdowns.filter(b=>breakdownCodes.includes(b)).map((code,i)=>{
 const alias=code==='e_gov_Bus'?'E_GOV_bus':code==='e_gov_Cit'?'E_GOV_cit':code;
 const label=meta.get(alias.toLowerCase());if(!label)throw Error(`Missing metadata for ${code}`);
 return {id:i+1,code,group:'Life event / aggregate',dimension:label};
});
const records=new Map(),pairSet=new Set(),audit=[];
for(const r of kept){
 const c=r.Cells;const country=countryMap.get(c.B);if(!country)throw Error(`Unknown country ${c.B}`);
 if(!/^\d{4}$/.test(c.A)||c.E!=='eGov_score')throw Error(`Year/unit error at row ${r.Number}`);
 const component=sourceToCode.get(c.C),pair=`${component}|${c.D}`,key=`${country}|${c.A}`;
 if(!records.has(key))records.set(key,{country,year:Number(c.A),values:{}});
 const record=records.get(key);if(pair in record.values)throw Error(`Duplicate ${key}|${pair}`);
 const raw=c.F??'';const value=raw.trim()===''||/^(n\/a|n\.a\.|:|\.)$/i.test(raw)?'n/a':Number(raw);
 if(value!=='n/a'&&(!Number.isFinite(value)||value<0||value>100.0000000001))throw Error(`Invalid score ${raw} row ${r.Number}`);
 record.values[pair]=value;pairSet.add(pair);
 audit.push({row:r.Number,country,year:Number(c.A),variable:c.C,component,breakdown:c.D,pair,value});
}
const levelRank={'Index':1,'Key Dimension':2,'Indicator':3,'Sub-indicator':4,'Sub-sub-indicator':5};
framework.sort((a,b)=>levelRank[a.cells.D]-levelRank[b.cells.D]||Number(a.cells.F)-Number(b.cells.F));
const columns=framework.flatMap(f=>breakdowns.filter(b=>pairSet.has(`${f.cells.A}|${b.code}`)).map(b=>({code:f.cells.A,breakdown:b.code,id:b.id,key:`${f.cells.A}|${b.code}`})));
if(columns.length!==pairSet.size)throw Error('Unrepresented data columns');
const rows=[...records.values()].sort((a,b)=>b.year-a.year||a.country.localeCompare(b.country));
const data=[['The years are as reported in the source'],['','breakdown data id',...columns.map(c=>c.id)],['unit code','year',...columns.map(c=>c.code)],...rows.map(r=>[r.country,r.year,...columns.map(c=>r.values[c.key]??'n/a')])];
const allCodes=new Set(framework.map(f=>f.cells.A));for(const f of framework)if(f.cells.E&&!allCodes.has(f.cells.E))throw Error(`Invalid parent ${f.cells.E}`);
const historicalYears={};for(const v of variables)historicalYears[v]=[...new Set(kept.filter(r=>r.Cells.C===v).map(r=>r.Cells.A))];
const report={source:input.Source,base:input.Base,guide:'guide.txt',sourceSheet:'Machine readable format',metadataSheet:'Metadata',excludedBreakdown:'EGOV_LIFE_EVENTS_2023',excludedRows:excluded,sourceRows:input.SourceRows.length-1,retainedSourceRows:kept.length,outputRows:rows.length,countries:[...new Set(rows.map(r=>r.country))].filter(x=>!exceptions.includes(x)).length,aggregateEntities:exceptions,years:[...new Set(rows.map(r=>r.year))].sort(),breakdowns,components:framework.length,newComponents:framework.filter(f=>f.status==='new').map(f=>({code:f.cells.A,name:f.cells.B})),missingComponents:framework.filter(f=>f.status==='missing').map(f=>f.cells.A),dataColumns:columns.length,notes:[
 'Guide breakdown column is named brkdown in the actual source.',
 'Only Machine readable format and Metadata supply the new export; previous-version sheets are not imported.',
 'Data row 2 contains breakdown data IDs, row 3 contains framework component codes, and country/year observations start in row 4.',
 'Year values are preserved as supplied (2020-2025); no unsupported release-year offset is applied.',
 'Historical and redesigned source variable codes remain distinct. Repeated names across different source definitions/hierarchy are not assumed interchangeable.',
 'Historical components are still present in the imported source and are not classified as missing solely because newer years use a redesigned framework.',
 'All source score variables are retained, following the base data tab which includes indicator scores despite an unselected Indicator flag. levels is updated to include the represented deeper hierarchy.',
 'EU and EUplus are non-country aggregates; retain source codes and highlight data rows yellow, with an explanation in Comments.',
 'Metadata uses E_GOV_bus/E_GOV_cit for source brkdown codes e_gov_Bus/e_gov_Cit; these explicit aliases map to Business Average and Citizen Average.',
 'Blank/unavailable source values and absent country/year/component/breakdown combinations are n/a. Old base observations absent from the source are not carried forward.',
 'No new overall scores or missing breakdown scores are calculated.'
 ]};
await fs.writeFile(new URL('conversion-plan.json',dir),JSON.stringify({framework,columns,data,rows,breakdowns,report,historicalYears},null,2));
await fs.writeFile(new URL('source-audit.json',dir),JSON.stringify(audit));
console.log(JSON.stringify({...report,newComponents:report.newComponents.length},null,2));
