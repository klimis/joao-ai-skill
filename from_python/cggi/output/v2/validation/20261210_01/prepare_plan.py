from audit_cggi import *
year=2026
description='The Chandler Good Government Index measures the capabilities and effectiveness of 133 national governments through 35 indicators grouped into seven pillars.'
edits={'indice':{'D2':year,'M2':133,'H2':'https://chandlergovernmentindex.com/download-resource/?file=10256','O2':'info@chandlergovernmentindex.com'},'framework':{'C2':description},'Comments':{},'data scaled':{'C3':None,'D3':None},'countries':{'M2':{'formula':'=IF(L2="","",VLOOKUP(L2,$G$2:$H$246,2,0))'}}}
orders={None:['CGGI'],'CGGI':codes[1:],'LFS':[f'LFS_{i}' for i in range(1,6)],'RLP':[f'RLP_{i}' for i in range(1,5)],'SIN':[f'SIN_{i}' for i in range(1,5)],'FST':[f'FST_{i}' for i in range(1,5)],'AMP':[f'AMP_{i}' for i in range(1,5)],'GIR':['GIR_1','GIR_2','GIR_4','GIR_3'],'HPR':['HPR_7','HPR_6','HRP_10','HPR_1','HPR_2','HPR_3','HPR_4','HPR_8','HPR_9','HPR_5']}
for ri,f in enumerate(framework,2):
 code,name,desc,level,parent,*_=f
 edits['framework'][f'F{ri}']=orders[parent].index(code)+1
 if ri<10:
  edits['framework'][f'P{ri}']=year
  edits['framework'][f'O{ri}']=None
 else:
  edits['framework'][f'P{ri}']=None
  edits['framework'][f'X{ri}']='Values unavailable in supplied source. See Comments.'
leaf_codes=[f[0] for f in framework[8:]]
notes=[
 'Release corrected to 2026 with user confirmation. Source DataTable labels all rows 2025, but its 133-country scope and Singapore score 0.884 match the publisher’s 2026 edition. Original inputs are preserved.',
 'Coverage: 133 countries, one overall score and seven pillar scores. Restored 16 omitted countries: '+', '.join(summary['missing_countries'])+'. All 1,064 supplied scores are retained without rescaling.',
 'No framework components removed. All 43 definitions remain current: overall index, seven pillars and 35 base indicators. Missing indicator observations do not make those indicators unused. No new definitions.',
 'Base-indicator limitation: all 35 indicators have no raw values, units or normalised observations in the supplied aggregate-only source. Raw-value availability has not been established. No fallback is claimed and no indicator values are invented. Indicator level remains unselected.',
 'Affected indicator codes: '+', '.join(leaf_codes)+'.',
 'The eight supplied series use type=score, min=0, max=1. Updated the framework description, report link and contact email. The indice description retains its original 120-country wording, as requested. Coverage is 133 in the entity count and data.',
 'Removed outdated 2025-specific normalisation-frontier prose and historical base-indicator reference years that are not established for this 2026 dataset. Retained supported framework definitions and stable codes, including HRP_10 (Price Stability).',
 'Framework order now follows siblings within each parent, using the current published hierarchy. Cleared two obsolete broken scaling examples and guarded the blank country-lookup helper.',
 'Only the supplied edition is imported. Historical data in the base are preserved in the input, not copied into the current release. Native template annotations, drawings and custom XML are preserved.'
]
for r,note in enumerate(notes,4):edits['Comments'][f'A{r}']=note
plan={'base':str(BASE),'original':str(EXPORT),'rows':[[r[0],year,*r[2:]] for r in sorted(rows)],'codes':codes,'edits':edits,'notes':notes,'missing_leaf_codes':leaf_codes,'links':{'H2':'https://chandlergovernmentindex.com/download-resource/?file=10256','O2':'mailto:info@chandlergovernmentindex.com'}}
(RUN/'edit-plan.json').write_text(json.dumps(plan,ensure_ascii=False,indent=2),encoding='utf-8')
