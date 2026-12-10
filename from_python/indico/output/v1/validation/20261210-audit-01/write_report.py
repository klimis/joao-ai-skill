import csv,json
from pathlib import Path
R=Path(__file__).parent
j=json.loads((R/'workbook-inspection.json').read_text('utf-8'));p=json.loads((R/'authoring-payload.json').read_text('utf-8'))
issues=json.loads((R/'issues.json').read_text('utf-8'))
issues['source_units']={'severity':'warning','scope':'Indicators info, notably F-SOC2 unit % for average years of education','status':'source metadata retained verbatim; needs publisher clarification, no invented replacement'}
issues['visual_clipping']={'severity':'warning','scope':'original data!C3:BV155','actual':'Long unformatted decimals exceed narrow columns; visible leading digits clipped','status':'fixed with wider columns and a numeric display format; stored precision retained'}
issues['stale_raw_metadata']['details']={'updated_names':28,'populated_descriptions':52,'populated_units':52,'changed_directions':21,'raw_types':52,'removed_unsupported_bounds':104}
(R/'issues.json').write_text(json.dumps(issues,ensure_ascii=False,indent=2),'utf-8')
base={r['cells']['A']:r['cells'] for r in j['base']['sheets']['framework']['rows'][1:]};changes=[]
for row in p['framework'][1:]:
 code=row[0]
 for i,v in enumerate(row):
  key=chr(65+i)
  if code not in base or base[code].get(key)!=v:
   changes.append({'code':code,'field':p['framework'][0][i],'before':base.get(code,{}).get(key),'after':v,'evidence':'Indicators info and source hierarchy; raw-data guide override'})
with (R/'framework-changes.csv').open('w',encoding='utf-8-sig',newline='') as f:
 w=csv.DictWriter(f,fieldnames=list(changes[0]));w.writeheader();w.writerows(changes)
text='''# INDICO Python export validation

Audit date: 10 December 2026. Run: `20261210-audit-01`. Selected version: **v1**, the highest numeric output version. One primary export was present. No reviewed copy existed when this audit began.

**Original verdict: FAIL.** The export copied the wrong source sheet and omitted countries and indicators. **Reviewed verdict: CORRECTED, with source and inherited-template warnings.**

## Scope and governing instructions

- Source: `from_python/indico/input/source/Coherence Index-2025_web_EN.xlsx`.
- Base: `from_python/indico/input/base/data-hub_index_scoreboard_template_Coherence_Index_2023.xlsx`.
- Original: `from_python/indico/output/v1/export.xlsx`.
- Reviewed: `from_python/indico/output/v1/export_newversion.xlsx`.
- Guide: `from_python/indico/input/user/guide.txt`, read in full. It explicitly requires the **Raw data** sheet and **ISO3** column. This overrides the template's generic aggregate-only default.
- All four source sheets were inspected: About (scope), Raw data (eligible observations), Indicators info (54 indicator definitions, units and direction), Indico 2025 (aggregate hierarchy and proof that original values came from the wrong sheet). Aggregate/normalized values were excluded from the reviewed data. Their 20 framework nodes remain as structural parents.
- The source contains one release, 2025. The paired `*-year` fields are underlying measurement dates/periods, not additional index releases. The template explicitly uses the latest **release year** for this index, so data!B is 2025. Every underlying year/period, including blank and `No encontrado`, is retained in the per-observation audit evidence and unchanged source workbook. No period was coerced to a fabricated single year.
- No breakdown dimensions occur in the eligible source. The template's example breakdown list was preserved and is not referenced by any reviewed data column.

## Observation reconciliation

An observation slot is a country × release × indicator key, including explicit missing entries. Numeric comparison tolerance is absolute 1e-12 or relative 1e-14, allowing only Excel/IEEE serialization precision. No scaling, rounding of stored values, inversion, imputation or aggregate calculation was applied.

| Check | Original export | Reviewed copy |
| --- | ---: | ---: |
| Countries | 153 | 158 |
| Data series | 72 (20 aggregates + 52 normalized indicators) | 54 raw indicators |
| Total stored slots | 11,016 | 8,532 |
| Expected raw slots | 8,532 | 8,532 |
| Common keys matching expected raw values | 487 | 8,532 |
| Common keys with different values | 7,469 | 0 |
| Missing expected keys | 576 | 0 |
| Extra keys | 3,060 | 0 |
| Duplicate keys | 0 | 0 |

All 11,016 original values matched cells in **Indico 2025**, confirming accurate copying of the wrong sheet. The 487 raw matches are coincidences and do not establish compliance with the raw-data guide. Reviewed counts comprise **8,330 numeric values + 201 blank source values converted to n/a + 1 malformed text value converted to n/a**. No all-n/a series was found.

The 576 missing keys comprise 270 keys for the five omitted countries, plus 306 keys for the two omitted indicators in the other 153 countries. The new indicators span 316 slots across all 158 countries; 10 overlap the omitted-country group.

## Findings and disposition

1. **CRITICAL — Wrong source semantics. Fixed.** Original `data!C3:BV155` holds normalized/aggregate scores from Indico 2025, contrary to the guide's Raw data requirement. Replaced with all 54 raw indicator series in source order. The complete comparison is in `original-observation-comparison.csv`.
2. **ERROR — Five countries omitted. Fixed.** BTN (Bhutan), SSD (South Sudan), TJK (Tajikistan), TKM (Turkmenistan), WSM (Samoa) were discarded as unmapped even though all five exist in both base country lookups. Added their 2025 rows, without treating them as invalid countries. No Kosovo alias occurs in this source or base. The approved XXK/XKK/XKX → XKX rule remains applicable; no alias-related warning was created.
3. **ERROR — Two new indicators omitted. Fixed.** S-EMP3 (modern slavery prevalence) and S-EMP4 (fundamental labor rights) are explicitly identified in Raw data CC/CE and Indicators info rows 41/42. Added under TRA_SOC_EMP, framework rows 61/62, green across all 21 fields. There are now 74 framework nodes. All 72 base nodes still occur in the 2025 structure; none requires red absence marking. Codes are unique, parents resolve and the hierarchy has no cycles. Order follows the source hierarchy.
4. **ERROR — Level selection inconsistent. Fixed.** Original selected only Index, Sub-index and Transitions while also exporting 65 columns at unselected levels. For the explicit raw-data task, only Indicator is selected; 20 aggregate nodes remain in framework but have no data columns. The workbook still describes the publisher's product as an Index. This guide-specific raw export is explained in indice!R2 and Comments; native production-import acceptance has not been tested.
5. **ERROR — Metadata described normalized scores rather than raw values. Fixed.** For 52 existing leaves, added source definitions and units, changed type from score to indicator, removed 104 unsupported 0/100 bounds, and changed 21 directions from +1 to -1 according to Indicators info. Updated 28 names from the supplied dictionary, including revised legal-discrimination and gender-gap definitions. New leaves receive the same source-supported metadata. The 2025 source's normalized bounds are not treated as physical limits for raw values. Full field changes are in `framework-changes.csv`.
6. **ERROR — Stale summary counts. Fixed.** indice!L2:M2 was 52 indicators / 153 entities. It is now 54 / 158. Latest release remains correctly 2025. Unrelated developer, category and contact information is retained because the source supplies no evidenced replacement.
7. **WARNING — Malformed source value. Source issue remains unresolved.** Raw data!C2 (AFG, D-SC1) literally contains `Datab`, not a score. Reviewed data!C3 is `n/a`, documented in Comments and source-problems.json. No attempt was made to reverse a normalized score into a raw value. This differs from the 201 genuine blank source values, whose provenance is separately recorded.
8. **WARNING — Questionable source units. Retained, unresolved.** Indicators info labels F-SOC2, average number of education years, with `%`; other supplied units may also merit methodological review. The dictionary was used verbatim. No independently justified replacement unit was available, so none was invented.
9. **WARNING — Historical URLs. Retained, unresolved.** indice!H2:I2 and their hyperlink targets still point to the 2023 report/dataset. The official homepage was inaccessible through the retrieval service; no evidenced 2025 report/data URLs could be verified. Historical URLs are retained and explicitly documented rather than replaced with guessed addresses. No 2025 licensing statement or current developer/contact replacement was established from the supplied source.
10. **WARNING — Formula caches removed by the Python writer. Fixed.** All seven original formula caches in data scaled and countries were empty. Native base parts restore them; four direct data references were refreshed for the new C2/D2 headers and 2025 year. Formula text is preserved.
11. **WARNING — Inherited auxiliary defects/external dependencies. Preserved, unresolved.** data scaled!C3:D3 contain broken `data!#ref!` references with #NAME? caches, and countries!M2 is a VLOOKUP yielding #N/A for its blank helper input. These predate the converter and are outside the populated import-data range. Two external-link packages and six scoped names referring to external files remain; those external files were not supplied or refreshed. The inactive data scaled sheet is explicitly an IT-team step. No usable aggregate or scaling formula was fabricated to replace these legacy errors.
12. **WARNING — Original numeric display clipped. Fixed.** Long decimals overflowed narrow data columns, obscuring leading digits in the rendered export. Columns were widened and numeric display formatted; all underlying numeric precision is retained. New framework text wraps and green additions were inspected visually.
13. **ERROR — Inherited framework order violates the template. Fixed.** The original retained global values 1–72 instead of restarting order within each parent, contrary to ReadMe and the framework!F1 note. Corrected 71 existing nodes and assigned source-supported sibling positions to the two new indicators. All sibling groups now use 1..N in source sequence; codes, hierarchy and physical data-column ordering remain stable.

## Producer claims checked

The producer marked its plan valid, claimed no framework changes, and said observations were preserved. Its own warning acknowledged the operator's Raw data request but selected Indico 2025 after a rejected raw-key candidate. That fallback does not satisfy the guide. It also acknowledged S-EMP3/S-EMP4 and left them unmapped. Independent extraction finds no duplicate country/release/indicator keys in the requested raw layout. Its restricted-country warning incorrectly excludes five codes already present in the base. Producer logs, plans, inspections and reports remain unchanged; their PASS flags were not used as verification.

## Saved-file verification and preservation

The corrected file was independently reopened with openpyxl, using a fresh row-wise extraction directly from the original source rather than trusting the authoring intermediate. All **8,532** eligible keys and values were checked; **zero missing, extra, duplicate or mismatched keys/values** remain under the documented handling of the malformed cell. All 54 source metadata records, all 74 framework nodes and all authored framework fields were checked. New row fills cover every field.

The ZIP passed CRC checks. All 63 native base package parts remain present. Unaffected parts are byte-for-byte identical; comments/VML, external links, workbook relationships, named ranges, validations and hyperlinks are preserved. Named framework range A2:A495 already covers all 74 nodes, so no extension was needed. Calculation mode is autoNoTable with iterative calculation enabled (100 iterations, 0.001 delta). Only intentionally authored sheets/styles, calculation settings and dependent cached cells differ from the native base. Sheet names, order and visibility remain unchanged. Source, base, original export and all original producer-file hashes were verified unchanged.

Changed regions were rendered before and after editing, and the saved reviewed file was reopened for final rendering. **Native Microsoft Excel, external linked files and the COIN production importer were not exercised.** The three inherited helper error cells and publisher/source uncertainties above remain visible limitations, not passed checks.

## Evidence files

- `input-hashes.json`: frozen source/base/original/producer-file hashes.
- `workbook-inspection.json`: typed source/base/original inventory.
- `audit_indico.py`: independent source-specific mapping and original reconciliation.
- `source-observations.json`: all 8,532 slots with source cells and original measurement years.
- `original-observation-comparison.csv`: complete union-of-key original comparison.
- `framework-changes.csv`: complete field-level framework changes.
- `issues.json` and `source-problems.json`: machine-readable findings.
- `finalize_verify.py` and `final-verification.json`: independent saved-file checks.
- `final-data.png` and `final-framework.png`: final workbook visual checks.
'''
(R/'audit-report.md').write_text(text,'utf-8')
print('Report and complete issue evidence written')
