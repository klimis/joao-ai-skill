# OURdata conversion

Completed for the **2026 edition with data year 2025**, as explicitly requested. Output: `data-hub_index_scoreboard_template_2025_newversion.xlsx`.

- 41 country rows and 164 original scores: overall index, data availability, data accessibility, and government support to data re-use.
- OECD benchmark row ignored entirely per user instruction. Source blank separator row 38 ignored.
- Four new framework nodes highlighted green across all 24 fields. No missing pre-existing components: the base framework was empty. No third-level nodes created.
- Source values were copied without recalculating the composite or changing the scale. Three zeros retained; no missing scores. Display uses two decimal places; original numeric cell precision is preserved.

## Guide and mapping

Read `guide.txt` before workbook mapping. It requires the empty 2025 data-hub template; a new overall node with the three named child pillars; metadata from the linked JRC page; and no third-level indicators. The phrase “no source file for this framework” was interpreted as the absence of a populated framework, because a separate source workbook containing scores is supplied.

The source has one sheet, `Dati`. Column A is the country ISO3 code; B/C/D are the three pillars; E is the composite. It contains no year column. A fresh per-index adapter uses this observed layout; output columns C:F are reordered as OURDATA/P1/P2/P3. Country codes are checked against the template lookup. The overall code and P1–P3 are local framework identifiers. Index and Pillar are selected in `levels`.

User-specified edition 2026 and data year 2025 override the template instruction to repeat latest release in data. `indice!D2` is 2026, `data!B3:B43` is 2025, and `framework!P2:P5` is 2025. OECD describes these as the 2025 results, published in 2026; the surveyed policy reference period was 2023–2024.

## Metadata evidence

Accessed 26 September 2026:

- [JRC Explorer](https://composite-indicators.jrc.ec.europa.eu/explorer/indices/ourdata/open-useful-reusable-government-data-index): inspected using the browser. Its 2019 release, 32-entity and 24-indicator metadata are historical; not substituted for current source coverage.
- [OECD 2026 results publication](https://www.oecd.org/en/publications/digital-government-index-and-open-useful-and-re-usable-data-index_6347ec74-en.html): publication date 16 February 2026; 2025 results and reference period. The PDF acknowledgements identify Cecilia Emilsson as OURdata co-ordinator. Annex C confirms original scores range from zero to one.
- [Digital Government Outlook 2026, Annex Table 1.B.1](https://www.oecd.org/en/publications/digital-government-outlook_0496b2bc-en/full-report/digital-governments-at-a-turning-point_0491aad4.html): supports identification of the supplied score edition. All imported values still come from the supplied file.
- [OECD methodological overview](https://www.oecd.org/en/publications/government-at-a-glance-2025_0efd0bcd-en/full-report/ourdata-index_2eaaccc9.html): first launch 2015, published historical editions, pillar meaning and aggregation. Irregular periodicity reflects the actual edition sequence.
- [OECD contact page](https://www.oecd.org/en/publications/implementing-chile-s-national-digital-identity-strategy_04a67b8b-en/full-report.html): verifies Cecilia.Emilsson@oecd.org. Contact role for OURdata is established separately by the 2026 report.

Categories are analyst classifications based on the index subject: SDG16; EC priority “Protecting our democracy, upholding our values”; Digital economy and society; Governance. OECD developer type uses template code `io`.

The current underlying-indicator count is not established on a basis comparable to the historical JRC count. `indice!L2` is therefore blank. The 146 question-level items in the 2026 methodology are not silently treated as the same concept. This is also explained in Comments. No JRC audit URL was identified, so that field remains blank.

## Validation and preservation

Independent read-back with openpyxl compared every output score to the original workbook, not just the mapping: **164/164 passed**. XML checks additionally confirmed exact raw numeric text preservation. Country/year uniqueness, four unique framework codes, valid parent hierarchy, selected levels, source boundaries, green fills, original scale, release/data year distinction, and OECD exclusion all passed.

Input SHA256 hashes are unchanged. The output changes only the intended metadata, categories, levels, framework and data sheets plus styles and package entries needed for a Comments sheet. **53 unrelated existing package parts remain byte-identical**. Comments is inserted immediately after breakdowns, as the template requires for supporting sheets.

Pre-existing template helper errors in `data scaled` and `countries!M2` are preserved; no imported score or populated metadata cell is an Excel error. No source formulas require recalculation. Final framework, data, metadata and supporting-note ranges were rendered and visually checked. Mapping, exact source-cell provenance and machine-readable validation results are saved alongside the workbook.
