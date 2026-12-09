# CDI 2025 conversion

38 countries, 51 score series, 1,938 verified numeric scores.

No index-specific processing guide was present in lab/cdi. Applied AGENTS.md, REUSABLE_TASK.md and the base ReadMe.

Only the explicitly requested 2025 ranking sheets were imported, including the leading space in Development Finance sheet name " 2025". Other sheets were inspected as underlying calculations, exports and supporting raw data.

User confirmed inclusion of every column F score block. There are 8 component blocks and 42 normalized indicator blocks. The latter retain their Indicator classification and are selected in levels; no raw indicator values were imported.

Source F values are stored as 0-1 percentage fractions. Multiply by 100 to preserve their published percentage meaning on the base 0-100 scale. Preserve full available precision; do not round workbook scores to website display precision.

Overall CDI scores use the 38 published integer scores from the CGD 2025 website, with country group All and income adjustment OFF. Higher precision overall values are not exposed in the visible table and are not invented.

All 304 component scores agree with the corresponding website percentages to their displayed whole-percent precision.

All 42 existing indicator identities remain represented. Migration separates Migrants and Refugees in source row 10. Old combined SC7 is retained in red, two new groupings SC24 and SC25 are green, and I9/I10/I11 are reparented accordingly. Other broad groups have supported counterparts in the source top header rows and website.

No synthetic scores are calculated for unscored thematic or subcomponent groupings. SC1 and SC2 are structural single-indicator groupings; their actual F blocks are exported once as I1 and I2.

Only 2025 source scores replace the base data. The 2023 base values are a framework reference, not current-source observations. Russia and Israel are absent from this release and are not carried forward.

Ranks (column D), raw metrics, standardised z-scores, income-adjusted scores, right-hand calculation and comparison tables, and raw historical input years are excluded.

Country aliases: Czechia=CZE, Slovak Republic=SVK, UAE=ARE, Türkiye/Turkey=TUR, verified against the base countries lookup.

The original auxiliary data scaled sheet contains two #REF! cells. It is unrelated to imported scores and is preserved unchanged.

Validation: all 1,900 source scores were checked against the original XML cells and independently recomputed from the source normalization inputs. All 38 overall scores match the published website. Country/year and framework codes are unique, all parents are valid, hierarchy is acyclic, sibling order is unique, highlights were verified across complete rows, and all input hashes are unchanged.
