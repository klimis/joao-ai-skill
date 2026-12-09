# WIDS conversion

This pair uses `guide.txt`: edition 2026, data year 2025, retain only the overall WIDS component and replace its old children with five level-2 dimensions. New dimensions are green. The 28 old children are removed under the explicit guide rule.

`prepare-wids.py` inspects the source headers and produces `conversion-plan.json`. `build-wids.mjs` authors the updated sheets with Artifact Tool. The shared root `preserve-template.py` packages those sheets while preserving other native workbook parts. `validate-wids.py` compares all 192 score positions against the source and writes the output report. `render-final.mjs` renders the saved workbook for visual checks. Run with the bundled Python and Node runtimes; the local node_modules junction points to the bundled dependencies.

Packaging arguments: `--base <base.xlsx> --authored lab/wids/tests/authored.xlsx --output <base_newversion.xlsx> --sheets framework,data,levels,indice,categories,Comments`. The packager refuses to overwrite an existing export.

31 countries and the EU average are retained. Four blank scores become `n/a`. Undefined source asterisk markers are preserved in Comments. Existing helper-sheet errors remain unchanged. Future sources must be inspected afresh; this adapter asserts this pair's headers and year and is not a universal layout assumption.
