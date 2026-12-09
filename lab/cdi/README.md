# CDI 2025 conversion

Base: `data-hub_Commitment to Development_index_2023.xlsx`.

The eight component `.xlsm` files supply all 50 ranking blocks in column F of their 2025 sheets. Development Finance has a leading space in its sheet name (` 2025`). `overall-2025.json` records the visible 2025 CGD ranking table, retrieved on 8 December 2026 with income adjustment off. Component percentages from that table independently check the workbook component scores.

No index-specific guide was present. The base ReadMe and project instructions were followed, with the user's explicit confirmation to include all normalized indicator score blocks. The data sheet retains the base name `data scores`.

The source-specific extraction mapping is in `mapping.json`. It is consumed by this adapter workflow, rather than the shared single-source exporter. Each normalized observation retains source-cell evidence.

Reproduction order (use the bundled Python/Node runtime):

1. `python inspect_cdi.py`
2. `python cdi_adapter.py`
3. `node tests/build_cdi.mjs`
4. `python tests/package_validate.py`
5. `node tests/verify_saved.mjs`

The packaging step uses the project's `preserve-template.py` helper to retain native template parts and refuses to replace an existing final workbook. The validation independently reads the original source XML, recalculates its normalization inputs, checks every exported score, verifies framework parents, sibling order and highlighting, and verifies unchanged input hashes. See `conversion-report.md` and the final `.report.json` for scope and findings.
