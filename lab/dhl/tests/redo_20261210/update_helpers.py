from pathlib import Path
import json,shutil
RUN=Path(__file__).resolve().parent;D=RUN.parents[1]
for filename,target in [('prepare-dhl.py','prepare_redo.py'),('validate-dhl.py','validate_redo.py')]:
 assert (RUN/'previous'/filename).exists()
 (D/filename).write_text('from pathlib import Path\nimport runpy\nrunpy.run_path(str(Path(__file__).resolve().parent / "tests/redo_20261210/'+target+'"), run_name="__main__")\n',encoding='utf-8')
assert (RUN/'previous/build-dhl.mjs').exists()
(D/'build-dhl.mjs').write_text("process.argv[2] = process.argv.includes('--before') ? 'before' : process.argv.includes('--final') ? 'final' : 'build';\nawait import('./tests/redo_20261210/build_redo.mjs');\n",encoding='utf-8')
shutil.copy2(RUN/'plan.json',D/'conversion-plan.json');shutil.copy2(RUN/'source-evidence.json',D/'source-audit.json')
(D/'README.md').write_text('''# DHL conversion

The December 2026 redo imports the seven source score sheets and retains current methodological components without observations. The workbook contains 180 countries/territories and observation years 2001–2024. The verified publication edition is 2026.

Approved mapping: Global Connectedness to DHL, Depth to C1, Breadth to C2, and the combined Trade/Capital/Information/People pillar scores to P1/P2/P3/P4. D1–D8 retain their depth-only/breadth-only meanings. Their eight score columns are n/a because the supplied Excel does not contain those split scores.

The current framework has 56 nodes: fifteen aggregates and 41 directional indicator definitions across thirteen country-level flow families. Nine obsolete definitions were removed. Nineteen definitions (P1–P4 and I36–I50) were added in green. Missing current data are not marked red. The indicator level remains unselected because no indicator observations are supplied. No raw values or normalised fallback values were invented. indice.description is unchanged.

All 25,677 supplied numeric scores are preserved at full precision. Missing cells remain n/a. Scale metadata are stored in framework type/min/max; raw units belong in the unit field. Comments contains current methodology, code mapping, removals and availability notes.

Current adapters and evidence are in tests/redo_20261210. prepare-dhl.py creates the fresh plan; build-dhl.mjs authors it; validate-dhl.py validates the saved canonical workbook. The native packaging stage uses root preserve-template.py for indice,framework,data,Comments, then finish_package.py and validate_redo.py --publish. Use fresh intermediate filenames when repeating packaging. Original inputs remain untouched; the preceding workbook, reports and helpers are backed up in the run’s previous directory.

See tests/redo_20261210/audit-report.md for complete findings, sources and limitations. Native Excel reopening was not tested.
''',encoding='utf-8')
print('Updated DHL helpers and documentation')
