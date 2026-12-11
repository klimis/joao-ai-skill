from pathlib import Path
import json,hashlib
RUN=Path(__file__).resolve().parent;p=json.loads((RUN/'plan.json').read_text(encoding='utf-8'));target=Path(p['output'])
checks={'saved_workbook_full_independent_recheck':'passed','formula_scan':'passed','worksheet_schema_order_and_error_caches':'passed: 14 worksheet parts','country_lookup_tests':json.loads((RUN/'lookup-tests.json').read_text(encoding='utf-8')),'visual_review':'passed: data, metadata, levels, Comments, new framework definitions, reference dates, footnotes and units; revised views inspected after fitting text','native_excel_reopening':'not performed','canonical_review':str(target),'sha256':hashlib.sha256(target.read_bytes()).hexdigest(),'input_hashes_reverified':True}
(RUN/'final-checks.json').write_text(json.dumps(checks,ensure_ascii=False,indent=2),encoding='utf-8')
print('Recorded final checks; canonical workbook and audit report exist:',target.exists(),(RUN/'audit-report.md').exists())
