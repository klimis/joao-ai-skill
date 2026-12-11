from pathlib import Path
import json,sys,openpyxl
sys.stdout.reconfigure(encoding='utf-8')
ROOT=Path(__file__).resolve().parents[2]
for p in sorted((ROOT/'source').glob('*.xlsx')):
    w=openpyxl.load_workbook(p,data_only=True)
    print('\nSOURCE',p.name)
    for s in w:
        for r in s:
            a={c.coordinate:c.value for c in r if c.value is not None}
            if a: print(json.dumps(a,ensure_ascii=False))
for p in [next((ROOT/'base').glob('*.xlsx')),next(ROOT.glob('*.xlsx'))]:
    w=openpyxl.load_workbook(p,data_only=False)
    print('\nWORKBOOK',p.name)
    for name in ['ReadMe','indice','levels','framework','Comments']:
        print('SHEET',name)
        s=w[name]
        for r in s:
            if name=='framework':
                a={c.coordinate:c.value for c in r if c.value is not None and c.column in [1,2,4,5,6,10,11,13,14,15,16,17,21]}
                if a: print(json.dumps(a,ensure_ascii=False), 'fill',r[0].fill.fgColor)
            else:
                a={c.coordinate:c.value for c in r if c.value is not None}
                if a: print(json.dumps(a,ensure_ascii=False))
    print('DATA HEADERS',[(c.coordinate,c.value) for c in w['data'][2]])
    print('DATA ROW LABELS',[(r[0].coordinate,r[0].value,r[1].value,r[2].value) for r in w['data'].iter_rows(min_row=3) if r[0].value is not None])
    print('NAMES',[(k,v.attr_text) for k,v in w.defined_names.items()])
