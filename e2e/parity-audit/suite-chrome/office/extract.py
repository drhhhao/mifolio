import sys, json, openpyxl
from collections import OrderedDict
out = {}
for app in ['word','excel','powerpoint']:
    wb = openpyxl.load_workbook(f'../dl/{app}controls.xlsx', read_only=True)
    ws = wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))[1:]
    tabs = OrderedDict()
    for r in rows:
        name, typ, tabset, tab, group, parent, sparent = r[:7]
        if not tab: continue
        key = f'{tabset}||{tab}'
        t = tabs.setdefault(key, {'tabset': tabset, 'tab': tab, 'groups': OrderedDict()})
        if typ == 'group' and not group:
            t['groups'].setdefault(name, [])
        elif group and not parent:
            t['groups'].setdefault(group, [])
            if typ != 'group': t['groups'][group].append([name, typ])
    out[app] = [{'tabset': t['tabset'], 'tab': t['tab'], 'groups': [[g, c] for g, c in t['groups'].items()]} for t in tabs.values()]
json.dump(out, open('../ribbon-structure.json','w',encoding='utf8'), ensure_ascii=False, indent=1)
for app, tabs in out.items():
    print('==', app)
    for t in tabs: print(' ', t['tabset'], '|', t['tab'], '|', len(t['groups']))
