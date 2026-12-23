import json
s = json.load(open('../ribbon-structure.json', encoding='utf8'))
out = {}
for app in ['word','excel','powerpoint']:
    lab = json.load(open(f'../labels2-{app}.json', encoding='utf-8-sig'))
    ids = [l.strip() for l in open(f'../ids2-{app}.txt', encoding='utf8')]
    L = lambda i: (lab.get(i) or {}).get('label') or f'<{i}>'
    tabs = []
    for t in s[app]:
        if t['tab'] in ids:
            tabs.append({'id': t['tab'], 'label': L(t['tab']), 'groups': [[g, L(g)] for g, _ in t['groups'] if g]})
    out[app] = tabs
    print('==', app)
    for t in tabs: print(f"  [{t['label']}] " + ' | '.join(g[1] for g in t['groups']))
json.dump(out, open('../office-ribbon-zh.json','w',encoding='utf8'), ensure_ascii=False, indent=1)
