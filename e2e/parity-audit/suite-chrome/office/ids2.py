import json
s = json.load(open('../ribbon-structure.json', encoding='utf8'))
CORE = {'word': ['TabHome','TabInsert','TabDrawInk','TabWordDesign','TabPageLayoutWord','TabReferences','TabMailings','TabReviewWord','TabView','HelpTab'],
        'excel': ['TabHome','TabInsert','TabDrawInk','TabPageLayoutExcel','TabFormulas','TabData','TabReview','TabView','TabAutomate','HelpTab'],
        'powerpoint': ['TabHome','TabInsert','TabDrawInk','TabDesign','TabTransitions','TabAnimations','TabSlideShow','TabRecording','TabReview','TabView','HelpTab']}
CTX = ['TabTableToolsDesign','TabTableToolsLayout','TabTableToolsDesignExcel','TabPictureToolsFormat','TabDrawingToolsFormat','TabChartToolsDesignNew','TabChartToolsFormatNew']
for app, tabs in s.items():
    ids = []
    for t in tabs:
        if t['tab'] in CORE[app] or t['tab'] in CTX:
            ids.append(t['tab'])
            for g, cs in t['groups']:
                if g: ids.append(g)
    open(f'../ids2-{app}.txt', 'w', encoding='utf8').write('\n'.join(dict.fromkeys(ids)))
    print(app, len(ids))
