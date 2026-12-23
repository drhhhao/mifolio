import json, re, zipfile, sys
base='C:/Users/Administrator/AppData/Local/Temp/parity/slides-show-design/'
rows=json.load(open(base+'office-anims.json',encoding='utf-8-sig'))
z=zipfile.ZipFile(base+'office-anims.pptx')
# map slide order -> part
pres=z.read('ppt/presentation.xml').decode(); rels=z.read('ppt/_rels/presentation.xml.rels').decode()
ids=re.findall(r'<p:sldId [^>]*r:id="([^"]+)"',pres)
tgt={m[0]:m[1] for m in re.findall(r'Id="([^"]+)"[^>]*Target="([^"]+)"',rels)}
tgt.update({m[1]:m[0] for m in re.findall(r'Target="([^"]+)"[^>]*Id="([^"]+)"',rels)})
office={}
for r in rows:
    if r.get('err'): continue
    part='ppt/'+tgt[ids[r['slide']-1]].lstrip('/').replace('ppt/','')
    x=z.read(part).decode()
    m=re.search(r'presetID="(\d+)" presetClass="(\w+)" presetSubtype="(\d+)"',x)
    if not m: continue
    key=f"{m.group(2)}:{m.group(1)}"
    office.setdefault(key,{'name':r['name'][13:],'exit':r['exit'],'dur':r['dur'],'sub':int(m.group(3)),'dname':r['dname']})
# mifolio
src=open('C:/Users/Administrator/Desktop/genoffice/packages/pptx-engine/src/anim-presets.ts',encoding='utf-8').read()
mif={}
for m in re.finditer(r"(\w+): def\(\s*(\d+),\s*'(\w+)',\s*(\d+),\s*(\d+)",src):
    mif[f"{m.group(3)}:{m.group(2)}"]={'kind':m.group(1),'dur':int(m.group(5)),'sub':int(m.group(4))}
# hand-written modeled
hand={'entr:1':('appear',0),'entr:10':('fade',500),'entr:2':('flyIn',500),'entr:22':('wipe',500),'entr:16':('splitIn',500),'entr:26':('bounce',2000),'entr:30':('flipIn',500),'entr:23':('zoom',500),'emph:26':('pulse',1000),'emph:8':('spin',2000),'emph:6':('grow',2000),'emph:32':('teeter',1000),'exit:1':('disappear',0),'exit:10':('fadeOut',500),'exit:2':('flyOut',500),'exit:22':('wipeOut',500),'exit:30':('shrink',500),'exit:23':('zoomOut',500)}
for k,(kind,d) in hand.items():
    mif.setdefault(k,{'kind':kind,'dur':d,'hand':1})
out={'both':[], 'officeOnly':[], 'mifOnly':[]}
for k,o in sorted(office.items()):
    if k in mif:
        m=mif[k]; od=round(o['dur']*1000) if o['dur']<1e9 else None
        out['both'].append({'key':k,'office':o['name'],'kind':m['kind'],'officeMs':od,'mifMs':m['dur'],'same':od==m['dur'] or (od==1 and m['dur']==0)})
    else: out['officeOnly'].append({'key':k,'office':o['name'],'ms':o['dur']})
for k,m in mif.items():
    if k not in office: out['mifOnly'].append({'key':k,**m})
json.dump(out,open(sys.argv[1],'w'),indent=1,ensure_ascii=False)
print(len(office),len(mif),len(out['both']),sum(1 for b in out['both'] if not b['same']),len(out['officeOnly']),len(out['mifOnly']))
for b in out['both']:
    if not b['same']: print(b)
print('officeOnly',[ (o['key'],o['office']) for o in out['officeOnly']])
print('mifOnly',[(o['key'],o['kind']) for o in out['mifOnly']])
