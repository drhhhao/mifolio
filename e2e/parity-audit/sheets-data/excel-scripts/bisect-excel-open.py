import zipfile,re,subprocess,os,sys
src=r'C:/Users/Administrator/AppData/Local/Temp/parity-sd-formulas-nospill-MRjgm8/formulas-nospill.xlsx'
z=zipfile.ZipFile(src); base=z.read('xl/worksheets/sheet1.xml').decode()
cells=re.findall(r'<c r="(K\d+)"[^>]*><f[^>]*>([^<]*)</f>', base)
names=[c[0] for c in cells]
k=0
def attempt(keep):
    global k; k+=1
    keepset=set(keep)
    def fix(m):
        return m.group(0) if m.group(1) in keepset else '<c r="'+m.group(1)+'"></c>'
    s=re.sub(r'<c r="(K\d+)"[^>]*>(?:<f[^>]*>[^<]*</f>)?.*?</c>', fix, base)
    zp=f'b{k}.zip'; out=zipfile.ZipFile(zp,'w',zipfile.ZIP_DEFLATED)
    for i in z.infolist():
        d=z.read(i.filename)
        if i.filename=='xl/worksheets/sheet1.xml': d=s.encode()
        out.writestr(i.filename,d)
    out.close(); xp=f'b{k}.xlsx'; os.replace(zp,xp)
    r=subprocess.run(['powershell','-NoProfile','-ExecutionPolicy','Bypass','-File',r'..\t4.ps1',os.path.abspath(xp)],capture_output=True,text=True,encoding='utf-8',errors='replace')
    return r.stdout.startswith('OK')
lo,hi=0,len(names)
print('total',len(names), 'all', attempt(names))
culprits=[]
def find(group):
    if attempt(group): return
    if len(group)==1: culprits.append(group[0]); print('CULPRIT',group[0],dict(cells)[group[0]]); return
    mid=len(group)//2; find(group[:mid]); find(group[mid:])
find(names)
print('culprits',culprits)
