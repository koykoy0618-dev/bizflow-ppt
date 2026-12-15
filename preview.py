import sys,subprocess,os,shutil
from pptx import Presentation
src,out,*nums=sys.argv[1:]
os.makedirs(out,exist_ok=True)
for n in nums:
    n=int(n); p=Presentation(src)
    ids=p.slides._sldIdLst; lst=list(ids)
    for i,s in enumerate(lst):
        if i!=n-1: ids.remove(s)
    f=f'{out}/s{n}.pptx'; p.save(f)
    subprocess.run(['qlmanage','-t','-s','1400','-o',out,f],capture_output=True)
    os.rename(f+'.png',f'{out}/s{n}.png'); os.remove(f)
