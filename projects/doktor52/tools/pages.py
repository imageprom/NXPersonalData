import json,subprocess,re
toc=json.load(open('toc.json'))
n=int(re.search(r'Pages:\s+(\d+)',subprocess.run(['pdfinfo','out1.pdf'],capture_output=True,text=True).stdout).group(1))
pg=[subprocess.run(['pdftotext','-f',str(i),'-l',str(i),'-layout','out1.pdf','-'],capture_output=True,text=True).stdout for i in range(1,n+1)]
norm=lambda t:re.sub(r'\s+',' ',t).strip()
# first page after TOC: page where "1. Почему это важно" appears as a line and not with dots
res={};start=0
for i,t in enumerate(pg):
    if any(norm(l)=='1. Почему это важно' for l in t.split('\n')): start=i;break
cur=start
for e in toc:
    for i in range(cur,n):
        L=[norm(l) for l in pg[i].split('\n')]
        T=norm(e['text'])
        if any(L[k]==T or (L[k] and T.startswith(L[k]) and k+1<len(L) and (L[k]+' '+L[k+1]).startswith(T)) for k in range(len(L))):
            res[e['bm']]=i+1;cur=i;break
    else: print('NOT FOUND',e['text'])
json.dump(res,open('pages.json','w')); print(len(res),len(toc),start)
