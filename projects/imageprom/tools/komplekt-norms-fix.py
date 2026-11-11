import re
md=open('final_table.md').read()
LIST=r'(?:(?:, |–)[\d.]+(?![\d.]*-ФЗ))*'
REF=re.compile(r'(?:п\. \d+ )?(?:ч\. [\d.]+(?:, [\d.]+)*(?: и (?:ч\. )?[\d.]+)? )?ст\. [\d.]+'+LIST)
def fix_cell(c):
    out=[];pos=0
    for m in REF.finditer(c):
        after=c[m.end():m.end()+14]; before=c[max(0,m.start()-12):m.start()]
        if re.match(r'\s*(152-ФЗ|ТК|38-ФЗ|КоАП|ГК)',after) or 'ТК' in before: continue
        if re.match(r' и (?:ч\. [\d.]+ )?ст\. ',after): continue   # «ч. 5 ст. 18 и ст. 18.1»: суффикс получит последняя
        if re.match(r', п\. \d+ ст\.|, ст\. ',after) and 'ТК' in c[m.end():m.end()+40].split(';')[0]: continue
        out.append(c[pos:m.end()]+' 152-ФЗ'); pos=m.end()
    out.append(c[pos:]); return ''.join(out)
def fix_norm(c):
    c=re.sub(r'\bТК\b(?! РФ)','ТК РФ',c)
    c=c.replace('перечень РКН, п','«Примерный перечень документов оператора» Роскомнадзора, п')
    c=c.replace('ПП №','постановление Правительства РФ №').replace('приказ РКН №','приказ Роскомнадзора №').replace('письмо РКН №','письмо Роскомнадзора №')
    return c
lines=md.split('\n'); res=[]
for l in lines:
    if not re.match(r'\| \d',l): res.append(l); continue
    c=l.strip().strip('|').split(' | ')
    c=[x.strip() for x in c]
    for i in (2,3,4,5): c[i]=fix_cell(c[i])
    c[5]=fix_norm(c[5])
    res.append('| '+' | '.join(c)+' |')
new='\n'.join(res)
open('final_table_v122.md','w').write(new)
# diff report
for a,b in zip(lines,res):
    if a!=b:
        ca=a.strip().strip('|').split(' | '); cb=b.strip().strip('|').split(' | ')
        for i,(x,y) in enumerate(zip(ca,cb)):
            if x.strip()!=y.strip(): print(ca[0].strip(),['№','Документ','Описание','Обязательный','Актуальность','Норма','Примеры'][i],'::',y.strip()[:400]); print()
