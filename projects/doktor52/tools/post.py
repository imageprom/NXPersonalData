import zipfile,sys,re,shutil
src,dst=sys.argv[1],sys.argv[2]
zin=zipfile.ZipFile(src); zout=zipfile.ZipFile(dst,'w',zipfile.ZIP_DEFLATED)
for it in zin.infolist():
    d=zin.read(it.filename)
    if it.filename=='word/document.xml':
        s=d.decode('utf8')
        start='<w:r><w:rPr></w:rPr><w:t xml:space="preserve">@@TOCSTART@@</w:t></w:r>'
        FS='<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \\o "1-2" \\h \\z \\u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>'
        s2=re.sub(r'<w:r>(?:<w:rPr>.*?</w:rPr>)?<w:t[^>]*>@@TOCSTART@@</w:t></w:r>',lambda m:FS,s)
        s2=re.sub(r'<w:r>(?:<w:rPr>.*?</w:rPr>)?<w:t[^>]*>@@TOCEND@@</w:t></w:r>','<w:r><w:fldChar w:fldCharType="end"/></w:r>',s2)
        print('start' , '@@TOCSTART@@' in s2, 'end','@@TOCEND@@' in s2)
        cnt=[0]; stack=[]
        def rn(m):
            if m.group(1)=='Start':
                cnt[0]+=1; stack.append(cnt[0]); return m.group(0).replace(re.search(r'w:id="\d+"',m.group(0)).group(0),'w:id="%d"'%cnt[0])
            i=stack.pop(); return '<w:bookmarkEnd w:id="%d"/>'%i
        s2=re.sub(r'<w:bookmark(Start)[^>]*/>|<w:bookmark(End)[^>]*/>',lambda m: rn(type('M',(),{'group':lambda self,k=0:(m.group(0) if k==0 else ('Start' if m.group(1) else 'End'))})()),s2)
        d=s2.encode('utf8')
    if it.filename=='word/styles.xml':
        t=d.decode('utf8')
        blocks=list(re.finditer(r'<w:style [^>]*w:styleId="([^"]+)".*?</w:style>',t,re.S))
        last={}
        for m in blocks: last[m.group(1)]=m.start()
        for m in reversed(blocks):
            if last[m.group(1)]!=m.start(): t=t[:m.start()]+t[m.end():]
        d=t.encode('utf8')
    zout.writestr(it,d)
zout.close()
