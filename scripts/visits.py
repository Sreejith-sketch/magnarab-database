import pdfplumber, sys, json, re
p=pdfplumber.open(sys.argv[1]).pages[0]
ws=p.extract_words(extra_attrs=['size','fontname'])
ws=[w for w in ws if w['top']>60 and w['top']<1660]
cols={}
for w in ws:
    c=int((w['x0']-30)//233.0)
    w['mid']=(w['top']+w['bottom'])/2
    cols.setdefault(c,[]).append(w)
rows=[]
for c in sorted(cols):
    L=sorted(cols[c],key=lambda w:w['mid'])
    groups=[]
    for w in L:
        if groups and abs(w['mid']-groups[-1][-1]['mid'])<3.5: groups[-1].append(w)
        else: groups.append([w])
    for g in groups:
        g.sort(key=lambda w:w['x0'])
        hdr=[w for w in g if 'Bold' in w['fontname']]
        if hdr and all('Bold' in w['fontname'] for w in g):
            sizes={round(w['size'],1) for w in g}
            rows.append(dict(col=c,y=round(g[0]['mid']),kind='hdr' if 9.2 in sizes else 'sub',text=' '.join(w['text'] for w in g)))
            continue
        name=[w for w in g if not ('Montserrat' in w['fontname'] and round(w['size'],1)==7.1 and 'Medium' not in w['fontname'])]
        phone=[w for w in g if w not in name]
        rows.append(dict(col=c,y=round(g[0]['mid']),kind='row',name=' '.join(w['text'] for w in name),phone=' '.join(w['text'] for w in phone),sizes=sorted({round(w['size'],1) for w in name})))
json.dump(rows,sys.stdout,ensure_ascii=False,indent=0)
