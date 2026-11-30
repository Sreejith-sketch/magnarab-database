import pdfplumber, re, sys, json
from collections import defaultdict
path=sys.argv[1]
pdf=pdfplumber.open(path); p=pdf.pages[0]
words=p.extract_words(keep_blank_chars=False, use_text_flow=False, extra_attrs=["size","non_stroking_color"])
# legend codes: small font words matching code, followed on same line by text
codes=[w for w in words if re.fullmatch(r'[MHLC]\d+',w['text'])]
# group by size
from collections import Counter
print(Counter(round(w['size'],1) for w in codes), file=sys.stderr)
out=[]
for c in codes:
    line=[w for w in words if abs(w['top']-c['top'])<0.6 and abs(w['size']-c['size'])<0.05 and w['x0']>c['x1'] and w['x0']<c['x1']+220 and w is not c]
    line.sort(key=lambda w:w['x0'])
    # stop at gap > 15
    txt=[];last=c['x1']
    for w in line:
        if w['x0']-last>(26 if not txt else 8): break
        txt.append(w['text']); last=w['x1']
    if txt: out.append(dict(code=c['text'],name=' '.join(txt),x=round(c['x0']),y=round(c['top']),size=round(c['size'],1)))
json.dump(out,sys.stdout,ensure_ascii=False,indent=0)
