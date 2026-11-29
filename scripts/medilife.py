import re,sys,json
def parse(path):
    L=open(path,encoding='utf-8').read().split('\n')
    out=[];emirate=None;inh=False;cur=None;idx=0
    def flush():
        nonlocal cur
        if cur:
            t=' | '.join(cur['lines'])
            m=re.match(r'^(\d+)\s*(?:\|\s*)?(.*)$',t); body=m.group(2)
            ph=re.search(r'(\+971[\d ]+?)(?= [a-z0-9\-]+\.[a-z]|\s—|\s+Map)',body)
            web=re.search(r'\s([a-z0-9\-]+(?:\.[a-z0-9\-]+)*\.(?:ae|com|net|org|care|health|co|info|me|gov\.ae|med))\s+Map',body)
            st='Existing customer' if 'Existing customer' in body else ('Check' if 'Check' in body else 'Potential new client')
            parts=[p for p in body.split(' | ') if p]
            name=parts[0] if parts else ''
            name=re.split(r'\s(\+971|—)\s?',name)[0].strip()
            name=re.sub(r'\s+Map.*$','',name)
            br=re.search(r'(\d+) branches',body)
            out.append(dict(company=name,phone=ph.group(1).strip() if ph else None,website=web.group(1) if web else None,emirate=emirate,branches=int(br.group(1)) if br else None,medilife_status=st,raw=body[:200]))
        cur=None
    for l in L:
        m=re.match(r'^(.+?) [\d,]+ potential new · \d+ existing customers',l)
        if m: flush(); emirate=m.group(1); inh=False; continue
        if l.startswith('Hospitals ') and ' new · ' in l: flush(); inh=True; idx=0; continue
        if (l.startswith('Clinics & Medical') or l.startswith('Pharmacies ')) and ' new · ' in l: flush(); inh=False; continue
        if not inh: continue
        if l.startswith('UAE Healthcare Prospects') or l.startswith('Prepared for') or l.startswith('# Name') or not l.strip(): continue
        mm=re.match(r'^(\d+)(\s|$)',l)
        if mm and int(mm.group(1))==idx+1 and not re.match(r'^\d+ branches',l): flush(); idx+=1; cur={'lines':[l.strip()]}
        elif cur: cur['lines'].append(l.strip())
    flush(); return out
if __name__=='__main__':
    o=parse(sys.argv[1]); print(len(o))
    import collections; print(collections.Counter(x['emirate'] for x in o)); print(collections.Counter(x['medilife_status'] for x in o))
    for x in o[:8]+o[100:105]: print({k:x[k] for k in ['company','phone','website','emirate','branches']})
    print(sum(1 for x in o if not x['phone']), sum(1 for x in o if not x['website']))
