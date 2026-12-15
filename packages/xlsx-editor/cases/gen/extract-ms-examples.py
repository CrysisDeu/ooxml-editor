# Reads Microsoft's Excel function pages (saved as pages/<last part of the link>.html, fetched from
# the links of https://support.microsoft.com/en-us/excel/excel-functions-alphabetical resolved
# against that address, a few seconds apart: the site throttles) and writes every example table
# with its formulas and printed results to examples2.json (ms-examples.raw.json here).
# funcs.json is ms-functions.json. Python 3 standard library only.
import re,html,json,os,sys
funcs=json.load(open('funcs.json'))
def txt(c):
    c=re.sub(r'<br\s*/?>|</p>\s*<p[^>]*>','\n',c)
    t=html.unescape(re.sub('<[^>]+>','',c))
    t=t.replace('\u00a0',' ').replace('\u200b','').replace('\u200e','').replace('“','"').replace('”','"').replace('’',"'").replace('‘',"'").replace('–','-').replace('−','-')
    return re.sub(r'[ \t\r]+',' ',t).strip()
def rows_of(t):
    out=[]
    for r in re.findall(r'<tr[^>]*>(.*?)</tr>',t,re.S):
        row=[]
        for m in re.finditer(r'<t([dh])([^>]*)>(.*?)</t[dh]>',r,re.S):
            row.append(txt(m.group(3)))
            cs=re.search(r'colspan="?(\d+)',m.group(2))
            if cs: row+=['']*(int(cs.group(1))-1)
        out.append(row)
    return out
PROSE=[r'[Tt]he result is "?(.+?)"?\.?$', r'[Tt]he result is "?(.+?)"?\.\s',r'[Rr]esult(?: is|:)\s*([^\s,;)]+(?: [AP]M)?)', r'\(([-#\w.$,%/: ]+)\)\s*$', r'returns? ([-#\w.$%/]+)\.?$']
def from_desc(d):
    for p in PROSE:
        m=re.search(p,d)
        if m: return m.group(1).rstrip('.')
    return None
out=[]
seen=set()
for f in funcs:
    if not f['href']: continue
    slug=f['href'].split('/')[-1]
    if slug in seen: continue
    seen.add(slug)
    p=f'pages/{slug}.html'
    if not os.path.exists(p): continue
    s=open(p).read()
    s=s[:s.find('Need more help?')] if 'Need more help?' in s else s
    m=re.search(r'<h[23][^>]*>\s*(?:<[^>]+>\s*)*Examples?\b',s)
    sec=s[m.start():] if m else s
    tabs=[rows_of(t) for t in re.findall(r'<table.*?</table>',sec,re.S)]
    names=[x['name'] for x in funcs if x['href'] and x['href'].split('/')[-1]==slug]
    pending=[]; last_formula=False; n=0
    for rw in tabs:
        if not rw: continue
        flat=[c for r in rw for c in r]
        if rw[0] and rw[0][0].lower() in ('argument','parameter','arguments') : continue
        has_f=any(re.match(r"'?=",c) for c in flat)
        if not has_f:
            if last_formula: pending=[]; last_formula=False
            pending=pending+rw; continue
        grid=pending+rw; base=len(pending)
        head=None; first=len(out)
        for i,r in enumerate(rw):
            low=[c.lower() for c in r]
            if 'formula' in low:
                fc=low.index('formula')
                rc=next((j for j,x in enumerate(low) if x.startswith('result')),None)
                dc=next((j for j,x in enumerate(low) if x.startswith('description')),None)
                head=(fc,rc,dc); continue
            fcol = head[0] if head else next((j for j,c in enumerate(r) if c.startswith('=')),None)
            if fcol is None or fcol>=len(r): continue
            cell=r[fcol]
            if not re.match(r"'?=",cell): continue
            desc=r[head[2]] if head and head[2] is not None and head[2]<len(r) else ''
            res=r[head[1]] if head and head[1] is not None and head[1]<len(r) else None
            src='result'
            formula=cell
            if cell.startswith("'="):
                formula=cell[1:]
                if res is not None and res.startswith('='): res=None
            if res is not None and res.startswith('='): res=None
            if res is None:
                res=from_desc(desc); src='description' if res is not None else 'none'
            if res is not None:
                res=res.strip()
                mm=re.match(r'^(#[A-Z/0!?]+[!?A]?|-?[$]?[\d,.]+%?|TRUE|FALSE)\s+([A-Z(].{8,})$',res)
                if mm: desc=(desc+' '+mm.group(2)).strip(); res=mm.group(1)
            n+=1
            out.append(dict(headed=head is not None,slug=slug,names=names,n=n,grid=grid,row=base+i+1,col=fcol+1,formula=formula,result=res,desc=desc,src=src,text_formula=cell.startswith("'=")))
        fc=[[o['row'],o['col']] for o in out[first:]]
        for o in out[first:]: o['fcells']=fc
        last_formula=True
json.dump(out,open('examples2.json','w'),indent=0,ensure_ascii=False)
import collections
print(len(out),'examples from',len(set(o['slug'] for o in out)),'pages of',len(seen),collections.Counter(o['src'] for o in out))
