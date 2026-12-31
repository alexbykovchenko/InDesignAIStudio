import re

def clean(s):
    return re.sub(r'\*\*|__', '', s).strip()

def parse_article(text, title='', quotes=''):
    rows=[]; extracted=[]; subtitle=''; waiting=False
    for raw in text.splitlines():
        s=raw.strip()
        if not s: continue
        if re.fullmatch(r'(?:\*\*)?ЦИТАТА\s*\d*[:.]?(?:\*\*)?',s,re.I):
            waiting=True; continue
        if waiting:
            extracted.append(clean(s)); waiting=False; continue
        if s.startswith('# '):
            if not title: title=clean(s[2:])
            continue
        if re.match(r'^#{2,6}\s',s): rows.append({'kind':'sub','text':clean(s.lstrip('#'))}); continue
        if not rows and not subtitle and s.startswith('**') and s.endswith('**'):
            subtitle=clean(s); continue
        if s.startswith('> '): extracted.append(clean(s[2:])); continue
        rows.append({'kind':'body','text':clean(s)})
    for q in quotes.splitlines():
        q=clean(q)
        if q and q not in extracted: extracted.append(q)
    return {'title':title or 'Без заголовка','subtitle':subtitle,'rows':rows,'quotes':extracted}

def split_rows(rows,n):
    if n==1:return [rows]
    if len(rows)<2:return [rows,[]]
    candidates=[i for i in range(1,len(rows)) if rows[i-1]['kind']!='sub'] or [1]
    total=sum(len(r['text']) for r in rows)
    i=min(candidates,key=lambda i:abs(sum(len(r['text']) for r in rows[:i])-total/2))
    return [rows[:i],rows[i:]]
