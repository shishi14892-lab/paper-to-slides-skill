"""Second pass. Report unanchored numbers, arithmetic errors and missing result fields."""
from decimal import Decimal as D
import re,sys,json
from pathlib import Path
from deck import read,write,require,digest,Presentation
number=r'[-+]?\d+(?:\.\d+)?(?:[Ee][+-]?\d+)?'
def numbers(s):
    return set(map(D,re.findall(number,s.replace('−','-').replace('，',' '))))
def calculate(c,quotes):
    x,y=map(lambda k:D(str(c[k])),('x','y'))
    require({x,y}<=numbers(quotes),'operands not found in excerpts')
    op=c['op']
    if op=='difference':z=x-y
    elif op=='ratio':z=x/y
    elif op=='change_percent':z=(x-y)*100/y
    else: raise ValueError('unknown calculation')
    require(z.quantize(D(1).scaleb(-c['digits']))==D(str(c['value'])),'rounding or calculation error')
    require(c['unit'].strip() and c['basis'].strip(),'name unit and comparison')
    return D(str(c['value']))
def review(out):
    a=read(out/'audit.json')
    require(a['deck_sha256']==digest(out/'deck.pptx'),'stale slide audit')
    rows=read(out/'evidence.json')
    slides=Presentation(str(out/'deck.pptx')).slides
    require(len(rows)==len(slides),'map length')
    flags=[]
    for row,slide in zip(rows,slides):
        refs=row['evidence']
        for e in refs:
            require(digest(e['source'])==e['sha256'],'source changed')
        quotes='\n'.join(e['quote'] for e in refs)
        backed=numbers(quotes)|{calculate(c,quotes) for c in row.get('calculations',[])}
        text=[row['notes'],row.get('bridge','')]+[q['reply'] for q in row.get('qa',[])]
        for shape in slide.shapes:
            if shape.name=='folio':
                require(shape.text.strip()==f"{row['page']:02}",'folio mismatch')
                continue
            if shape.name=='ordinal' and shape.text in ('1','2','3'):continue
            if shape.name=='source' and shape.text==row.get('design',{}).get('source'):
                continue
            if shape.has_text_frame:text.append(shape.text)
            if shape.has_table:
                text.extend(c.text for c in shape.table.iter_cells())
        for line in '\n'.join(text).splitlines():
            missing=numbers(line)-backed
            if missing:flags.append([row['page'],'verify number or reference',line,sorted(map(str,missing))])
            for u in re.findall(r'(?<=\d)\s*(?:%|‰|ms|kg|mm|μm|mg|mL|Hz|°C|s\b)',line):
                if u.strip() not in quotes and not any(c['unit']==u.strip() for c in row.get('calculations',[])):
                    flags.append([row['page'],'check unit',line])
    write(out/'review.json',flags)
    print('Review each flag including page and figure numbers:',flags)
def contract(case,result):
    require('case_id' in case and case['case_id']==result.get('case_id'),'wrong case_id')
    c=case['output_contract']
    if isinstance(c,dict):
        keys=c.get('required',c.get('required_fields',c.get('fields',c.get('properties',c))))
    else:keys=c
    if isinstance(keys,dict):keys=list(keys)
    require(isinstance(keys,list) and keys,'inspect contract manually')
    for k in keys:
        if isinstance(k,dict):k=k.get('name',k.get('key'))
        require(isinstance(k,str) and k in result,'missing or unsupported field '+str(k))
    if isinstance(c,dict) and c.get('type')=='object' and 'properties' in c:
        try:import jsonschema
        except ImportError:print('No jsonschema: manually verify types and nested fields')
        else:jsonschema.validate(result,c)
    print('case_id and listed fields present; compare meaning and artifacts manually')
if __name__=='__main__':
    if len(sys.argv)==2:review(Path(sys.argv[1]))
    else:contract(read(sys.argv[1]),read(sys.argv[2]))