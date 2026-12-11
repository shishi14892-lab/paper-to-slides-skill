"""Verify a reusable four-stage handoff. Never uploads material."""
import sys,hashlib,json,re,zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
def read(f):return json.loads(Path(f).read_text('utf-8-sig'))
def sha(p):return hashlib.sha256(Path(p).read_bytes()).hexdigest()
def need(x,msg):
    if not x:raise ValueError(msg)
def norm(x):return re.sub(r'\s+','',x)
def check_stats(s,ev,i):
    from decimal import Decimal
    def nums(t):
        t=re.sub(r'(?<=\d),(?=\d{3}\b)','',t.replace('−','-'))
        return [Decimal(v) for v in re.findall(r'(?<![\d.])-?\d+(?:\.\d+)?',t)]
    refs=' '.join(ev[k]['quote'] for k in s['ids'])
    pool=nums(refs)
    derived=s.get('derivations',[])
    def computed(pair):
        return any(lo['x']==hi['x'] and lo['op']=='subtract' and hi['op']=='add' and [Decimal(str(lo['value'])),Decimal(str(hi['value']))]==pair for lo in derived for hi in derived)
    for field in s.get("visualFacts",[]):
        need(field["asset"] in s.get("figures",[])+s.get("tables",[]) and field.get("reviewed") is True and field["locator"].strip(),"check visual fact")
        obj=s
        for k in field["path"]:obj=obj[k]
        need(obj==field["expected"],f"page {i}: visual transcription changed")
        pool.extend(nums(str(obj)))
    if s.get("type")=="paired":
        for row in s["data"]["pairs"]:
            need(all(v in pool for v in nums(str(row[1:]))),"paired data missing from source")
    for obj in [s,s.get('left',{}),s.get('right',{}),s.get('data',{})]:
        for row in obj.get('rows',[])[1:]:
            for cell in row:
                if re.fullmatch(r'−?\d+(?:\.\d+)?%?\s*(?:至|–)\s*−?\d+(?:\.\d+)?%?',str(cell)):
                    pair=nums(cell)
                    need(len(pair)==2 and pair[0]<=pair[1] and (any(pool[j:j+2]==pair for j in range(len(pool)-1)) or computed(pair)),f'page {i}: interval needs a contiguous citation')
        for col in obj.get('columns',[]):
            for value in col:
                for n in re.findall(r'\d[\d,]*\s*(?=例|人次|名患者)',value):
                    need(Decimal(n.replace(',','')) in pool,f'page {i}: sample size missing')
    for fact in s.get('bindings',[]):
        need(fact['id'] in s['ids'],'unlinked fact')
        target=s
        for key in fact['path']:target=target[key]
        need(target==fact['expected'],f'page {i}: changed reviewed field {fact["path"]}')
        values=nums(fact['span'])
        need(norm(fact['span']) in norm(ev[fact['id']]['quote']) and values,f'page {i}: invalid evidence span')
        if fact.get('numeric'):
            need(all(v in values for v in nums(str(target))),f'page {i}: numeric field differs from source')
    if s.get('intervalPlot'):
        for label,mid,ci,*_ in s['rows'][1:]:
            parts=nums(ci)
            need(len(parts)==2 and parts[0]<=Decimal(mid)<=parts[1],f'page {i}: estimate outside interval')
            need(s['intervalPlot']['min']<=parts[0] and parts[1]<=s['intervalPlot']['max'],f'page {i}: clipped interval')

def validate_values(s,ev,i):
    from decimal import Decimal as D
    refs=' '.join(ev[k]['quote'] for k in s['ids'])
    refs=re.sub(r'(?<=\d) (?=\d{3}\b)','',refs)
    values={D(t) for t in re.findall(r'\d+(?:\.\d+)?',refs)}
    for c in s.get('derivations',[]):
        x,y,z=(D(str(c[k])) for k in ('x','y','value'))
        need(x in values and y in values,'operands not anchored')
        need(c['op'] in ['add','subtract'] and (x+y if c['op']=='add' else x-y)==z,'recompute derived value')
        values.add(z)
    for field in ['title','rows','data','left','right','lead','take','items','steps','notes','bridge']:
        if field not in s:continue
        def strings(v):
            if isinstance(v,str):yield v
            elif isinstance(v,list):
                for k in v:yield from strings(k)
            elif isinstance(v,dict):
                for k,t in v.items():
                    if k not in ('image','widths'):yield from strings(t)
        for t in strings(s[field]):
            for pair in re.finditer(r'(?<![A-Za-z0-9.])(\d+(?:\.\d+)?)\s*(?:和|至|与|、|到|–|~)\s*\d+(?:\.\d+)?\s*(?:%|个|秒|天|Hz|层|毫秒|年|σ|Mpc)',t):
                need(D(pair[1]) in values,f'page {i}: unanchored paired quantity {pair[1]}')
            for m in re.finditer(r'(?<![A-Za-z\d.])(\d+(?:\.\d+)?)\s*(万)?\s*(?=σ|Hz|kHz|毫秒|Mpc|千米|个百分点|个太阳质量|年|天|%|层|秒|至\s*\d)',t):
                v=D(m[1])*(10000 if m[2] else 1)
                need(v in values,f'page {i}: review quantity {m[0]} in {field}')
            if field=='rows':
                for v in re.findall(r'^\d+(?:\.\d+)?$|(?<=至 )\d+(?:\.\d+)?',t):
                    need(D(v) in values,f'page {i}: row value {v} not anchored')
def check(pdf,index,evidence,plan,out=None):
    import fitz
    ix=read(index);raw=read(evidence);a=read(plan)
    need(sha(pdf)==ix['sha256'],'stale figure index')
    ev={r['id']:r for r in raw}
    need(len(ev)==len(raw),'duplicate evidence id')
    with fitz.open(pdf) as doc:
        pages={}
        for k,e in ev.items():
            n=e['page']
            need(1<=n<=len(doc) and e['claim'].strip() and e['locator'].strip(),k)
            if n not in pages:pages[n]=norm(doc[n-1].get_text())
            need(norm(e['quote']) and norm(e['quote']) in pages[n],k+' recheck original quote')
    if a.get('coverImage'):
        cv=ix['items'][a['coverRef']]
        need(cv['status']=='reviewed' and sha(Path(plan).parent/a['coverImage'])==cv['sha256'],'unverified cover')
    slides=a['slides']
    need(len(slides)==a['count'] and sum(s['seconds'] for s in slides)<=a['seconds'],'length or duration')
    titles=set();elapsed=0;timeline=[];assets=set()
    for i,s in enumerate(slides,1):
        need(s['ids'] and set(s['ids'])<=set(ev),'unresolved evidence on page '+str(i))
        need(s['notes'].strip() and s['seconds']>0 and (i==len(slides) or s['bridge'].strip()),'speaker notes or transition')
        if a.get('quantitative_check'):
            validate_values(s,ev,i);check_stats(s,ev,i)
        title=norm(s['title'])
        need(title and title not in titles and title not in ['背景','方法','实验设计','结果','结论','谢谢'],'empty, duplicate or generic claim')
        titles.add(title)
        for k in s.get('figures',[])+s.get('tables',[]):
            item=ix['items'][k];f=Path(index).parent/item['file']
            need(item['status']=='reviewed' and sha(f)==item['sha256'],k+' not reviewed or changed')
            assets.add(k)
        for o in [s.get('left'),s.get('right'),s.get('data')]:
            if not o or 'image' not in o:continue
            f=Path(plan).parent/o['image']
            if s.get('type')=='overview' and o.get('sourceCrop'):
                c=o['sourceCrop']
                need(c.get('reviewed') is True and c['sha256']==sha(f) and c['page'] in [ev[k]['page'] for k in s['ids']],'unverified source image')
                with fitz.open(pdf) as original:
                    page=original[c['page']-1]; rect=fitz.Rect(c['bbox'])
                    need(page.rect.contains(rect) and not rect.is_empty and 0.5<=c['scale']<=5 and rect.width*rect.height*c['scale']**2<40000000,'source crop bounds')
                    img=page.get_pixmap(clip=rect,matrix=fitz.Matrix(c['scale'],c['scale']),alpha=False)
                    need(hashlib.sha256(img.tobytes('png')).hexdigest()==sha(f),'source crop differs from PDF')
                continue
            allowed=s.get('figures',[])+s.get('tables',[])
            if not any(sha(f)==ix['items'][k]['sha256'] for k in allowed):
                need(f.with_suffix('.json').is_file(),'untracked image or missing crop metadata')
                crop=read(f.with_suffix('.json'))
                need(crop['parent'] in allowed and crop['sha256']==sha(f) and len(crop['box'])==4,'untracked crop')
        timeline.append(dict(page=i,start=elapsed,end=elapsed+s['seconds'],ids=s['ids']))
        elapsed+=s['seconds']
    if out:
        root=Path(out);deck=root/'deck.pptx'
        with zipfile.ZipFile(deck) as z:
            need(z.testzip() is None,'bad zip')
            names=z.namelist()
            need(len([f for f in names if re.fullmatch(r'ppt/slides/slide\d+\.xml',f)])==len(slides),'slide count')
            for i,s in enumerate(slides,1):
                node=ET.fromstring(z.read(f'ppt/slides/slide{i}.xml'))
                texts=''.join(x.text or '' for x in node.iter() if x.tag.endswith('}t'))
                need(norm(s['title']) in norm(texts),'title mismatch '+str(i))
                need(not any(x.tag.endswith(('}transition','}timing','}gradFill')) for x in node.iter()),'effects on page '+str(i))
                note=ET.fromstring(z.read(f'ppt/notesSlides/notesSlide{i}.xml'))
                need(norm(s['notes']) in norm(''.join(note.itertext())),'notes mismatch '+str(i))
                for x in node.iter():
                    if x.tag.endswith('}rPr') and 'sz' in x.attrib:
                        need(float(x.get('sz'))>=1400,'small run '+str(i))
        report=dict(pages=len(slides),seconds=elapsed,deck_sha256=sha(deck),timeline=timeline,
                    inputs={Path(k).name:sha(k) for k in [pdf,index,evidence,plan]},assets=sorted(assets))
        (root/'stage-check.json').write_text(json.dumps(report,ensure_ascii=False,indent=2),'utf8')
    print('validated',len(ev),'anchors',len(slides),'slides',elapsed,'seconds')
if __name__=='__main__':check(*sys.argv[1:])