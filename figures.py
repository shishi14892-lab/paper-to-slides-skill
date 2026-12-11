"""Extract numbered figure and table candidates without uploading the document.
python figures.py PAPER.pdf OUT [regions.json] [--only fig-02 table-03]
JSON keyed by fig-02 or table-03: [physical_page,x0,y0,x1,y1] in PDF points.
Or {"page":2,"bbox":[...],"caption":"...","checked":true}. Set checked only
after visually verifying source, panel labels, axes, table edges and caption.
Null entries suppress false positives. Missing captions can be added manually.
"""
import hashlib,json,re,argparse,os
from pathlib import Path
import fitz

PAT=re.compile(r'^\s*(Figure|Fig\.?|Table|图|表)\s*([A-Z]?)(\d+)(?=[\s:：.、]|$)',re.I)
def digest(path):
    h=hashlib.sha256()
    with path.open('rb') as f:
        for chunk in iter(lambda:f.read(1048576),b''):h.update(chunk)
    return h.hexdigest()

def dump(obj,path):
    tmp=path.with_suffix('.json.part')
    tmp.write_text(json.dumps(obj,ensure_ascii=False,indent=2),'utf8')
    os.replace(tmp,path)

ROMAN=re.compile(r'^\s*(TABLE|FIG\.?|FIGURE)\s+([IVXLCDM]+)(?=[\s:：.、]|$)',re.I)
def roman_no(x):
    values=dict(I=1,V=5,X=10,L=50,C=100,D=500,M=1000)
    n=last=0
    for c in x.upper()[::-1]:
        v=values[c];n+=-v if v<last else v;last=max(last,v)
    return n
def detect(page):
    blocks=page.get_text('blocks')
    out=[]
    for b in blocks:
        if b[6]!=0:continue
        m=PAT.match(b[4])
        if not m:
            r=ROMAN.match(b[4])
            if r:
                kind='table' if r[1].lower()=='table' else 'fig'
                out.append((f'{kind}-{roman_no(r[2]):02d}',b))
            continue
        kind='table' if m[1].lower() in ('table','表') else 'fig'
        key=f'{kind}-{m[2].lower()}{int(m[3]):02d}'
        out.append((key,b))
    return out

def score_caption(c):
    text=c['caption']
    punct=bool(re.match(r'^\s*(?:Fig(?:ure)?\.?|Table|图|表)\s*(?:[A-Za-z]?\d+|[IVXLCDM]+)\s*[.:：、]',text,re.I))
    mention=bool(re.match(r'^\s*(?:Fig(?:ure)?\.?|Table)\s*\d+\s+(?:shows?|illustrates?|demonstrates?|presents?|summari[sz]es?|describes?|lists?|provides?|reports?)\b',text,re.I))
    return 3*punct-4*mention

def nearby(p,b,hints):
    x,y,r,z=b[:4];w=p.rect.width
    if not b[4].strip().lower().startswith(('table','表')):
        hits=[fitz.Rect(v['bbox']) for v in p.get_image_info()]
        hits=[a for a in hits if -1<=y-a.y1<=22 and a.width>.21*w and a.height>40 and min(a.x1,r)-max(a.x0,x)>min(r-x,a.width)*.45]
        if len(hits)==1 and p.rect.contains(hits[0]):return list(hits[0])
    elif hasattr(p,'cluster_drawings'):
        # Tight clusters of ruled cells below an upper caption. Keep adjacent table notes.
        boxes=sorted([a for a in p.cluster_drawings() if a.width>.28*w and abs(a.x0-x)<18 and a.y0>=z-2],key=lambda a:a.y0)
        if boxes and boxes[0].y0-z<13:
            g=fitz.Rect(boxes[0])
            for a in boxes[1:]:
                if a.y0-g.y1>16 or abs(a.x1-g.x1)>8:break
                g|=a
            if g.height>40:
                end=g.y1
                for t in sorted(p.get_text('blocks'),key=lambda v:v[1]):
                    if t[1]<end-1 or abs(t[0]-g.x0)>10:continue
                    if t[1]-end>10 or t[3]-g.y1>65 or re.match(r'https?://|doi:|Table |Fig',t[4],re.I):break
                    end=t[3]
                return list(fitz.Rect(x-2,y-2,max(g.x1,r)+2,end+2)&p.rect)
def estimate(p,b,hints):
    fitted=nearby(p,b,hints)
    if fitted:return fitted
    w,h=p.rect.width,p.rect.height
    x0,y0,x1,y1=b[:4]
    if x0>=w*.49:left,right=w*.49,w*.97
    elif x1<w*.51:left,right=.03*w,.5*w
    else:left,right=.03*w,.97*w
    blocks=[v for v in p.get_text('blocks') if v[6]==0 and v[0]<right-4 and v[2]>left+4]
    if y0<.17*h and b[4].lstrip().lower().startswith(('table','表')):
        lower=[v for v in blocks if v[1]>y1 and len(v[4])>140 and v[4].count(' ')>20]
        end=min([v[1]-3 for v in lower]+[min(h*.95,y1+.6*h)])
        if end>y1+15:return [left,y1+1,right,end]
    if hasattr(p,'cluster_drawings'):
        marks=[r for r in p.cluster_drawings() if r.width>25 and r.height>15 and left<=r.x0 and r.x1<=right and r.y1<=y0+2]
        cuts=[v[3] for v in blocks if v[3]<y0-2 and (len(v[4])>130 and v[4].count(' ')>=18 or v[3]<h*.06 and v[2]-v[0]>w*.55)]
        if marks:
            bottom=max(r.y1 for r in marks)
            above=max([z for z in cuts if z<bottom]+[.03*h])
            art=[r for r in marks if r.y1>above]
            if art and y0-bottom<.12*h:
                top=min(r.y0 for r in art)
                boundary=max([v[3] for v in blocks if v[3]<top and (v[3]<.055*h or len(v[4])>55)]+[above])
                return [left,max(boundary+1,top-.045*h),right,y0-1]
    top=max(0.035*h,y0-.39*h)
    for _,other in hints:
        if other[3]<y0 and other[2]>left and other[0]<right:
            top=max(top,other[3]+1)
    if y0-top<.06*h:return [left,y1+1,right,min(h,y1+.32*h)]
    return [left,top,right,y0-1]

def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('pdf',type=Path);ap.add_argument('out',type=Path)
    ap.add_argument('regions',type=Path,nargs='?');ap.add_argument('--only',nargs='+')
    ap.add_argument('--scale',type=float,default=3.5)
    a=ap.parse_args()
    if not .5<=a.scale<=6:raise ValueError('scale out of range')
    fixes=json.loads(a.regions.read_text('utf-8-sig')) if a.regions else {}
    a.out.mkdir(parents=True,exist_ok=True)
    idx=a.out/'index.json';sha=digest(a.pdf)
    data={'source':a.pdf.name,'sha256':sha,'coordinates':'physical page 1-based, upper-left PDF points','items':{},'unreadable_pages':[]}
    if a.only:
        data=json.loads(idx.read_text('utf8'))
        if data['sha256']!=sha:raise ValueError('source changed: start a new index')
    with fitz.open(a.pdf) as pdf:
        if pdf.needs_pass:raise ValueError('PDF protected')
        found={};blank=[]
        for p in pdf:
            if not p.get_text().strip():blank.append(p.number+1)
            hits=detect(p)
            for key,b in hits:
                found.setdefault(key,[]).append(dict(page=p.number+1,caption=' '.join(b[4].split()),caption_bbox=list(b[:4]),bbox=estimate(p,b,hits)))
        data['unreadable_pages']=blank
        for key in sorted(set(found)|set(fixes)):
            if a.only and key not in a.only:continue
            if not re.fullmatch(r'(fig|table)-[a-z]?\d+',key):raise ValueError('unsafe id')
            if key in fixes and fixes[key] is None:
                data['items'].pop(key,None);continue
            candidates=sorted(found.get(key,[]),key=score_caption,reverse=True)
            override=fixes.get(key,{})
            if isinstance(override,list):override=dict(page=override[0],bbox=override[1:])
            same=[c for c in candidates if c['page']==override.get('page',c['page'])]
            rec=dict(same[0]) if same else {}
            rec.update({k:v for k,v in override.items() if k in ('page','bbox','caption')})
            if not same and not override.get('caption'):raise ValueError(key+' needs caption')
            page=rec['page']
            if not 1<=page<=len(pdf):raise ValueError(key+' invalid page')
            p=pdf[page-1];clip=fitz.Rect(rec['bbox'])
            if clip.is_empty or not p.rect.contains(clip) or clip.width*clip.height*a.scale**2>40000000:raise ValueError(key+' invalid crop')
            if p.rotation:raise ValueError('normalize rotated pages before selecting coordinates')
            image=a.out/(key+'.png')
            pix=p.get_pixmap(matrix=fitz.Matrix(a.scale,a.scale),clip=clip,alpha=False)
            tmp=a.out/(key+'.part.png');pix.save(str(tmp));os.replace(tmp,image)
            rec.update(id=key,file=image.name,sha256=digest(image),pixels=[pix.width,pix.height],manual_box='bbox' in override,
                       status='reviewed' if override.get('checked') is True and 'bbox' in override else 'needs_review')
            if len(candidates)>1:rec['caption_candidates']=[{k:c[k] for k in ('page','caption','caption_bbox')} for c in candidates]
            data['items'][key]=rec;dump(data,idx)
        dump(data,idx)
    print('indexed',len(data['items']),'review required',sum(c['status']!='reviewed' for c in data['items'].values()))
if __name__=='__main__':main()
