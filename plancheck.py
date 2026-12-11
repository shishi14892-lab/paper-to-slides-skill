"""Rank actual template slots by usable area. Record evidence checkpoints locally."""
from pathlib import Path
import sys,json,unicodedata
from pptx.enum.shapes import PP_PLACEHOLDER as PH
from deck import read,write,require,digest,Presentation

def units(text):
    return sum(2 if unicodedata.east_asian_width(c) in 'WF' else 1 for c in text)

def rank(pr,s):
    v=s.get('visual')
    text=list(s.get('fields',{}).values())
    if len(text)>1:return []
    options=[]
    for i,l in enumerate(pr.slide_layouts):
        titles=[];slots=[]
        for ph in l.placeholders:
            t=ph.placeholder_format.type
            if not ph.width or not ph.height:continue
            if t in (PH.TITLE,PH.CENTER_TITLE):titles.append(ph)
            if t in (PH.BODY,PH.OBJECT,PH.PICTURE):slots.append(ph)
        if len(titles)!=1 or len(slots)<len(text)+int(bool(v)): continue
        for image in slots if v else [None]:
            for body in slots if text else [None]:
                if body is not None and (body is image or body.placeholder_format.type==PH.PICTURE):continue
                score=0
                opt=dict(layout=i,name=l.name)
                if body is not None:
                    opt['fields']={str(body.placeholder_format.idx):text[0]}
                    width=max(1,body.width.pt-32)
                    lines=sum(max(1,-(-units(t)*11//width)) for t in text[0].splitlines())
                    score+=min(1,body.height.pt/(lines*28))*2
                if image is not None:
                    opt['visual_idx']=image.placeholder_format.idx
                    if 'crop' in v:
                        x,y,r,b=v['crop']['box'];aspect=(r-x)/(b-y)
                    elif 'table' in v:aspect=len(v['table'][0])/len(v['table'])*1.7
                    else:
                        from PIL import Image
                        with Image.open(v['image']) as im:aspect=im.width/im.height
                    w=min(image.width.pt,image.height.pt*aspect)
                    score+=4*w*w/aspect/(pr.slide_width.pt*pr.slide_height.pt)
                score-=0.1*(len(slots)-len(text)-int(bool(v)))
                opt['fit']=round(score,4)
                options.append(opt)
    return sorted(options,key=lambda a:-a['fit'])[:3]

def checkpoint(plan,path):
    a=read(plan);pr=Presentation(a['template'])
    meta={'template':digest(a['template']),'sources':{},'pages':[]}
    for n,s in enumerate(a['slides'],1):
        for e in s['evidence']:
            source=e['source']
            if source not in meta['sources']:meta['sources'][source]=digest(source)
        meta['pages'].append(dict(page=n,title=s['title'],options=rank(pr,s)))
    if path.exists():
        previous=read(path)
        require(previous['template']==meta['template'] and previous['sources']==meta['sources'],
                'source or template changed; recheck affected pages and create a new snapshot')
    write(path,meta)
    for item in meta['pages']:print(item['page'],[(o['layout'],o['name'],o['fit']) for o in item['options']])
if __name__=='__main__':checkpoint(sys.argv[1],Path(sys.argv[2]))