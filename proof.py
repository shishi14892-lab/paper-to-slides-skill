"""Local-only PDF table, crop and rendered layout checks. Coordinates in PDF points."""
from pathlib import Path
import re, unicodedata, json, sys

def clean(t):
    return re.sub(r'\s+','',unicodedata.normalize('NFKC',str(t))).replace('−','-')

def need(ok,reason):
    if not ok:
        raise ValueError(reason)

def grid(v,refs):
    import fitz
    g=v['grid']
    ref=refs[g['ref']]
    xs,ys=g['x'],g['y']
    data=v['table']
    need(len(xs)==len(data[0])+1 and len(ys)==len(data),'x edges and one y band per row')
    need(all(a<b for a,b in zip(xs,xs[1:])),'column edges out of order')
    with fitz.open(ref['source']) as pdf:
        p=pdf[ref['page']-1]
        words=p.get_text('words')
        checks=[]
        for r,(top,bottom) in enumerate(ys):
            for c,(left,right) in enumerate(zip(xs,xs[1:])):
                if r==c==0:continue
                rect=[left,top,right,bottom]
                need(p.rect.contains(fitz.Rect(rect)) and top<bottom,'invalid source box')
                hits=[w for w in words if left<=(w[0]+w[2])/2<right and top<=(w[1]+w[3])/2<bottom]
                got=' '.join(w[4] for w in sorted(hits,key=lambda w:(round(w[1]/4),w[0])))
                need(got and clean(got)==clean(data[r][c]),f'cell [{r},{c}] on source p.{ref["page"]}: {got!r} vs {data[r][c]!r}')
                checks.append(dict(row=r,column=c,box=rect,text=got))
    return checks

def crop(ref,rect,path):
    import fitz
    with fitz.open(ref['source']) as pdf:
        p=pdf[ref['page']-1]
        area=fitz.Rect(rect)
        need(not area.is_empty and p.rect.contains(area),'invalid crop')
        for word in p.get_text('words'):
            b=fitz.Rect(word[:4])
            inter=b & area
            if inter.width>1 and inter.height>1 and not (area+(-1,-1,1,1)).contains(b):
                raise ValueError('crop cuts text near '+str(tuple(round(t) for t in word[:4])))
        p.get_pixmap(matrix=fitz.Matrix(3,3),clip=area,alpha=False).save(str(path))

def layout(p,sl,pr,row):
    import fitz
    from collections import Counter
    sx,sy=p.rect.width/pr.slide_width,p.rect.height/pr.slide_height
    boxes=[];flags=[]
    for s in sl.shapes:
        if not(s.has_table or s.shape_type==13 or (s.has_text_frame and s.text.strip())):continue
        if None in (s.left,s.top,s.width,s.height):continue
        box=fitz.Rect(s.left*sx,s.top*sy,(s.left+s.width)*sx,(s.top+s.height)*sy)
        for name,b in boxes:
            inter=b & box
            if inter.width*inter.height>0.05*min(b.width*b.height,box.width*box.height):
                flags.append(['possible overlap',name,s.name])
        boxes.append((s.name,box))
        if s.has_text_frame:
            text=clean(p.get_text(clip=box+(-3,-3,3,3)))
            if any(clean(line) not in text for line in s.text.splitlines()):
                flags.append(['text missing inside slot',s.name])
        if s.has_table:
            for i,r in enumerate(s.table.rows):
                for j,cell in enumerate(r.cells):
                    x=box.x0+sum(s.table.columns[k].width for k in range(j))*sx
                    y=box.y0+sum(s.table.rows[k].height for k in range(i))*sy
                    area=fitz.Rect(x-2,y-2,x+s.table.columns[j].width*sx+2,y+r.height*sy+2)
                    if clean(cell.text) not in clean(p.get_text(clip=area)):
                        flags.append(['table cell clipped or displaced',i,j])
    return flags

def inspect(file,page):
    import fitz
    with fitz.open(file) as doc:
        p=doc[int(page)-1]
        for w in p.get_text('words'):
            print(*[round(v,1) for v in w[:4]],w[4])

if __name__=='__main__':
    inspect(*sys.argv[1:])