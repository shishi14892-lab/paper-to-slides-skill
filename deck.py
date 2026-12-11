"""Build and audit evidence-linked slides. Python 3.9+, python-pptx 1.0.2."""
from pathlib import Path
import json, sys, hashlib, re, shutil, subprocess, tempfile
import proof,story
import pptx
from pptx import Presentation
from pptx.util import Pt
from pptx.enum.shapes import PP_PLACEHOLDER as PH
from PIL import Image

def digest(p):
    return hashlib.sha256(Path(p).read_bytes()).hexdigest()

def read(p):
    return json.loads(Path(p).read_text(encoding='utf-8-sig'))

def write(p,x):
    p.write_text(json.dumps(x,ensure_ascii=False,indent=2),encoding='utf8')

def require(ok,msg):
    if not ok:
        raise ValueError(msg)

def inventory(pr):
    for n,layout in enumerate(pr.slide_layouts):
        print(n,layout.name,[(p.placeholder_format.idx,p.name,
           [round(v/914400,2) for v in (p.left,p.top,p.width,p.height)])
           for p in layout.placeholders if None not in (p.left,p.top,p.width,p.height)])

def norm(x):
    return re.sub(r'\s+','',x).casefold()

def extract(src,page):
    if src.suffix.lower()=='.pdf':
        try:
            import fitz
            with fitz.open(src) as pdf:
                return pdf[page-1].get_text()
        except ImportError:
            from pypdf import PdfReader
            return PdfReader(src).pages[page-1].extract_text()
    if src.suffix.lower() in ('.txt','.md','.csv','.json'):
        return src.read_text(encoding='utf-8-sig').split('\f')[page-1]
    raise ValueError('Use a manually inspected locator for nontext sources')

def build(plan,out):
    a=read(plan)
    out.mkdir(parents=True,exist_ok=True)
    if 'story' in a:write(out/'talk.json',story.audit(a))
    t=Path(a['template'])
    pr=Presentation(str(t))
    slides=a['slides']
    if a.get('academic'):
        import academic
        require(abs(pr.slide_width/pr.slide_height-16/9)<.005 and abs(pr.slide_height/914400-7.5)<.01,'requires 13.333 x 7.5 in widescreen')
    require(len(slides)==a['count']>0,'case slide count')
    require(0<sum(s['seconds'] for s in slides)<=a['budget_seconds'],'time budget')
    require(a['audience'].strip(),'audience')
    require(t.resolve()!=(out/'deck.pptx').resolve(),'do not overwrite template')
    if len(pr.slides):
        require(a.get('replace_examples') is True,'inspect sample slides first; never discard a required starting deck')
        for node in list(pr.slides._sldIdLst):
            pr.part.drop_rel(node.rId)
            pr.slides._sldIdLst.remove(node)
    rows=[]
    for n,s in enumerate(slides,1):
        require(s['title'].strip() and s['notes'].strip() and s['seconds']>0 and s['evidence'],f'page {n} incomplete')
        refs=[]
        for e in s['evidence']:
            src=Path(e['source'])
            require(e['locator'].strip() and e['page']>=1 and e['quote'].strip(),'missing anchor')
            if e.get('visual_check'):
                require(len(e['visual_check'])>=8,'describe what was inspected')
                mode='manual-only'
            else:
                require(norm(e['quote']) in norm(extract(src,e['page'])),f"page {n}: quote mismatch {src.name}")
                mode='literal-match'
            refs.append(dict(e,sha256=digest(src),check=mode))
        citation=' | '.join(f"{Path(e['source']).name} p.{e['page']} {e['locator']}" for e in refs)
        slide=pr.slides.add_slide(pr.slide_layouts[s['layout']])
        title=slide.shapes.title
        require(title is not None,'choose a title layout')
        title.text=s['title']
        used={title.placeholder_format.idx}
        for k,text in s.get('fields',{}).items():
            idx=int(k)
            require(idx not in used,'duplicate title')
            box=slide.placeholders[idx]
            box.text=text
            used.add(idx)
        if 'visual' in s:
            v=s['visual']
            idx=v['idx']
            require(idx not in used,'reserve a separate slot')
            b=slide.placeholders[idx]
            x,y,w,h=b.left,b.top,b.width,b.height
            require(b.placeholder_format.type in (PH.OBJECT,PH.PICTURE,PH.BODY),'invalid visual slot')
            b._element.getparent().remove(b._element)
            if 'table' in v:
                data=v['table']
                if 'grid' in v:
                    v['cell_checks']=proof.grid(v,refs)
                require(all(len(row)==len(data[0]) for row in data),'ragged table')
                tb=slide.shapes.add_table(len(data),len(data[0]),x,y,w,h).table
                for r,row in enumerate(data):
                    for c,value in enumerate(row):
                        tb.cell(r,c).text=str(value)
                        for p in tb.cell(r,c).text_frame.paragraphs:
                            p.font.size=Pt(v.get('pt',16))
            else:
                if 'crop' in v:
                    crop=v['crop']
                    v['image']=str(Path.cwd()/f'panel-{n:02}.png')
                    proof.crop(refs[crop['ref']],crop['box'],v['image'])
                with Image.open(v['image']) as im:
                    scale=min(w/im.width,h/im.height)
                    iw,ih=int(im.width*scale),int(im.height*scale)
                pic=slide.shapes.add_picture(v['image'],x+(w-iw)//2,y+(h-ih)//2,iw,ih)
                pic.name=v['caption']
        if a.get('academic'):academic.apply(slide,s,n,a)
        elif a.get('zh_style'):story.style(slide,a['zh_style'])
        notes=s['notes']+s.get('bridge','')+'\n'+citation+'\n'+s.get('limit','')
        for qa in s.get('qa',[]):
            ref=refs[qa['ref']]
            notes+=f"\n备答｜{qa['ask']}\n{qa['reply']}（{Path(ref['source']).name} p.{ref['page']} {ref['locator']}）"
        slide.notes_slide.notes_text_frame.text=notes
        rows.append(dict(s,page=n,evidence=refs,layout_name=slide.slide_layout.name))
        write(out/'evidence.json',rows)
    file=out/'deck.pptx'
    pr.save(file)
    reopened=Presentation(str(file))
    require(len(reopened.slides)==len(rows),'slide round trip')
    warnings=[]
    for i,(sl,row) in enumerate(zip(reopened.slides,rows),1):
        require(sl.shapes.title.text==row['title'] and row['notes'] in sl.notes_slide.notes_text_frame.text,'notes/title lost')
        for qa in row.get('qa',[]):
            require(qa['reply'] in sl.notes_slide.notes_text_frame.text,'backup notes lost')
        for obj in sl.shapes:
            if None in (obj.left,obj.top,obj.width,obj.height): continue
            if min(obj.left,obj.top)<-1000 or obj.left+obj.width>pr.slide_width+1000 or obj.top+obj.height>pr.slide_height+1000:
                warnings.append([i,obj.name,'outside canvas'])
    write(out/'audit.json',dict(template_sha256=digest(t),deck_sha256=digest(file),python_pptx=pptx.__version__,
      warnings=warnings,seconds=sum(s['seconds'] for s in rows),preview='unchecked',changes=a.get('changes',[])))
    print(file,warnings)

def repair(plan,out):
    a=read(plan)
    audit=read(out/'audit.json')
    require(audit['deck_sha256']==digest(out/'deck.pptx') and audit.get('pdf_sha256')==digest(out/'deck.pdf'),'stale audit')
    pages=sorted({w[0] for w in audit['warnings']})
    require(pages,'no warnings')
    for i in pages:
        s=a['slides'][i-1]
        alt=s.pop('fallback',None)
        require(alt and set(alt)<={'layout','fields','title','visual_idx'},'prepare reviewed fallback for page '+str(i))
        if 'visual_idx' in alt:s['visual']['idx']=alt.pop('visual_idx')
        s.update(alt)
    a.setdefault('changes',[]).append(dict(pages=pages,reason=audit['warnings']))
    target=out.parent/(out.name+'-revised')
    target.mkdir(exist_ok=False)
    write(target/'plan.json',a)
    build(target/'plan.json',target)

def render(out):
    exe=shutil.which('libreoffice') or shutil.which('soffice')
    require(exe,'LibreOffice unavailable')
    with tempfile.TemporaryDirectory() as tmp:
        work=Path(tmp)
        subprocess.run([exe,'-env:UserInstallation='+(work/'profile').as_uri(),'--headless','--convert-to','pdf',
            '--outdir',str(work),str(out/'deck.pptx')],check=True,timeout=110)
        shutil.copyfile(work/'deck.pdf',out/'deck.pdf')
    check(out)

def check(out):
    import fitz
    audit=read(out/'audit.json')
    require(audit['deck_sha256']==digest(out/'deck.pptx'),'deck changed; rebuild audit')
    rows=read(out/'evidence.json')
    pr=Presentation(str(out/'deck.pptx'))
    audit['warnings']=[w for w in audit['warnings'] if w[-1]=='outside canvas']
    with fitz.open(out/'deck.pdf') as pdf:
        require(len(pdf)==len(rows),'PDF count mismatch')
        for i,(p,row) in enumerate(zip(pdf,rows),1):
            audit['warnings'].extend([[i,*w] for w in story.check_lines(p)])
            content=norm(p.get_text())
            audit['warnings'].extend([[i,*w] for w in proof.layout(p,pr.slides[i-1],pr,row)])
            for field in [row['title'],*row.get('fields',{}).values()]:
                if any(norm(line) not in content for line in field.splitlines()):
                    audit['warnings'].append([i,'check missing text or font encoding',field])
            p.get_pixmap(matrix=fitz.Matrix(1.4,1.4)).save(str(out/f'page-{i:02}.png'))
    audit.update(preview='rendered; visual review required',pdf_sha256=digest(out/'deck.pdf'))
    write(out/'audit.json',audit)
    print(audit['warnings'])

if __name__=='__main__':
    op,*args=sys.argv[1:]
    if op=='inspect': inventory(Presentation(args[0]))
    elif op=='build': build(Path(args[0]),Path(args[1]))
    elif op=='repair': repair(Path(args[0]),Path(args[1]))
    elif op=='render': render(Path(args[0]).resolve())
    elif op=='check': check(Path(args[0]))
    else: raise SystemExit('inspect TEMPLATE | build PLAN OUT | render OUT | check OUT')