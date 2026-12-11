"""Evidence discovery and talk rehearsal. All processing stays on the local machine."""
import sys,re,json,unicodedata
from pathlib import Path
from pptx.util import Pt
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn

def require(ok,msg):
    if not ok:raise ValueError(msg)

def norm(t):
    return re.sub(r'\s+','',unicodedata.normalize('NFKC',t)).casefold()

def index(file,target):
    import fitz
    cues={'question':r'问题|挑战|然而|难以|困难|challenge|difficult|however|problem|unclear',
          'method':r'方法|提出|构建|设计|propose|introduce|framework|we use|approach|define',
          'result':r'结果|发现|表明|降低|提高|improv|achiev|reduc|outperform|higher|lower|\d\s*%',
          'limit':r'局限|不足|尚未|假设|可能|限制|limit|remain|future|conjecture|hypothesi|may\b|only\b',
          'visual':r'^(?:表|图|Figure|Fig\.|Table)\s*\d+'}
    findings=[];unread=[]
    with fitz.open(file) as pdf:
        require(not pdf.needs_pass,'encrypted PDF')
        for n,page in enumerate(pdf,1):
            blocks=page.get_text('blocks')
            if not page.get_text().strip():unread.append(n)
            for b in blocks:
                if b[6]!=0:continue
                t=re.sub(r'(?<=[a-z])-\n(?=[a-z])','',b[4]).replace('\n',' ').strip()
                if re.match(r'^\[\d+\]\s',t):continue
                for sent in re.split(r'(?<=[。！？])|(?<=[.!?])\s+(?=[A-Z])',t):
                    tags=[k for k,v in cues.items() if re.search(v,sent,re.I)]
                    if tags and len(sent)>=8:
                        findings.append(dict(page=n,block=[round(v,1) for v in b[:4]],tags=tags,candidate=sent))
    Path(target).write_text(json.dumps(dict(scan_pages=unread,candidates=findings),ensure_ascii=False,indent=2),'utf8')
    print('candidate sentences',len(findings),'pages without text',unread)

def sequence(slides):
    order=['background','theory','prior','method','design','result','conclusion']
    coverage={k:[] for k in order}
    for i,s in enumerate(slides,1):
        for part in s.get('parts',[]):
            require(part in coverage,'unknown section '+part)
            coverage[part].append(i)
            if part=='prior':require(s.get('attribution','').strip(),'identify prior authors or source citations')
            if part=='design':
                for k in ['comparison','metric','conditions']:
                    require(s.get('experiment',{}).get(k,'').strip(),'design missing '+k)
            if part=='conclusion':require(s.get('limit','').strip(),'scope missing')
    require(all(coverage.values()),'missing sections '+str([k for k in order if not coverage[k]]))
    starts=[coverage[k][0] for k in order]
    require(starts==sorted(starts),'section order changed')
    return coverage

def audit(a):
    story=a['story'];slides=a['slides'];seen={};rows=[];seconds=0;flags=[]
    require(story['question'].strip() and story['answer'].strip(),'missing research question or answer')
    roles=set()
    require(slides and slides[0]['role'] in ('cover','question'),'open with the question or cover')
    for i,s in enumerate(slides,1):
        key=s['id'];role=s['role'];parents=s.get('uses',[])
        require(key and key not in seen,'duplicate slide id')
        require(all(k in seen for k in parents),f'{key}: missing or forward reference')
        require(s['evidence'] and s['notes'].strip(),f'{key}: no evidence or notes')
        if role in ('result','answer'):
            require(parents,f'{key}: unexplained conclusion')
        ancestors={seen[k][0] for k in parents}
        for k in parents:ancestors.update(seen[k][1])
        if role=='result' and not any(e.get('quote','').strip() and e.get('locator','').strip() for e in s['evidence']):raise ValueError('result lacks a source anchor')
        if role=='answer':
            require('result' in ancestors and s.get('limit','').strip(),f'{key}: missing result or scope')
        if role=='result' and story.get('empirical'):
            require('method' in ancestors,f'{key}: missing comparison design')
        if i<len(slides):
            require(s.get('bridge','').strip(),f'{key}: no transition')
        if i==len(slides):require(role=='answer','end on the bounded answer')
        if any(norm(s['title'])==norm(t['title']) for t in slides[:i-1]):flags.append([key,'repeated title'])
        for qa in s.get('qa',[]):
            require(qa['ask'].strip() and qa['reply'].strip() and isinstance(qa['ref'],int) and 0<=qa['ref']<len(s['evidence']),f'{key}: invalid backup reference')
        speech=s['notes']+s.get('bridge','')
        if norm(s['notes']) in norm(s['title']+''.join(s.get('fields',{}).values())):flags.append([key,'notes repeat slide'])
        units=len(re.findall(r'[\u3400-\u9fff]|[a-zA-Z]+|\d+(?:\.\d+)?',speech))
        rate=round(60*units/max(1,s['seconds']))
        if rate<story.get('min_rate',90):flags.append([key,'check pauses or add explanation',rate])
        if rate>story.get('max_rate',250):flags.append([key,'rehearse or shorten',rate])
        if role=='answer' and norm(story['answer']) not in norm(s['title']+speech):flags.append([key,'check final answer wording'])
        rows.append(dict(id=key,role=role,start=seconds,end=seconds+s['seconds'],title=s['title'],
             uses=parents,rate=rate,speaker=speech,sources=[[e['page'],e['locator']] for e in s['evidence']]))
        seconds+=s['seconds'];seen[key]=(role,ancestors);roles.add(role)
    require({'question','result','answer'}<=roles,'missing narrative role')
    require('question' in seen[slides[-1]['id']][1],'answer not linked to question')
    require(seconds<=a['budget_seconds'],'talk too long')
    return dict(coverage=sequence(slides) if story.get('research_order') else {},question=story['question'],answer=story['answer'],seconds=seconds,timeline=rows,warnings=flags)

def style(slide,cfg):
    from pptx.enum.text import MSO_AUTO_SIZE,MSO_ANCHOR,PP_ALIGN
    def apply(frame,pt,cell=False):
        frame.word_wrap=True
        frame.auto_size=MSO_AUTO_SIZE.NONE
        for p in frame.paragraphs:
            p.line_spacing=1.12
            p.space_after=Pt(0 if cell else cfg.get('gap',6))
            if cell:p.alignment=PP_ALIGN.CENTER
            for run in p.runs:
                run.font.size=Pt(pt)
                if cfg.get('latin'):run.font.name=cfg['latin']
                r=run._r.get_or_add_rPr()
                r.set('lang','zh-CN')
                ea=r.find(qn('a:ea'))
                if ea is None:
                    ea=OxmlElement('a:ea');r.append(ea)
                ea.set('typeface',cfg['font'])
    for obj in slide.shapes:
        if obj.has_table:
            for cell in obj.table.iter_cells():
                cell.vertical_anchor=MSO_ANCHOR.MIDDLE
                apply(cell.text_frame,cfg.get('table',16),True)
        elif obj.has_text_frame and obj.text.strip():
            if cfg.get('middle') and obj.shape_id!=slide.shapes.title.shape_id:
                obj.text_frame.vertical_anchor=MSO_ANCHOR.MIDDLE
            apply(obj.text_frame,cfg.get('title',30) if obj.shape_id==slide.shapes.title.shape_id else cfg.get('body',21))

def check_lines(page):
    flags=[]
    for b in page.get_text('dict',flags=0)['blocks']:
        for line in b.get('lines',[]):
            t=''.join(s['text'] for s in line['spans']).strip()
            if not t:continue
            if t[0] in '，。；：？！、）】》”％' or t[-1] in '（【《“':
                flags.append(['punctuation on wrong edge',t])
            if '\ufffd' in t or '□' in t:flags.append(['check missing glyph',t])
    return flags

if __name__=='__main__':
    op,file,target=sys.argv[1:]
    if op=='index':index(file,target)
    elif op=='audit':
        data=audit(json.loads(Path(file).read_text('utf-8-sig')))
        Path(target).write_text(json.dumps(data,ensure_ascii=False,indent=2),'utf8')
        print(data['warnings'])
    else:raise SystemExit('index PDF candidates.json | audit plan.json talk.json')