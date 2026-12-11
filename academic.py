"""Opt-in 16:9 editorial layout. Use only when the task permits changing presentation style."""
from pptx.util import Inches as I,Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR,PP_ALIGN,MSO_AUTO_SIZE
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn
from PIL import Image
ink='102D42';teal='006D67';paper='FAFAF6';muted='425D70';pale='ACDFD4'
rgb=RGBColor.from_string

def move(o,x,y,w,h):
    o.left,o.top,o.width,o.height=map(I,(x,y,w,h))

def apply(sl,s,n,a):
    cfg=a['academic']
    if cfg.get('allow_relayout') is not True:raise ValueError('preserve the required template')
    style=s['design'];kind=style['kind']
    dark=kind=='cover'
    bg=sl.background.fill;bg.solid();bg.fore_color.rgb=rgb(ink if dark else paper)
    main='FFFFFF' if dark else ink
    accent=pale if dark else teal
    sub='C9DBE3' if dark else muted
    font=cfg['font']
    def format_frame(frame,size,color,bold=False,align=PP_ALIGN.LEFT):
        frame.word_wrap=True;frame.auto_size=MSO_AUTO_SIZE.NONE
        frame.margin_left=frame.margin_right=frame.margin_top=frame.margin_bottom=0
        frame.vertical_anchor=MSO_ANCHOR.MIDDLE
        for p in frame.paragraphs:
            p.alignment=align;p.space_before=Pt(0);p.space_after=Pt(0);p.line_spacing=1.0
            pp=p._p.get_or_add_pPr()
            pp.set('marL','0');pp.set('indent','0')
            for ch in list(pp):
                if ch.tag.rsplit('}',1)[-1].startswith('bu'):pp.remove(ch)
            pp.insert_element_before(OxmlElement('a:buNone'),'a:tabLst','a:defRPr','a:extLst')
            for r in p.runs:
                f=r.font;f.name=cfg.get('latin','Arial');f.size=Pt(size);f.bold=bold;f.color.rgb=rgb(color)
                rp=r._r.get_or_add_rPr();rp.set('lang','zh-CN')
                ea=rp.find(qn('a:ea'))
                if ea is None:ea=OxmlElement('a:ea');rp.append(ea)
                ea.set('typeface',font)
    def label(name,t,x,y,w,h,pt,c,b=False,align=PP_ALIGN.LEFT):
        obj=sl.shapes.add_textbox(I(x),I(y),I(w),I(h));obj.name=name;obj.text=t
        format_frame(obj.text_frame,pt,c,b,align)
    def rule(x,y,w,c):
        line=sl.shapes.add_shape(MSO_SHAPE.RECTANGLE,I(x),I(y),I(w),I(.016))
        line.fill.solid();line.fill.fore_color.rgb=rgb(c);line.line.fill.background()
    title=sl.shapes.title
    fields=list(s.get('fields',{}).items())
    if len(fields)>1:raise ValueError('academic layout supports one body slot')
    if fields:
        body=sl.placeholders[int(fields[0][0])]
        body._element.getparent().remove(body._element)
    lines=fields[0][1].splitlines() if fields else []
    from pptx.enum.shapes import MSO_CONNECTOR
    blue='054785';navy='073462';deep='0C2949';mid='1265AA';soft='EAF3FC';gray='47637C';white='FFFFFF'
    C=PP_ALIGN.CENTER
    bg.fore_color.rgb=rgb(white)
    def block(x,y,w,h,c,typ=MSO_SHAPE.RECTANGLE):
        z=sl.shapes.add_shape(typ,I(x),I(y),I(w),I(h));z.fill.solid();z.fill.fore_color.rgb=rgb(c);z.line.fill.background()
        return z
    def link(x,y,u,v,c='5487B6',pt=1.6):
        z=sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,I(x),I(y),I(u),I(v));z.line.color.rgb=rgb(c);z.line.width=Pt(pt)
    def band(x,y,w,t):
        block(x,y,w,.47,blue)
        label('band',t,x+.13,y+.015,w-.26,.43,15,white,True)
    def center(t,x,y,w,h,pt,c=deep,b=False):
        label('diagram label',t,x,y,w,h,pt,c,b,C)
    def arrow(x,y,w=.48):
        block(x,y,w,.29,'689ECC',MSO_SHAPE.RIGHT_ARROW)
    def note(t):
        block(.52,5.91,12.29,.78,soft);block(.52,5.91,.08,.78,blue)
        label('takeaway',t,.78,5.94,11.81,.69,17,navy,True)
    def item(i,x,y,w):
        block(x,y,.38,.38,blue,MSO_SHAPE.OVAL)
        label('ordinal',str(i+1),x,y,.38,.38,13,white,True,C)
        label('concept',style['labels'][i],x+.53,y-.03,w-.53,.45,17,blue,True)
        label('detail',lines[i],x+.02,y+.55,w-.05,1.14,17,deep)
    if dark:
        panel=block(0,0,13.333,6.39,blue);sl.shapes._spTree.remove(panel._element);sl.shapes._spTree.insert(2,panel._element);block(0,6.39,13.333,.07,'5B9FD3')
        for k in range(4):
            for j in range(4):
                x=9.02+k*1.18;y=1.01+j*1.23+(.45 if k%2 else 0)
                if k<3:
                    for jj in range(4):link(x,y,x+1.18,1.01+jj*1.23+(.45 if (k+1)%2 else 0),'3074A9',.75)
        for k in range(4):
            for j in range(4):
                x=9.02+k*1.18;y=1.01+j*1.23+(.45 if k%2 else 0)
                block(x-.08,y-.08,.16,.16,'8BC8EC' if j==k else '4A8FC4',MSO_SHAPE.OVAL)
        label('series',style['section'],.72,.58,7.95,.5,16,'C6E3FB',True)
        move(title,.69,1.55,8.12,2.2);format_frame(title.text_frame,36,white,True)
        rule(.74,4.02,7.57,'72AFD7')
        for i,t in enumerate(lines):label('subtitle',t,.75,4.34+.62*i,7.98,.57,18 if i==0 else 15,'EBF6FF')
        label('source',style['source'],.73,6.65,11.9,.53,15,navy,True)
        return
    block(0,0,13.333,.83,'F1F6FC');block(0,0,.99,.83,blue)
    label('folio',f'{n:02}',0,0,.99,.83,22,white,True,C)
    label('section',style['section'],1.21,.08,8.5,.67,20,blue,True)
    label('series',cfg['series'],9.76,.12,3.04,.59,13,gray,True,PP_ALIGN.RIGHT)
    block(0,7.37,13.333,.13,blue)
    rule(.52,6.91,12.29,'C4D7E9')
    label('source',style['source'],.54,6.94,12.25,.38,11,gray)
    move(title,.52,1.02,12.28,.69);format_frame(title.text_frame,26,deep,True)
    labels=style.get('labels')
    if kind=='figure':
        pic=next(o for o in sl.shapes if o.shape_type==13)
        with Image.open(s['visual']['image']) as im:aspect=im.width/im.height
        w=min(8.52,3.73*aspect);h=w/aspect
        band(.52,1.95,8.57,style['figure_title'])
        move(pic,.54+(8.52-w)/2,2.49+(3.72-h)/2,w,h)
        band(9.31,1.95,3.5,style['reading'])
        for i,t in enumerate(style['insights']):
            label('figure key',t[0],9.4,2.67+1.7*i,3.32,.44,16,blue,True)
            label('figure reading',t[1],9.4,3.14+1.7*i,3.32,1.04,15,deep)
        label('figure caption',style['caption'],.56,6.24,12.1,.45,14,gray)
    elif kind=='table':
        obj=next(o for o in sl.shapes if o.has_table);tb=obj.table
        if len(tb.columns)>4 or len(tb.rows)>5:raise ValueError('choose a wider table layout')
        band(.52,1.95,7.13,lines[0]+'   /   '+lines[1])
        move(obj,.52,2.53,7.13,2.95)
        for col in tb.columns:col.width=I(7.13/len(tb.columns))
        for i,row in enumerate(tb.rows):
            row.height=I(2.95/len(tb.rows))
            for j,cell in enumerate(row.cells):
                cell.fill.solid();cell.fill.fore_color.rgb=rgb('D9E9F9' if not i else ('E9F3FE' if i==style.get('highlight') else 'F4F7FA'))
                format_frame(cell.text_frame,18 if i else 16,blue if j==len(tb.columns)-1 else deep,i==0 or i==style.get('highlight'),C)
        band(7.91,1.95,4.9,style['comparison'])
        center(style['delta'],7.95,2.59,4.8,1.29,38,blue,True)
        center(style['math'],7.95,3.93,4.8,.57,18,deep,True)
        center(lines[2],7.95,4.64,4.8,.67,15,gray)
        note(lines[3])
    elif kind=='formula':
        band(.52,1.94,7.15,style['diagram'])
        band(7.94,1.94,4.87,style['interpretation'])
        for x,w,t in [(.75,1.03,style['input']),(2.76,2.37,style['branch']),(6.55,.9,style['output'])]:
            block(x,3.65,w,.87,soft);center(t,x,3.65,w,.87,18,blue,True)
        arrow(1.96,3.93,.61);arrow(5.22,3.93,.45)
        block(5.75,3.76,.63,.63,blue,MSO_SHAPE.OVAL);center('+',5.75,3.76,.63,.63,24,white,True)
        link(1.26,3.65,1.26,2.98);link(1.26,2.98,6.06,2.98);link(6.06,2.98,6.06,3.76)
        center(style['shortcut'],2.02,2.5,3.57,.43,14,blue,True)
        center(style['annotation'],.72,4.86,6.78,.59,15,gray)
        center(lines[0],8.04,2.66,4.66,.77,16,deep)
        center(lines[1],8.04,3.52,4.66,.94,24,blue,True)
        center(lines[2],8.04,4.47,4.66,1.1,16,deep)
        note(style['takeaway'])
    elif kind=='matrix':
        band(.52,1.95,7.2,labels[0]);band(8.0,1.95,4.81,labels[1])
        for i,row in enumerate(style['matrix']):
            for j,t in enumerate(row):
                x=.52+j*2.41;y=2.58+i*.8
                block(x,y,2.38,.77,'D6E8FA' if not i or not j else 'F1F6FB')
                center(t,x,y,2.38,.77,16,blue if not i or not j else deep,True)
        label('design',lines[0],.58,5.08,7.05,.57,15,gray)
        label('control',lines[1],8.09,2.55,4.61,1.17,17,deep)
        band(8,3.9,4.81,labels[2]);label('metric',lines[2],8.09,4.44,4.61,1.15,17,deep)
        note(style['takeaway'])
    elif kind=='chain':
        for i,t in enumerate(lines):
            x=.52+4.22*i
            block(x,2.18,3.83,.67,[mid,blue,navy][i],MSO_SHAPE.CHEVRON)
            center(labels[i],x+.22,2.18,3.23,.67,17,white,True)
            center(style['symbols'][i],x,3.1,3.83,.88,23,blue,True)
            center(t,x+.09,4.08,3.65,1.27,17,deep)
        note(style['takeaway'])
    elif kind=='compare':
        for i,t in enumerate(lines):
            y=2.03+1.22*i
            block(.52,y,2.41,1.03,[mid,blue,navy][i])
            center(labels[i],.52,y,2.41,1.03,16,white,True)
            block(2.93,y,9.88,1.03,'F0F5FA')
            label('mechanism',t,3.15,y+.05,6.24,.93,16,deep)
            label('distinction',style['keys'][i],9.54,y+.05,3.08,.93,15,blue,True,C)
        note(style['takeaway'])
    elif kind=='summary':
        block(.52,1.96,12.29,1.12,blue)
        center(style['takeaway'],.77,2.03,11.78,.98,21,white,True)
        for i,t in enumerate(lines):
            x=.6+4.18*i
            item(i,x,3.6,3.73)
            rule(x,5.52,3.7,'AAC9E5')
            label('context',style['keys'][i],x,5.7,3.77,.84,15,gray)
    else:raise ValueError('unsupported layout')