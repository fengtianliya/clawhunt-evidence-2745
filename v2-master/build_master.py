"""Build the Portico deck, template and field guide. Tested with python-pptx 1.0.2."""
from copy import deepcopy
from pathlib import Path
from io import BytesIO
from uuid import uuid4
from xml.sax.saxutils import escape, quoteattr
from zipfile import ZipFile, ZIP_DEFLATED

from lxml import etree as ET
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_MARKER_STYLE, XL_TICK_MARK
from pptx.enum.dml import MSO_THEME_COLOR
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from pptx.opc.packuri import PackURI
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.parts.slide import SlideLayoutPart
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parent
W, H = 40/3, 7.5
# The 12 values in evidence/build_sample.py, assigned to Office color roles.
PALETTE = {
    'dk1': ('Ink','1A1A1A'), 'lt1': ('Paper','FFFFFF'),
    'dk2': ('Primary','0F2A43'), 'lt2': ('Mist','E9EEF2'),
    'accent1': ('Teal','1B7F79'), 'accent2': ('Accent','E8B34B'),
    'accent3': ('Coral','E4572E'), 'accent4': ('Sky','7FB3D5'),
    'accent5': ('Forest','2E5E4E'), 'accent6': ('Slate','5A6C7D'),
    'hlink': ('Clay','B5654D'), 'folHlink': ('Gold','C9A227')
}
INK, WHITE, NAVY, MIST, TEAL, SUN, RED, SKY, GREEN, SLATE, CLAY, GOLD = PALETTE
LAYOUTS = ['Cover','Agenda','Section divider','Title and content','Two columns',
           'Member journey','KPI overview','Column chart','Line chart','Pricing table',
           'Timeline','Member quote','Team','Action plan','Brand palette','Closing']
NS = nsdecls('p','a','r')
def node(xml):
    return parse_xml(xml.replace(' ',f' {NS} ',1))

def emu(v):
    return round(v * 914400)

def fill(color):
    if not color:
        return '<a:noFill/>'
    return f'<a:solidFill><a:schemeClr val="{color}"/></a:solidFill>'

def transform(x,y,w,h):
    return (f'<a:xfrm><a:off x="{emu(x)}" y="{emu(y)}"/>'
            f'<a:ext cx="{emu(w)}" cy="{emu(h)}"/></a:xfrm>')

def font_props(size,color,bold,serif,spacing):
    return (f'<a:defRPr sz="{round(100*size)}" b="{int(bold)}" spc="{spacing}">'
            f'{fill(color)}<a:latin typeface="{"+mj-lt" if serif else "+mn-lt"}"/></a:defRPr>')

def page_field(number):
    return (f'<a:fld id="{{{str(uuid4()).upper()}}}" type="slidenum">'
            f'<a:rPr lang="en-US"/><a:t>{number}</a:t></a:fld>')

def paragraphs(value,kind):
    if kind=='sldNum':
        return '<a:p>'+page_field(value)+'</a:p>'
    return ''.join(f'<a:p><a:r><a:rPr lang="en-US"/><a:t>{escape(line)}</a:t></a:r></a:p>'
                   for line in value.split('\n'))

def placeholder(sid,idx,kind,name,rect,size=16,color=NAVY,bold=False,serif=False,
                align='l',spacing=0):
    prompt = {'title':'Title','sldNum':'‹#›','ftr':'Portico','chart':'Chart',
              'tbl':'Table'}.get(kind,name)
    style = (f'<a:lvl1pPr marL="0" indent="0" algn="{align}">'
             '<a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft>'
             f'<a:buNone/>{font_props(size,color,bold,serif,spacing)}</a:lvl1pPr>')
    custom = ' hasCustomPrompt="1"' if kind=='body' else ''
    return node(f'''<p:sp ><p:nvSpPr><p:cNvPr id="{sid}" name={quoteattr(name)}/>
        <p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>
        <p:nvPr><p:ph type="{kind}" idx="{idx}"{custom}/></p:nvPr></p:nvSpPr>
        <p:spPr>{transform(*rect)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
        <a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
        <p:txBody><a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" anchor="ctr" wrap="square">
        <a:noAutofit/></a:bodyPr><a:lstStyle>{style}</a:lstStyle>
        {paragraphs(prompt,kind)}</p:txBody></p:sp>''')

def serialize(root):
    return ET.tostring(root,encoding='UTF-8',xml_declaration=True,standalone=True)

def presentation(guide=False):
    prs=Presentation()
    prs.slide_width,prs.slide_height=emu(W),emu(H)
    prs._element.find(qn('p:sldSz')).set('type','screen16x9')
    prs.core_properties.title='Portico | '+('Template guide' if guide else 'Member spaces')
    prs.core_properties.author='Portico'
    prs.core_properties.last_modified_by='Portico'
    prs.core_properties.comments='Fictional demonstration content'
    pkg=prs.part.package
    for rel in list(pkg._rels.values()):
        if rel.reltype.endswith('/thumbnail'):
            pkg._rels.pop(rel.rId)
    for rel in list(prs.part.rels.values()):
        if rel.reltype.endswith('/printerSettings'):
            prs.part.drop_rel(rel.rId)
    master=prs.slide_master
    m=master._element
    m.cSld.set('name','Portico')
    ids=m.find(qn('p:sldLayoutIdLst'))
    ids.clear()
    for rel in list(master.part.rels.values()):
        if rel.reltype==RT.SLIDE_LAYOUT:
            master.part.drop_rel(rel.rId)
    tree=m.cSld.spTree
    for old in list(tree)[2:]:
        tree.remove(old)
    tree.append(placeholder(2,0,'title','Title',(.7,.82,11.93,.8),36,serif=True))
    tree.append(placeholder(3,1,'body','Body',(.7,2,11.93,4.5),18))
    tree.append(placeholder(4,90,'ftr','Footer',(.7,6.89,11,.32),10,SLATE))
    tree.append(placeholder(5,91,'sldNum','Slide number',(11.92,6.89,.7,.32),11,NAVY,True,align='r'))
    ids.addnext(node('<p:hf hdr="0" ftr="1" dt="0" sldNum="1"/>'))
    theme=master.part.part_related_by(RT.THEME)
    doc=ET.fromstring(theme.blob)
    doc.set('name','Portico')
    scheme=doc.find('.//'+qn('a:clrScheme'))
    scheme.clear()
    scheme.set('name','Portico')
    for key,(_,rgb) in PALETTE.items():
        ET.SubElement(ET.SubElement(scheme,qn('a:'+key)),qn('a:srgbClr'),val=rgb)
    fs=doc.find('.//'+qn('a:fontScheme'))
    fs.set('name','Portico')
    for role,face in [('majorFont','Times New Roman'),('minorFont','Arial')]:
        fs.find(qn('a:'+role)).find(qn('a:latin')).set('typeface',face)
    theme.blob=serialize(doc)
    return prs

class Page:
    """One layout and its example slide. All artwork belongs to the layout."""
    def __init__(self,prs,name,bg=WHITE,guide=False):
        self.prs=prs
        self.number=n=len(prs.slides)+1
        self.name=f'{n:02} {name}'
        self.guide=guide
        self.bg=bg
        self.dark=bg in (NAVY,TEAL,GREEN)
        self.layout=node(f'''<p:sldLayout type="cust" preserve="1" matchingName={quoteattr(self.name)}>
          <p:cSld name={quoteattr(self.name)}><p:bg><p:bgPr>{fill(bg)}<a:effectLst/></p:bgPr></p:bg>
          <p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
          <p:grpSpPr/></p:spTree></p:cSld>
          <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
          <p:hf hdr="0" ftr="1" dt="0" sldNum="1"/></p:sldLayout>''')
        self.tree=self.layout.cSld.spTree
        self.fields={}
    def shape(self,x,y,w,h,color,geom='rect',stroke=None):
        i=len(self.tree)
        geometry=(geom if geom.startswith('<') else
                  f'<a:prstGeom prst="{geom}"><a:avLst/></a:prstGeom>')
        self.tree.append(node(f'''<p:sp ><p:nvSpPr><p:cNvPr id="{i}" name="Artwork {i}"/>
          <p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>{transform(x,y,w,h)}
          {geometry}{fill(color)}<a:ln w="9525">{fill(stroke)}</a:ln></p:spPr></p:sp>'''))
    def arch(self,x,y,w,h,color):
        # Cubic semicircle followed by two straight jambs.
        r=emu(w/2)
        hh=emu(h)
        d=round(r*.55228475)
        def points(*pts):
            return ''.join(f'<a:pt x="{a}" y="{b}"/>' for a,b in pts)
        self.shape(x,y,w,h,color,f'''<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>
          <a:rect l="l" t="t" r="r" b="b"/><a:pathLst><a:path w="{2*r}" h="{hh}" stroke="0">
          <a:moveTo>{points((0,hh))}</a:moveTo><a:lnTo>{points((0,r))}</a:lnTo>
          <a:cubicBezTo>{points((0,r-d),(r-d,0),(r,0))}</a:cubicBezTo>
          <a:cubicBezTo>{points((r+d,0),(2*r,r-d),(2*r,r))}</a:cubicBezTo>
          <a:lnTo>{points((2*r,hh))}</a:lnTo><a:close/></a:path></a:pathLst></a:custGeom>''')
    def dot(self,x,y,d,color):
        self.shape(x,y,d,d,color,'ellipse')
    def mark(self,x,y,s=1):
        for j,c in enumerate([SUN if self.dark else TEAL, WHITE if self.dark else NAVY]):
            self.arch(x+j*.19*s,y,.16*s,.28*s,c)
            self.arch(x+(.05+j*.19)*s,y+.065*s,.06*s,.215*s,self.bg)
    def text(self,name,value,x,y,w,h,size=16,c=NAVY,b=False,s=False,a='l',kind='body',sp=0):
        idx={'title':0,'ftr':90,'sldNum':91}.get(kind,len(self.fields)+1)
        if idx in self.fields:
            raise ValueError(name)
        ph=placeholder(len(self.tree),idx,kind,name,(x,y,w,h),size,c,b,s,a,sp)
        self.tree.append(ph)
        self.fields[idx]=(ph,kind,value)
    def header(self,kicker,title):
        self.mark(.70,.49)
        self.text('Section',kicker.upper(),1.21,.46,10,.35,11,TEAL,True,sp=145)
        self.text('Title',title,.68,.92,12,.76,37,s=True,kind='title')
    def finish(self):
        self.shape(.7,6.77,11.93,.013,SKY if self.dark else (SLATE if self.bg==SUN else MIST))
        label='PORTICO     /     '+('TEMPLATE GUIDE' if self.guide else 'FICTIONAL MEMBER SPACES')
        self.text('Footer',label,.7,6.89,11,.32,9.5,WHITE if self.dark else NAVY,True,kind='ftr',sp=80)
        self.text('Slide number',str(self.number),11.92,6.89,.7,.32,11,WHITE if self.dark else NAVY,True,a='r',kind='sldNum')
        prs=self.prs
        master=prs.slide_master
        part=SlideLayoutPart(PackURI(f'/ppt/slideLayouts/slideLayout{self.number}.xml'),
                             CT.PML_SLIDE_LAYOUT,prs.part.package,self.layout)
        part.relate_to(master.part,RT.SLIDE_MASTER)
        rid=master.part.relate_to(part,RT.SLIDE_LAYOUT)
        ids=master._element.find(qn('p:sldLayoutIdLst'))
        ids.append(node(f'<p:sldLayoutId id="{2147483648+self.number}" r:id="{rid}"/>'))
        slide=prs.slides.add_slide(part.slide_layout)
        slide.name=self.name
        # python-pptx skips latent footer placeholders. Instantiate them explicitly.
        for idx,(ph,kind,value) in self.fields.items():
            if kind in ('ftr','sldNum'):
                sp=deepcopy(ph)
                sp.nvSpPr.cNvPr.set('id',str(slide.shapes._next_shape_id))
                slide.shapes._spTree.append(sp)
            else:
                sp=slide.placeholders[idx]._element
                sp.nvSpPr.cNvPr.set('name',ph.nvSpPr.cNvPr.get('name'))
            if kind in ('chart','tbl'):
                frame=value(slide.placeholders[idx])
                frame.name=ph.nvSpPr.cNvPr.get('name')
                continue
            # Leave geometry and styles inherited so Layout and Reset remain useful.
            if sp.txBody is not None:
                sp.remove(sp.txBody)
            sp.append(node(f'<p:txBody ><a:bodyPr/><a:lstStyle/>{paragraphs(value,kind)}</p:txBody>'))
        return slide

def arcade(p,x,y,k=1):
    """Illustration in theme colors, scaled from a 5 x 5.6 inch drawing."""
    def box(a,b,w,h,c):
        p.shape(x+a*k,y+b*k,w*k,h*k,c)
    def arch(a,b,w,h,c):
        p.arch(x+a*k,y+b*k,w*k,h*k,c)
    arch(0,0,4.9,5.6,TEAL)
    arch(.33,.33,4.24,5.27,NAVY)
    arch(.39,.39,4.12,5.21,TEAL)
    arch(.72,.72,3.46,4.88,MIST)
    p.dot(x+2.56*k,y+1.52*k,1.06*k,SUN)
    box(.72,3.35,3.46,2.25,SKY)
    for j in range(5):
        a=.72+j*.692
        arch(a,2.95,.692,1.65,WHITE)
        arch(a+.10,3.05,.492,1.55,TEAL if j<3 else NAVY)
    for j in range(5):
        box(.72,4.25+j*.27,3.46,.27,WHITE if j%2==0 else SKY)
        box(.72,4.25+j*.27,.5+.43*j,.27,NAVY)
    box(0,4.1,.86,1.5,RED)
    arch(0,2.11,.86,2.1,RED)
    arch(.22,2.43,.64,3.17,CLAY)
    arch(3.98,3.05,.92,2.55,SUN)
    arch(4.28,3.45,.62,2.15,RED)

def chart_data(ph,line):
    cd=CategoryChartData()
    cd.categories=['Jan','Feb','Mar','Apr','May','Jun']
    cd.add_series('Repeat bookings' if line else 'Active members',
                  [.42,.46,.44,.53,.59,.64] if line else [150,172,204,235,268,300],
                  '0%' if line else '0')
    frame=ph.insert_chart(XL_CHART_TYPE.LINE_MARKERS if line else XL_CHART_TYPE.COLUMN_CLUSTERED,cd)
    ch=frame.chart
    ch.has_legend=False
    ch.has_title=False
    s=ch.series[0]
    for axis in [ch.category_axis,ch.value_axis]:
        axis.major_tick_mark=axis.minor_tick_mark=XL_TICK_MARK.NONE
        axis.tick_labels.font.name='Arial'
        axis.tick_labels.font.size=Pt(12)
        axis.tick_labels.font.color.theme_color=MSO_THEME_COLOR.ACCENT_6
        axis.format.line.fill.background()
    v=ch.value_axis
    v.minimum_scale=0
    v.maximum_scale=.8 if line else 350
    v.major_unit=.2 if line else 50
    v.tick_labels.number_format='0%' if line else '0'
    v.has_major_gridlines=True
    v.major_gridlines.format.line.color.theme_color=MSO_THEME_COLOR.LIGHT_2
    if line:
        s.smooth=False
        s.format.line.color.theme_color=MSO_THEME_COLOR.ACCENT_1
        s.format.line.width=Pt(3)
        s.marker.style=XL_MARKER_STYLE.CIRCLE
        s.marker.size=9
        s.marker.format.fill.solid()
        s.marker.format.fill.fore_color.theme_color=MSO_THEME_COLOR.DARK_2
        s.marker.format.line.color.theme_color=MSO_THEME_COLOR.DARK_2
    else:
        ch.plots[0].gap_width=65
        for item,c in [(s,1),(s.points[5],2)]:
            item.format.fill.solid()
            item.format.fill.fore_color.theme_color=getattr(MSO_THEME_COLOR,f'ACCENT_{c}')
    return frame

def pricing(ph):
    data=[['Plan','Access','Room credit','Guests','Monthly fee'],
          ['Daylight','4 days','2 hours','1 pass','$69'],
          ['Resident','12 days','6 hours','3 passes','$159'],
          ['Studio','Every day','12 hours','6 passes','$249'],
          ['Collective','4 members daily','32 hours','12 passes','$749']]
    gf=ph.insert_table(len(data),5)
    t=gf.table
    t.horz_banding=False
    for col,w in zip(t.columns,[2.45,2.94,2.32,1.92,2.30]):
        col.width=Inches(w)
    for i,row in enumerate(data):
        t.rows[i].height=Inches(.72)
        for j,value in enumerate(row):
            cell=t.cell(i,j)
            cell.text=value
            cell.vertical_anchor=MSO_ANCHOR.MIDDLE
            cell.margin_left=cell.margin_right=Inches(.17)
            cell.fill.solid()
            cell.fill.fore_color.theme_color=(MSO_THEME_COLOR.DARK_2 if i==0 else
                MSO_THEME_COLOR.LIGHT_2 if i%2 else MSO_THEME_COLOR.LIGHT_1)
            p=cell.text_frame.paragraphs[0]
            p.alignment=PP_ALIGN.RIGHT if j==4 else PP_ALIGN.LEFT
            f=p.runs[0].font
            f.name='Arial'
            f.bold=i==0 or j in (0,4)
            f.size=Pt(14 if i==0 else 15)
            f.color.theme_color=(MSO_THEME_COLOR.LIGHT_1 if i==0 else
                MSO_THEME_COLOR.ACCENT_1 if j==4 else MSO_THEME_COLOR.DARK_2)
    return gf

def deck():
    prs=presentation()
    def page(bg=WHITE):
        return Page(prs,LAYOUTS[len(prs.slides)],bg)

    p=page(NAVY)
    p.mark(.75,.75,1.6)
    p.text('Series','MEMBER SPACES',1.55,.77,5,.4,13,WHITE,True,sp=180)
    arcade(p,7.48,.63)
    p.text('Title','Portico',.67,2.06,6.5,1.5,88,WHITE,s=True,kind='title')
    p.text('Subtitle','A place to work, one day at a time.',.77,3.77,6.5,.7,22,MIST)
    p.shape(.78,5.54,.65,.045,SUN)
    p.text('Edition','Midyear review   /   June 2026',.78,5.74,6,.42,14,WHITE)
    p.finish()

    p=page()
    p.header('Midyear review','On the agenda')
    rows=[('The workspace','How members find a desk'),('Membership','Who joined and who came back'),
          ('Plans and pricing','What each pass includes'),('Next steps','Where we will open next')]
    for i,(title,detail) in enumerate(rows,1):
        y=2.08+(i-1)*1.06
        p.shape(.7,y,11.93,.015,MIST)
        p.text(f'Item {i} number',f'0{i}',.7,y+.08,1,.85,26,TEAL,s=True)
        p.text(f'Item {i} title',title,1.79,y+.08,5.1,.85,23,b=True)
        p.text(f'Item {i} detail',detail,7,y+.08,5.6,.85,17,SLATE)
    p.finish()

    p=page(SUN)
    p.mark(.7,.56,1.25)
    p.text('Chapter','CHAPTER  01',1.4,.57,5,.35,12,NAVY,True,sp=160)
    for i,c in enumerate([RED,CLAY,NAVY,TEAL,MIST]):
        p.arch(7.48+i*.42,1.12+i*.44,5.15-.84*i,5.65-.44*i,c)
    p.text('Title','The workspace',.66,2.48,6.8,1.18,51,s=True,kind='title')
    p.text('Introduction','What happens between choosing a desk\nand walking through the door?',.72,3.83,6.48,1,20)
    p.finish()

    p=page()
    p.header('The workspace','A desk for the day you have planned')
    p.shape(8.18,2.04,4.45,4.3,NAVY)
    for i,(a,b) in enumerate([('Choose a setting','Filter by quiet rooms, open tables or phone booths.'),
                              ('See what is free','Check the floor plan before leaving home.'),
                              ('Let someone else use your seat','Cancel by 8 a.m. to get the day credit back.')],1):
        y=2.2+(i-1)*1.43
        p.dot(.71,y+.16,.15,TEAL)
        p.text(f'Point {i}',a,1.12,y,6.86,.46,19,b=True)
        p.text(f'Detail {i}',b,1.12,y+.52,6.9,.54,15.5,SLATE)
    p.arch(8.65,2.54,.7,1,TEAL)
    p.arch(9.44,2.54,.7,1,SUN)
    p.arch(10.23,2.54,.7,1,SKY)
    p.text('Callout','One pass works at\nall three locations.',8.65,4.02,3.8,1.53,26,WHITE,s=True)
    p.finish()

    p=page()
    p.header('The workspace','Two ways to spend a workday')
    for i,(name,desc,note) in enumerate([('Quiet rooms','Book a single desk for writing, reading or a few hours of focused work.','Calls go in the booths.'),
            ('Open tables','Reserve adjacent seats for a project team or join the shared worktable.','Guests can join with a pass.')]):
        x=.7+i*6.09
        c=WHITE if i else NAVY
        p.shape(x,2.04,5.84,4.32,NAVY if i else MIST)
        p.shape(x+.4,2.52,.66,.055,SUN if i else TEAL)
        p.text(f'Option {i+1}',name,x+.4,2.79,5,.67,31,c,s=True)
        p.text(f'Description {i+1}',desc,x+.4,3.68,5,1.28,18,c)
        p.text(f'Note {i+1}',note,x+.4,5.48,5,.41,14,SUN if i else TEAL,True)
    p.finish()

    p=page()
    p.header('Member journey','From first search to check-in')
    for i,(name,desc) in enumerate([('Find a space','Pick a neighborhood and a day. The map shows available desks and travel times.'),
            ('Reserve a desk','Choose a seat and confirm the day credit. A pass appears in the app.'),
            ('Check in','Scan the pass at the door. The welcome screen shows the way to the desk.')],1):
        x=.7+(i-1)*4.08
        p.arch(x,2.24,1.07,1.49,[TEAL,SUN,NAVY][i-1])
        p.text(f'Step {i} number',f'{i:02}',x,2.56,1.07,.87,27,NAVY if i==2 else WHITE,s=True,a='ctr')
        p.shape(x+1.07,3.71,2.69,.02,MIST)
        p.text(f'Step {i} title',name,x,4.04,3.86,.54,20,b=True)
        p.text(f'Step {i} body',desc,x,4.78,3.57,1.47,16,SLATE)
    p.finish()

    p=page(NAVY)
    p.mark(.7,.49)
    p.text('Section','MEMBERSHIP   /   JUNE',1.21,.46,10,.35,11,SUN,True,sp=145)
    p.text('Title','A month across three locations',.68,.92,12,.82,38,WHITE,s=True,kind='title')
    for i,(val,label,note) in enumerate([('300','Active members','150 in January'),('1,240','Desk bookings','Across all locations'),('64%','Repeat bookings','42% in January')],1):
        x=.7+(i-1)*4.08
        p.shape(x,2.71,3.7,.025,TEAL)
        p.text(f'Metric {i}',val,x,3.04,3.91,1.22,62,SUN,s=True)
        p.text(f'Label {i}',label,x,4.49,3.9,.46,19,WHITE,True)
        p.text(f'Context {i}',note,x,5.12,3.9,.52,15,MIST)
    p.finish()

    for line in (False,True):
        p=page()
        p.header('Membership   /   January to June','More members came back for another day' if line else 'Membership doubled in six months')
        p.text('Chart unit','Share of bookings by returning members' if line else 'Active members at month end',.72,2.01,7.8,.42,14,b=True)
        p.text('Monthly trend' if line else 'Monthly members',lambda ph:chart_data(ph,line),.65,2.64,7.9,3.6,kind='chart')
        p.shape(8.97,2.07,3.66,4.24,MIST)
        p.text('Highlight','+22 pp' if line else '+150',9.31,2.77,3.14,1.03,43,TEAL,s=True)
        p.text('Interpretation',('Repeat bookings rose from 42% in January to 64% in June.' if line else
                'Active membership grew from 150 in January to 300 in June.'),9.34,3.98,2.94,1.75,17)
        p.finish()

    p=page()
    p.header('Plans and pricing','What each monthly pass includes')
    p.text('Plan comparison',pricing,.7,2.12,11.93,3.6,kind='tbl')
    p.text('Table note','Room credits and guest passes renew on the first day of each month. Prices are in USD.',.72,5.96,11.9,.48,14,SLATE)
    p.finish()

    p=page()
    p.header('Expansion','Opening the fourth space at East Quay')
    p.shape(.72,3.48,11.88,.035,TEAL)
    for i,(month,title,body) in enumerate([('July','Site visit','Walk the floor with local members.'),('August','Room setup','Fit out 24 desks and two phone booths.'),
            ('September','Trial week','Invite 30 members to test the space.'),('October','Opening day','Release bookings to all members.')],1):
        x=.71+(i-1)*3.04
        p.text(f'Date {i}',month,x,2.32,2.95,.7,25,TEAL,s=True)
        p.dot(x,3.35,.3,SUN if i==4 else TEAL)
        p.text(f'Milestone {i}',title,x,3.98,2.85,.55,18,b=True)
        p.text(f'Details {i}',body,x,4.63,2.68,1.32,16,SLATE)
    p.finish()

    p=page(TEAL)
    p.mark(.7,.5)
    p.text('Section','MEMBER VOICES',1.21,.47,10,.35,11,WHITE,True,sp=145)
    for i,c in enumerate((SUN,NAVY)):
        p.arch(10.11+1.15*i,2.23-i*.88,1.02,4.54+i*.88,c)
    p.text('Title','“I can book a quiet desk on Monday\nand bring the whole team back\non Thursday.”',.75,1.79,9.2,2.96,38,WHITE,s=True,kind='title')
    p.text('Speaker','Mira Lowe',.81,5.22,7,.45,18,WHITE,True)
    p.text('Attribution','Studio member at West Yard',.81,5.76,7,.38,14,WHITE)
    p.finish()

    p=page()
    p.header('Team','Meet the East Quay hosts')
    for i,(initials,name,role,desc) in enumerate([('AM','Ari Moss','Site lead','Space tours and access'),('JL','Jo Lin','Member host','Bookings and guest passes'),
             ('SK','Sam Keel','Program lead','Workshops and events')],1):
        x=.7+(i-1)*4.08
        p.arch(x,2.21,1.49,1.92,[NAVY,TEAL,SUN][i-1])
        p.text(f'Initials {i}',initials,x,2.73,1.49,.99,29,NAVY if i==3 else WHITE,s=True,a='ctr')
        p.text(f'Name {i}',name,x,4.36,3.8,.61,24,b=True)
        p.text(f'Role {i}',role,x,5.13,3.8,.4,15,TEAL,True)
        p.text(f'Responsibility {i}',desc,x,5.65,3.85,.53,14,SLATE)
    p.finish()

    p=page()
    p.header('Next steps','Decisions before the first site visit')
    for j,(label,x,w) in enumerate([('ACTION',.72,6.07),('OWNER',7.15,2.3),('DUE DATE',10.13,2.4)]):
        p.text(f'Column {j+1}',label,x,2.12,w,.38,12,TEAL,True,sp=100)
    for i,vals in enumerate([('Approve the floor plan','Ari Moss','8 July'),('Choose the trial group','Jo Lin','12 July'),
                              ('Schedule the open house','Sam Keel','18 July')],1):
        y=2.74+(i-1)*1.15
        p.shape(.7,y,11.93,.018,MIST)
        for j,(x,w) in enumerate([(.72,6.07),(7.15,2.3),(10.13,2.4)]):
            p.text(f'{["Action","Owner","Due"][j]} {i}',vals[j],x,y+.14,w,.85,18,NAVY,j==0)
    p.finish()

    p=page()
    p.header('Brand reference','Portico theme colors')
    for i,(key,(label,rgb)) in enumerate(PALETTE.items()):
        x=.71+(i%6)*2.01
        y=2.05+(i//6)*2.28
        p.shape(x,y,1.84,1.06,key,stroke=MIST if key==WHITE else None)
        p.text(f'Color {i+1}',label,x,y+1.17,1.87,.37,15,b=True)
        p.text(f'Hex {i+1}','#'+rgb,x,y+1.59,1.85,.34,13,SLATE)
    p.finish()

    p=page(NAVY)
    p.mark(.74,.69,1.53)
    p.text('Brand','PORTICO',1.52,.73,6,.37,13,WHITE,True,sp=150)
    p.text('Title','Come visit us.',.69,2.23,7.9,1.1,56,WHITE,s=True,kind='title')
    p.text('Invitation','Book a tour with a neighborhood host.',.75,3.63,7.46,.55,20,MIST)
    p.text('Contact','tours@portico.example',.75,4.79,7,.53,19,SUN,True)
    for i,c in enumerate([TEAL,SKY,SUN]):
        p.arch(8.53+1.39*i,1.37+.87*i,1.25,5.4-.87*i,c)
        p.arch(8.83+1.39*i,1.75+.87*i,.65,5.02-.87*i,NAVY)
    p.finish()
    return prs

def guide_deck():
    prs=presentation(True)

    def start(name,title):
        p=Page(prs,name,guide=True)
        p.header(f'Template guide   /   {name}',title)
        return p

    def instructions(p,rows,width=7.35):
        for i,(label,body) in enumerate(rows,1):
            y=2.02+(i-1)*1.53
            p.text(f'Step {i}',f'{i:02}',.7,y,.62,.46,21,TEAL,s=True)
            p.text(f'Instruction {i}',label,1.4,y,width,.46,18,b=True)
            p.text(f'Detail {i}',body,1.4,y+.52,width,.84,15,SLATE)

    p=start('Start here','Create a deck from the Portico template')
    instructions(p,[('Start with a copy','Double-click master.potx in Windows to create a presentation. Save the new file as a .pptx.'),
                    ('Keep the examples handy','Open master.pptx as a reference. Duplicate a sample slide when you want to keep its chart, table or labels.'),
                    ('Insert a clean slide','Use Home › New Slide and choose a named layout. Click a prompt to type. Paste with Keep Text Only to use the theme fonts.')])
    p.shape(9.07,2,3.56,4.36,NAVY)
    arcade(p,9.54,2.35,.53)
    p.text('Format','Widescreen   /   16:9',9.18,5.52,3.31,.47,15,WHITE,True,a='ctr')
    p.finish()

    p=start('Layout index','Choose a layout for your content')
    uses=['Introduce a talk','List four topics','Open a chapter','Explain three points','Compare two options',
          'Show three steps','Highlight three numbers','Compare counts','Plot a trend','Compare four plans',
          'Set milestones','Feature one voice','Introduce three people','Assign tasks','Check color codes','Invite a response']
    for i,(name,use) in enumerate(zip(LAYOUTS,uses)):
        x=.7+6.08*(i//8)
        y=1.99+.565*(i%8)
        p.shape(x,y,5.83,.012,MIST)
        p.text(f'Layout {i+1}',f'{i+1:02}',x,y+.04,.46,.48,14,TEAL,True)
        p.text(f'Name {i+1}',name,x+.55,y+.04,2.46,.48,14,b=True)
        p.text(f'Use {i+1}',use,x+3.06,y+.04,2.77,.48,13,SLATE)
    p.finish()

    p=start('Brand','Change the theme and keep text aligned')
    instructions(p,[('Use the theme fonts','Headings use Times New Roman. Body copy uses Arial. Keep headings short and check every line after pasting.'),
                    ('Update all 12 colors','In Design › Variants › Colors, choose Customize Colors. Edit the four base colors, six accents and two link colors. Save the set.'),
                    ('Check contrast and labels','Review light and dark layouts. The swatches on slide 15 follow the theme. Update their names and hex labels by hand.')],6.42)
    for i,(key,(name,rgb)) in enumerate(PALETTE.items()):
        x=8.32+(i//6)*2.23
        y=2.08+(i%6)*.72
        p.shape(x,y,.48,.48,key,stroke=MIST if key==WHITE else None)
        p.text(f'Role {i+1}',key,x+.61,y,1.48,.48,13,b=True)
    p.finish()

    p=start('Charts and tables','Edit the data behind each example')
    instructions(p,[('Change a series on slide 08 or 09','Select the chart and choose Chart Design › Edit Data. Replace the month labels and values in the embedded worksheet.'),
                    ('Check the scale and summary','Enter percentages as 64% or 0.64. Use Format Axis to adjust the bounds for new data. Update the headline and side note separately.'),
                    ('Edit the table on slide 10','Click a cell to replace its text. Use Table Layout to insert or delete rows, then check column widths and the note below.')])
    p.shape(9.08,2.1,3.55,4.15,MIST)
    for i,v in enumerate([.57,.98,.81,1.38,1.76]):
        p.shape(9.55+i*.55,4.49-v,.37,v,SUN if i==4 else TEAL)
    p.text('Tip','Duplicate a sample to keep its formatting.',9.51,4.91,2.75,1,15,b=True,a='ctr')
    p.finish()

    p=start('Final checks','Review the deck before sharing')
    instructions(p,[('Restore a moved placeholder','Select the slide and use Home › Reset to restore layout positions. To change the artwork, open View › Slide Master and edit the layout.'),
                    ('Set the footer and slide number','In Insert › Header & Footer, enable Footer and Slide number. Replace the sample footer, clear the title-slide exclusion and select Apply to All.'),
                    ('Review the finished file','Delete unused samples. Replace fictional names, quotes, data and contact details. Run Slide Show and inspect line breaks and page numbers.')])
    p.shape(9.08,2,3.55,4.37,NAVY)
    p.text('Output label','SAVE A COPY',9.44,2.52,2.87,.42,12,SUN,True,sp=110)
    for i,(kind,detail) in enumerate([('.pptx','Editable presentation'),('.potx','Reusable template')]):
        p.text(f'Format {i+1}',kind,9.43,3.03+i*1.37,2.9,.7,31,WHITE,s=True)
        p.text(f'Purpose {i+1}',detail,9.44,3.8+i*1.37,2.9,.43,14,MIST)
    p.finish()
    return prs

def write(prs,path):
    from datetime import datetime, timezone
    now=datetime.now(timezone.utc).replace(tzinfo=None)
    prs.core_properties.created=prs.core_properties.modified=now
    buf=BytesIO()
    prs.save(buf)
    with ZipFile(buf) as z:
        parts={key:z.read(key) for key in z.namelist()}
    # Replace 4:3 and zero-slide metadata inherited from the library starter file.
    parts['docProps/app.xml']=f'''<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
        <Application>python-pptx</Application><PresentationFormat>Widescreen (16:9)</PresentationFormat>
        <Slides>{len(prs.slides)}</Slides><HiddenSlides>0</HiddenSlides></Properties>'''.encode()
    if path.suffix=='.potx':
        ct=ET.fromstring(parts['[Content_Types].xml'])
        ct.find("*[@PartName='/ppt/presentation.xml']").set('ContentType',CT.PML_TEMPLATE_MAIN)
        parts['[Content_Types].xml']=serialize(ct)
    with ZipFile(path,'w',ZIP_DEFLATED) as out:
        for key,blob in parts.items():
            out.writestr(key,blob)
    print(f'{path.name}  {len(prs.slides)} slides  {path.stat().st_size} bytes')

if __name__=='__main__':
    master=deck()
    write(master,ROOT/'master.pptx')
    write(master,ROOT/'master.potx')
    write(guide_deck(),ROOT/'guide.pptx')
