"""Independent structural, edit round-trip and rendered artifact checks for #2745."""
from collections import Counter
from hashlib import sha256
from io import BytesIO
import json
from pathlib import Path
import sys
from zipfile import ZipFile

from lxml import etree as ET
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE
from pptx.opc.constants import CONTENT_TYPE as CT, RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn

ROOT=Path(__file__).resolve().parent
LIMIT=20_000_000
NAMES=['01 Cover','02 Agenda','03 Section divider','04 Title and content',
       '05 Two columns','06 Member journey','07 KPI overview','08 Column chart',
       '09 Line chart','10 Pricing table','11 Timeline','12 Member quote','13 Team',
       '14 Action plan','15 Brand palette','16 Closing']
GUIDE=['01 Start here','02 Layout index','03 Brand','04 Charts and tables','05 Final checks']
COLORS=dict(zip('dk1 lt1 dk2 lt2 accent1 accent2 accent3 accent4 accent5 accent6 hlink folHlink'.split(),
                '1A1A1A FFFFFF 0F2A43 E9EEF2 1B7F79 E8B34B E4572E 7FB3D5 2E5E4E 5A6C7D B5654D C9A227'.split()))
FILES=['master.pptx','master.potx','guide.pptx']

def check(condition,msg):
    if not condition:
        raise ValueError(msg)

def digest(path):
    return sha256(path.read_bytes()).hexdigest()

def read(path):
    size=path.stat().st_size
    print(f'\nfile={path.name} size_bytes={size} limit_bytes={LIMIT}')
    check(0<size<=LIMIT,'file size')
    template=path.suffix=='.potx'
    with ZipFile(path) as z:
        check(not z.testzip(),'ZIP integrity')
        check(len(set(z.namelist()))==len(z.namelist()),'duplicate ZIP parts')
        ct=ET.fromstring(z.read('[Content_Types].xml'))
        main=ct.find("*[@PartName='/ppt/presentation.xml']")
        print('main_type='+main.get('ContentType'))
        check(main.get('ContentType')==(CT.PML_TEMPLATE_MAIN if template else CT.PML_PRESENTATION_MAIN),
              'incorrect package content type')
        if not template:
            return Presentation(path)
        # python-pptx only dispatches presentation.main+xml. Adapt an in-memory copy
        # AFTER checking the original template and comparing every other OPC part.
        with ZipFile(ROOT/'master.pptx') as ref:
            check(set(ref.namelist())==set(z.namelist()),'template parts differ')
            for name in z.namelist():
                if name!='[Content_Types].xml':
                    check(z.read(name)==ref.read(name),f'template differs at {name}')
        main.set('ContentType',CT.PML_PRESENTATION_MAIN)
        buf=BytesIO()
        with ZipFile(buf,'w') as converted:
            for name in z.namelist():
                converted.writestr(name,ET.tostring(ct) if name=='[Content_Types].xml' else z.read(name))
        print('template_parts_match_pptx=yes readback=memory-only MIME adaptation')
        return Presentation(buf)

def inventory(shapes,label,example=False):
    fields={}
    for sh in shapes:
        if not sh.is_placeholder:
            check(not example and not sh._element.xpath('.//a:t') and not sh.has_chart and not sh.has_table,
                  label+' non-placeholder '+sh.name)
            continue
        ph=sh._element.xpath('.//p:ph')[0]
        idx=sh.placeholder_format.idx
        kind=ph.get('type','obj')
        check(idx not in fields and sh.name.strip() and sh.name not in [n for _,n in fields.values()],
              label+' missing or duplicate placeholder name/index')
        fields[idx]=(kind,sh.name)
        if kind=='sldNum':
            check(sh._element.xpath('.//a:fld[@type="slidenum"]'),label+' missing page field')
        if not example:
            x,y,w,h=sh.left,sh.top,sh.width,sh.height
            check(x>=0 and y>=0 and w>0 and h>0 and x+w<=12192000 and y+h<=6858000,
                  label+' invalid bounds '+sh.name)
        elif kind in ('title','body','ftr'):
            check(sh.text.strip(),label+' empty '+sh.name)
    types=Counter(t for t,_ in fields.values())
    check(all(types[t]==1 for t in ('title','ftr','sldNum')) and types['body']>=1,
          label+' incomplete placeholders')
    return fields

def workbook(chart):
    embedded=chart.part.chart_workbook.xlsx_part
    check(embedded is not None,'missing embedded workbook')
    with ZipFile(BytesIO(embedded.blob)) as z:
        check(z.testzip() is None,'damaged XLSX')
        sheet=ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
        cells={c.get('r'):c.findtext('{*}v') for c in sheet.iter('{*}c')}
        values=tuple(float(cells['B'+str(i)]) for i in range(2,8))
        check(values==tuple(chart.series[0].values),'chart cache differs from XLSX data')

def edit_test(prs):
    expected={}
    for i,sl in enumerate(prs.slides):
        for sh in sl.shapes:
            if sh.has_text_frame and sh.placeholder_format.idx!=91:
                key=(i,sh.placeholder_format.idx)
                sh.text=expected[key]=f'Edit {key[0]+1}-{key[1]}'
            elif sh.has_chart:
                cd=CategoryChartData()
                cd.categories=list('ABCDEF')
                cd.add_series('Test',[2,4,6,8,10,12])
                sh.chart.replace_data(cd)
            elif sh.has_table:
                sh.table.cell(1,1).text='Test cell'
    buf=BytesIO()
    prs.save(buf)
    reopened=Presentation(buf)
    for (i,idx),value in expected.items():
        check(reopened.slides[i].placeholders[idx].text==value,f'edit {i+1}/{idx} failed')
    for sl in reopened.slides:
        for sh in sl.shapes:
            if sh.has_chart:
                check(sh.chart.series[0].values[-1]==12,'edit chart failed')
                workbook(sh.chart)
            if sh.has_table:
                check(sh.table.cell(1,1).text=='Test cell','edit table failed')
    print(f'in_memory_edit_roundtrip=OK text_placeholders={len(expected)} slides={len(prs.slides)}')

def validate_file(name):
    guide=name=='guide.pptx'
    names=GUIDE if guide else NAMES
    prs=read(ROOT/name)
    w,h=prs.slide_width,prs.slide_height
    print(f'size_emu={w}x{h} inches={w/914400:.4f}x{h/914400:.4f} slides={len(prs.slides)} '
          f'masters={len(prs.slide_masters)} layouts={len(prs.slide_layouts)}')
    check((w,h)==(12192000,6858000) and w*9==h*16,'expected widescreen 16:9')
    check(len(prs.slide_masters)==1 and len(prs.slides)==len(names),'master or slide count')
    master=prs.slide_master
    inventory(master.shapes,'master')
    theme=ET.fromstring(master.part.part_related_by(RT.THEME).blob)
    scheme=theme.find('.//'+qn('a:clrScheme'))
    colors={ET.QName(c).localname:c.find(qn('a:srgbClr')).get('val') for c in scheme}
    print('theme_colors='+str(len(colors))+' '+' '.join(f'{k}={v}' for k,v in colors.items()))
    check(len(scheme)==12 and colors==COLORS,'theme role or RGB mismatch')
    check([l.name for l in prs.slide_layouts]==names,'layout name list or order')
    charts=[]
    tables=[]
    for i,(layout,sl) in enumerate(zip(prs.slide_layouts,prs.slides),1):
        label=layout.name
        check(sl.slide_layout.part==layout.part and layout.slide_master.part==master.part,
              label+' incorrect layout link')
        fields=inventory(layout.shapes,label)
        counts=Counter(t for t,_ in fields.values())
        print(f'  {label:<24} '+', '.join(f'{k}={v}' for k,v in counts.items()))
        check(inventory(sl.shapes,label,True)==fields,label+' slide fields do not match layout')
        for sh in sl.shapes:
            if sh.has_chart:
                check(fields[sh.placeholder_format.idx][0]=='chart',label+' chart placeholder')
                charts.append((i,sh.chart.chart_type))
                workbook(sh.chart)
            if sh.has_table:
                check(fields[sh.placeholder_format.idx][0]=='tbl',label+' table placeholder')
                tables.append((i,len(sh.table.rows),len(sh.table.columns)))
    print(f'native_charts={len(charts)} embedded_workbooks={len(charts)} native_tables={len(tables)} '
          'non_placeholder_slide_objects=0')
    check(charts==([] if guide else [(8,XL_CHART_TYPE.COLUMN_CLUSTERED),(9,XL_CHART_TYPE.LINE_MARKERS)]),
          'chart type or position')
    check(tables==([] if guide else [(10,5,5)]),'table size or position')
    edit_test(prs)

def renders():
    record=json.loads((ROOT/'render-manifest.json').read_text())
    for f in FILES:
        check(record['sources'][f]==dict(sha256=digest(ROOT/f),pages=5 if f=='guide.pptx' else 16),
              f+' changed after rendering')
    shots=ROOT/'screenshots'
    expected={s.lower().replace(' ','-')+'.png' for s in NAMES}
    check(expected==set(record['images'])=={f.name for f in shots.glob('*.png')},'screenshot set')
    for name in expected:
        path=shots/name
        check(digest(path)==record['images'][name],name+' changed since rendering')
        with Image.open(path) as im:
            check(im.format=='PNG' and im.size==(1920,1080),name+' resolution')
            im.verify()
    check(digest(ROOT/'overview.png')==record['overview'],'overview mismatch')
    total=sum(p.stat().st_size for p in [*(ROOT/f for f in FILES),ROOT/'overview.png',*shots.glob('*.png')])
    print(f"\nengine={record['engine']} screenshots={len(expected)} pixels=1920x1080 render_hashes=OK")
    print(f'decks_and_images_bytes={total} limit_bytes={LIMIT}')
    check(total<=LIMIT,'combined deck and image size')

if __name__=='__main__':
    failures=[]
    for name in FILES+['screenshots']:
        try:
            renders() if name=='screenshots' else validate_file(name)
        except Exception as e:
            failures.append(name)
            print(f'ERROR {name}: {type(e).__name__}: {e}')
    print('VALIDATION FAIL' if failures else 'VALIDATION PASS')
    sys.exit(int(bool(failures)))
