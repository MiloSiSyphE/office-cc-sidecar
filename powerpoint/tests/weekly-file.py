"""Verify the same W27 region/chart/embedded-source case on Linux package APIs."""
import hashlib
import io
import json
import os
from pathlib import Path
import posixpath
import shutil
import struct
import subprocess
import sys
import tempfile
from lxml import etree as ET
import zipfile

R=Path(__file__).resolve().parents[1]
app=['dotnet',str(R/'bridge-win/bin/Debug/net8.0/PowerPointComBridge.dll')]
RID='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
PKG='{http://schemas.openxmlformats.org/package/2006/relationships}'
P='{http://schemas.openxmlformats.org/presentationml/2006/main}'
D='{http://schemas.openxmlformats.org/drawingml/2006/main}'
C='{http://schemas.openxmlformats.org/drawingml/2006/chart}'
CT='{http://schemas.openxmlformats.org/package/2006/content-types}'
MC='{http://schemas.openxmlformats.org/markup-compatibility/2006}'
EMBED=RID.replace('}id','}embed')
S='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'

def invoke(mode,file,ok=True,**args):
    run=subprocess.run([*app,mode,str(file)],input=json.dumps(args),text=True,
                       capture_output=True,encoding='utf8',timeout=20)
    assert run.returncode==(0 if ok else 1),(run.stdout,run.stderr)
    return json.loads(run.stdout)

def add_slides(sample,deck):
    with zipfile.ZipFile(sample) as base, zipfile.ZipFile(deck,'w',zipfile.ZIP_DEFLATED) as out:
        main=ET.fromstring(base.read('ppt/presentation.xml'))
        rels=ET.fromstring(base.read('ppt/_rels/presentation.xml.rels'))
        types=ET.fromstring(base.read('[Content_Types].xml'))
        blank=ET.fromstring(base.read('ppt/slides/slide2.xml'))
        tree=blank.find('.//'+P+'spTree')
        for item in list(tree)[2:]:tree.remove(item)
        for number in range(3,9):
            n=f'LiveTest{number}'
            ET.SubElement(main.find(P+'sldIdLst'),P+'sldId',id=str(255+number),attrib={RID:n})
            slide=f'ppt/slides/slide{number}.xml'
            ET.SubElement(rels,PKG+'Relationship',Id=n,Type=RID.split('}')[0][1:]+'/slide',Target='slides/'+Path(slide).name)
            ET.SubElement(types,CT+'Override',PartName='/'+slide,ContentType='application/vnd.openxmlformats-officedocument.presentationml.slide+xml')
            out.writestr(slide,ET.tostring(blank))
            oldrel=ET.fromstring(base.read('ppt/slides/_rels/slide2.xml.rels'))
            for ref in list(oldrel):
                if not ref.attrib['Type'].endswith('/slideLayout'):oldrel.remove(ref)
            out.writestr(f'ppt/slides/_rels/slide{number}.xml.rels',ET.tostring(oldrel))
        edits={'ppt/presentation.xml':main,'ppt/_rels/presentation.xml.rels':rels,'[Content_Types].xml':types}
        for name in base.namelist():
            out.writestr(name,ET.tostring(edits[name]) if name in edits else base.read(name))

def relationship(pkg,part,rid):
    parent,name=posixpath.split(part)
    relation=ET.fromstring(pkg.read(f'{parent}/_rels/{name}.rels'))
    return posixpath.normpath(posixpath.join(parent,next(r.attrib['Target'] for r in relation if r.attrib['Id']==rid)))

def cell_formats(workbook,*addresses):
    with zipfile.ZipFile(io.BytesIO(workbook)) as book:
        styles=ET.fromstring(book.read('xl/styles.xml'))
        xfs=styles.find(S+'cellXfs')
        custom={int(n.attrib['numFmtId']):n.attrib['formatCode'] for n in styles.findall(f'{S}numFmts/{S}numFmt')}
        sheet=ET.fromstring(book.read('xl/worksheets/sheet1.xml'))
        cells={n.attrib['r']:n for n in sheet.iter(S+'c')}
        formats=[int(xfs[int(cells[addr].attrib.get('s',0))].attrib['numFmtId']) for addr in addresses]
        return [custom.get(fmt,fmt) for fmt in formats]

def preview_parts(deck,page):
    with zipfile.ZipFile(deck) as pkg:
        slide=f'ppt/slides/slide{page-255}.xml'
        xml=ET.fromstring(pkg.read(slide))
        frame=next(n for n in xml.iter(P+'graphicFrame') if n.find('.//'+P+'oleObj') is not None)
        blip=frame.find('.//'+D+'blip')
        svg=blip.find('.//{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip')
        transform=frame.find(P+'xfrm')
        return (ET.fromstring(pkg.read(relationship(pkg,slide,svg.attrib[EMBED]))),
                pkg.read(relationship(pkg,slide,blip.attrib[EMBED])), transform)

def preview_values(deck,page):
    svg,_,_=preview_parts(deck,page)
    return [n.text for n in svg.iter('{http://www.w3.org/2000/svg}text')]

def check_preview(deck,page,labels):
    svg,emf,transform=preview_parts(deck,page)
    frame=transform.find(D+'ext')
    w,h=(int(frame.attrib[n])/12700 for n in ('cx','cy'))
    bounds=list(map(float,svg.get('viewBox').split()))
    assert bounds[:2]==[0,0] and abs(bounds[2]-w)<.002 and abs(bounds[3]-h)<.002
    assert svg.get('preserveAspectRatio')=='xMidYMid meet'
    text=list(svg.iter('{http://www.w3.org/2000/svg}text'))
    assert min(float(n.get('font-size')) for n in text)>=11
    assert set(labels)<=set(n.text for n in text)
    assert emf[40:44]==b' EMF'
    assert struct.unpack_from('<I',emf,48)[0]==len(emf)
    offset=0
    records=0
    strings=[]
    while offset<len(emf):
        tag,size=struct.unpack_from('<II',emf,offset)
        assert size>=8 and size%4==0 and offset+size<=len(emf)
        if tag==84:
            count,start=struct.unpack_from('<II',emf,offset+44)
            strings.append(emf[offset+start:offset+start+2*count].decode('utf-16-le'))
        offset+=size
        records+=1
    assert records==struct.unpack_from('<I',emf,52)[0]
    assert set(labels)<=set(strings)
    return w,h,[n.text or '' for n in text]

def rewrite_slide(before,after,slide,edit):
    with zipfile.ZipFile(before) as reader, zipfile.ZipFile(after,'w') as writer:
        for name in reader.namelist():
            data=reader.read(name)
            if name==slide:
                xml=ET.fromstring(data)
                edit(xml)
                data=ET.tostring(xml)
            writer.writestr(name,data)

def parts(deck,page):
    with zipfile.ZipFile(deck) as pkg:
        slide=f'ppt/slides/slide{page-255}.xml'
        xml=ET.fromstring(pkg.read(slide))
        native=xml.find('.//'+MC+'AlternateContent')
        choice=native.find(MC+'Choice')
        assert choice.get('Requires')=='v' and choice.nsmap['v']=='urn:schemas-microsoft-com:vml'
        source=choice.find(P+'oleObj')
        fallback=native.find(MC+'Fallback').find(P+'oleObj')
        assert source.attrib[RID]==fallback.attrib[RID]
        assert fallback.find(P+'embed') is not None and source.find(P+'pic') is None
        blip=fallback.find('.//'+D+'blip')
        emf=relationship(pkg,slide,blip.attrib[EMBED])
        assert emf.endswith('.emf') and pkg.read(emf)[40:44]==b' EMF'
        preview=blip.find('.//{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip')
        assert relationship(pkg,slide,preview.attrib[EMBED]).endswith('.svg')
        assert source.attrib['progId']=='Excel.Sheet.12' and source.find(P+'embed') is not None
        chart=relationship(pkg,slide,xml.find('.//'+C+'chart').attrib[RID])
        plot=ET.fromstring(pkg.read(chart))
        chart_book=relationship(pkg,chart,plot.find(C+'externalData').attrib[RID])
        source_book=relationship(pkg,slide,source.attrib[RID])
        assert chart_book!=source_book
        return plot,source_book,chart_book,pkg.read(source_book),pkg.read(chart_book)

with tempfile.TemporaryDirectory() as work:
    workbook=R/'examples/W27.xlsx'
    original=hashlib.sha256(workbook.read_bytes()).hexdigest()
    fake=Path(work)/'report.pptx'
    add_slides(R/'examples/Practice.pptx',fake)
    requests=[
        dict(sheet='周趋势',named='TrendBlock'),
        dict(named='ChannelTable'),
        dict(sheet='商品退款',named='RefundMix'),
        dict(sheet='售后',range='F2:G6'),
    ]
    sources=[]
    for index,request in enumerate(requests):
        grid=invoke('--test-workbook',workbook,**request)
        if index==0:
            assert grid['rows'][5][:3]==['W27',13205.4,3117.99]
            assert round(grid['rows'][5][3]*100,2)==23.61
            assert '13,205.40' in grid['preview'][5] and grid['formulas']==5
        page=258+index
        rows=grid['rows']
        pair=invoke('--test-revision',fake,op='pair_local',slideId=page,
                    workbook=dict(path=str(workbook),**request),kind='combo' if index in {0,2} else 'bar',
                    **(dict(secondary=len(rows[0])-1,secondaryFormat='0.00%') if index in {0,2} else {}))
        source,chart=pair['source'],pair['chart']
        assert source['rows']==chart['rows']==rows and source['id']==chart['sourceId']
        plot,*_=parts(fake,page)
        if index in {0,2}:
            assert plot.find('.//'+C+'lineChart'+'/'+C+'smooth').attrib['val']=='0'
            assert any(n.attrib.get('val')=='0' for n in plot.findall('.//'+C+'min'))
        sources.append((page,source['id'],chart['id']))
    page,source,chart=sources[0]
    original_plot,src_part,chart_part,src_before,chart_before=parts(fake,page)
    for content in (src_before,chart_before):
        assert cell_formats(content,'B6','D6')==[4,10]
    assert {'13,205.40','23.61%'}<=set(preview_values(fake,page))
    w,h,_=check_preview(fake,page,['13,205.40','23.61%'])
    assert 130<=h<=165 and w>2*h
    box_drift=Path(work)/'source-cache.pptx'
    def shift_native_cache(xml):
        frame=next(n for n in xml.iter(P+'graphicFrame') if n.find('.//'+P+'oleObj') is not None)
        for ole in frame.iter(P+'oleObj'):
            ole.set('imgW','4810125')
        picture=frame.find('.//'+P+'pic')
        picture.find('.//'+D+'off').set('x','400050')
        frame.find(P+'xfrm').find(D+'off').set('x','400050')
    rewrite_slide(fake,box_drift,'ppt/slides/slide3.xml',shift_native_cache)
    delta=invoke('--test-revision',fake,op='compare_anchor',slideId=page,id=source,later=str(box_drift),useLiveFrame=True)
    assert not delta['changedParts']
    assert set(d['kind'] for d in delta['slideChanges'])=={'ole_preview','ole_frame_bounds'}
    assert all(d['allowed'] and d['shapeId']==source for d in delta['slideChanges'])
    delta=invoke('--test-revision',fake,op='compare_anchor',slideId=page,id=source,later=str(box_drift),useLiveFrame=True,moveLiveFrame=True)
    assert delta['changedParts']==['ppt/slides/slide3.xml']
    assert any(d['kind']=='live_ole_geometry' and not d['allowed'] for d in delta['slideChanges'])
    chart_edit=Path(work)/'chart-edit.pptx'
    def change_other_shape(xml):
        shift_native_cache(xml)
        shape=next(n for n in xml.iter(P+'graphicFrame') if n.find('.//'+C+'chart') is not None)
        shape.find('.//'+P+'cNvPr').set('name','Changed chart title')
    rewrite_slide(fake,chart_edit,'ppt/slides/slide3.xml',change_other_shape)
    delta=invoke('--test-revision',fake,op='compare_anchor',slideId=page,id=source,later=str(chart_edit),useLiveFrame=True)
    assert delta['changedParts']==['ppt/slides/slide3.xml']
    assert any(d['shapeId']==chart and d['field'].endswith('/@name') and not d['allowed'] for d in delta['slideChanges'])

    wide=[['Month']+[f'Long metric {i}' for i in range(1,12)]]
    wide.extend([[f'M{i:02}']+[round(i*j/10,2) for j in range(1,12)] for i in range(1,50)])
    invoke('--test-revision',fake,op='add_ole',slideId=263,rows=wide)
    _,_,large=check_preview(fake,263,['M01','0.1'])
    assert any('50 行' in label and '12 列' in label for label in large)
    assert len(large)<50*12
    with zipfile.ZipFile(fake) as deck:
        slide='ppt/slides/slide3.xml'
        xml=ET.fromstring(deck.read(slide))
        blip=xml.find('.//{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip')
        image=relationship(deck,slide,blip.attrib[EMBED])
    preview_drift=Path(work)/'preview-drift.pptx'
    with zipfile.ZipFile(fake) as base, zipfile.ZipFile(preview_drift,'w') as out:
        for name in base.namelist():
            payload=base.read(name)
            if name==image:
                payload=payload.replace(b'13,205.40',b'13,205.400')
            out.writestr(name,payload)
    delta=invoke('--test-revision',fake,op='compare_anchor',slideId=page,id=source,later=str(preview_drift))
    assert not delta['changedParts'] and delta['bookkeepingParts']==[image]
    shared_before=Path(work)/'shared-before.pptx'
    shared_after=Path(work)/'shared-after.pptx'
    for base_file,out_file in ((fake,shared_before),(preview_drift,shared_after)):
        with zipfile.ZipFile(base_file) as base, zipfile.ZipFile(out_file,'w') as out:
            for name in base.namelist():
                payload=base.read(name)
                if name=='ppt/slides/_rels/slide4.xml.rels':
                    rels=ET.fromstring(payload)
                    ET.SubElement(rels,PKG+'Relationship',Id='rIdSharedPreview',
                                  Type=RID.split('}')[0][1:]+'/image',Target='../media/'+Path(image).name)
                    payload=ET.tostring(rels)
                out.writestr(name,payload)
    delta=invoke('--test-revision',shared_before,op='compare_anchor',slideId=page,id=source,later=str(shared_after))
    assert delta['changedParts']==[image] and not delta['bookkeepingParts']
    assert '562.9899999999998' not in preview_values(fake,259)
    assert '562.99' in preview_values(fake,259)
    reordered=invoke('--test-revision',fake,op='pair_local',slideId=262,kind='combo',columns=[1,4,2],
                     workbook=dict(path=str(workbook),named='TrendBlock'))
    assert reordered['source']['rows'][5]==['W27',0.23611477122995136,13205.4]
    assert cell_formats(parts(fake,262)[-2],'B6','C6')==[10,4]
    custom=next(cell for line in invoke('--test-workbook',workbook,named='RefundMix')['numberFormats'] for cell in line if cell and cell['code'])
    assert custom['code']=='0.0%'
    assert custom['code'] in cell_formats(parts(fake,260)[-2],'C2','C3','C4')
    new=invoke('--test-revision',fake,op='write_ole',slideId=page,id=source,start='B6',rows=[[13305.4]])
    assert new['rows'][5][1]==13305.4
    assert parts(fake,page)[-1]==chart_before
    assert cell_formats(parts(fake,page)[-2],'B6','D6')==[4,10]
    assert {'13,305.40','23.61%'}<=set(preview_values(fake,page))
    invoke('--test-revision',fake,op='preview_ole',slideId=page,id=source,x=40,y=120,w=355,h=310)
    with zipfile.ZipFile(fake) as deck:
        xml=ET.fromstring(deck.read('ppt/slides/slide3.xml'))
        frame=next(n for n in xml.iter(P+'graphicFrame') if n.find('.//'+P+'oleObj') is not None)
        assert int(frame.find('./'+P+'xfrm/'+D+'ext').attrib['cx'])==355*12700
    check_preview(fake,page,['13,305.40','23.61%'])
    checkpoint=Path(work)/'refresh-checkpoint.pptx'
    shutil.copyfile(fake,checkpoint)
    refreshed=invoke('--test-chart',fake,slideId=page,id=chart,sourceId=source,rows=new['rows'])
    assert refreshed['rows']==new['rows'] and refreshed['series'][-1]['axisGroup']==2
    assert parts(fake,page)[-2]==parts(checkpoint,page)[-2]
    assert parts(fake,page)[-1]!=parts(checkpoint,page)[-1]
    assert cell_formats(parts(fake,page)[-1],'B6','D6')==[4,10]
    replacement=invoke('--test-workbook',R/'examples/W28.xlsx',named='TrendBlock',headers=['周','净销售额','贡献额','贡献率'])
    assert replacement['rows'][5][0]=='W28' and replacement['rows'][5][1]==13305.4
    assert '表头' in invoke('--test-workbook',workbook,ok=False,named='TrendBlock',headers=['wrong'])['error']
    date=invoke('--test-workbook',workbook,sheet='售后',range='B2:B3')
    assert date['rows'][1][0]=='2026-06-29'
    assert '矩形' in invoke('--test-workbook',workbook,ok=False,sheet='周趋势',range='A1:B3,C6')['error']
    with zipfile.ZipFile(workbook) as valid, zipfile.ZipFile(Path(work)/'stale.xlsx','w') as stale:
        for filename in valid.namelist():
            payload=valid.read(filename)
            if filename=='xl/workbook.xml':payload=payload.replace(b'fullCalcOnLoad="0"',b'fullCalcOnLoad="1"')
            stale.writestr(filename,payload)
    assert '公式' in invoke('--test-workbook',Path(work)/'stale.xlsx',ok=False,named='TrendBlock')['error']
    assert hashlib.sha256(workbook.read_bytes()).hexdigest()==original
    if len(sys.argv)>1:shutil.copyfile(fake,sys.argv[1])
print('PASS four W27 regions through data_insert, mixed and reordered number formats, preview, geometry, XLSX separation, refresh/rollback, W28 and formula cache')
