"""No Office required. Apply every chart operation to a disposable real presentation."""
import tempfile, shutil, subprocess as sp, json, zipfile, io, sys, pathlib, xml.etree.ElementTree as ET
root=pathlib.Path(__file__).resolve().parents[1]
d=tempfile.TemporaryDirectory()
folder=pathlib.Path(sys.argv[1]) if len(sys.argv)>1 else pathlib.Path(d.name)
folder.mkdir(parents=True,exist_ok=True)
sample=root/'examples/Practice.pptx'
def write(deck,**args):
    r=sp.run(['dotnet',str(root/'bridge-win/bin/Debug/net8.0/PowerPointComBridge.dll'),'--test-chart',str(deck)],input=json.dumps(args).encode(),capture_output=True)
    assert r.returncode==0,r.stderr.decode()
    return json.loads(r.stdout)
rows=[['Quarter','Orders','Rate'],['Q1',310,'12%'],['Q2',515,'14%'],['Q3',680,'18%']]
for kind in ['column','line','bar','area','stacked','stackedBar','scatter','combo','pie','doughnut']:
    deck=folder/(kind+'.pptx')
    shutil.copyfile(sample,deck)
    grid=rows if kind not in ('pie','doughnut','scatter') else [r[:2] for r in rows]
    if kind=='scatter':grid=[grid[0],*[ [i,r[1]] for i,r in enumerate(grid[1:]) ]]
    args=dict(title='Quarterly orders',labels=True,kind=kind,colors=['#295AAF','#42A0AB'],rows=grid)
    if kind=='combo':args.update(secondary=2,sourceId=4,secondaryFormat='0.0%')
    result=write(deck,**args)
    assert result['kind']==kind and result['rows'][1][1]==310
    if kind=='combo':assert result['series'][1]['axisGroup']==2 and result['sourceId']==4
    if kind=='column':
        paired=write(deck,rows=rows,sourceId=4,secondary=2,kind='combo')
        primary=write(deck,rows=[[501]],start='B2',id=result['id'])
        assert primary['rows'][1][1]==501 and primary['rows'][2][1]==515
        smaller=write(deck,rows=[['Quarter','Orders'],['Q1',501],['Q2',515]],id=result['id'])
        assert smaller['range']=='A1:B3' and len(smaller['series'])==1
        other=write(deck,rows=[rows[0],['Q1',720,'12%'],*rows[2:],['Q4',801,'22%']],id=paired['id'])
        assert other['rows'][1][1]==720 and other['sourceId']==4 and other['series'][1]['axisGroup']==2 and other['range']=='A1:C5'
        with zipfile.ZipFile(deck) as ppt:
            nums=[]
            for path in ppt.namelist():
                if not path.startswith('ppt/embeddings/Live'):continue
                with zipfile.ZipFile(io.BytesIO(ppt.read(path))) as book:
                    nums.append(float(ET.fromstring(book.read('xl/worksheets/sheet1.xml')).find('.//{*}c[@r="B2"]/{*}v').text))
            assert sorted(nums)==[501,720]
    print('PASS',kind)
p=folder/'patch.pptx'
shutil.copyfile(sample,p)
g=write(p,rows=[[160]],slideId=256,id=4,start='B5')
assert g['rows'][4]==['4月',160,130]
with zipfile.ZipFile(p) as ppt:
    with zipfile.ZipFile(io.BytesIO(ppt.read('ppt/embeddings/Orders.xlsx'))) as book:
        assert b'A12' in book.read('xl/worksheets/sheet1.xml')
print('PASS original chart patched, outside cell preserved')

def revision(deck, op, *, slideId, id, allow_error=False, **args):
    cmd = ['dotnet', str(root/'bridge-win/bin/Debug/net8.0/PowerPointComBridge.dll'), '--test-revision', str(deck)]
    case = dict(op=op, slideId=slideId, id=id, **args)
    run = sp.run(cmd, input=json.dumps(case).encode(), capture_output=True)
    data = json.loads(run.stdout)
    assert (run.returncode == 1 if allow_error else run.returncode == 0), data
    return data

# Apply v1.3.0's crash sequence to a fresh native chart, leaving the XLSX byte-identical.
deck = folder/'conversion.pptx'
shutil.copyfile(sample, deck)
item = write(deck, rows=rows, kind='column', title='Quarterly orders', colors=['#295AAF','#42A0AB'], legend=True)
write(deck, id=item['id'], rows=[[501]], start='B2')
short_rows = [['Quarter','Orders'],['Q1',501],['Q2',515]]
write(deck, id=item['id'], rows=short_rows)

def embeddings(path):
    with zipfile.ZipFile(path) as ppt:
        return {key:ppt.read(key) for key in ppt.namelist() if key.startswith('ppt/embeddings/')}

before = embeddings(deck)
result = revision(deck, 'restyle', slideId=257, id=item['id'], kind='line', legend=False)
assert result['kind']=='line' and result['rows']==short_rows and result['range']=='A1:B3'
assert embeddings(deck)==before
with zipfile.ZipFile(deck) as ppt:
    chart = next(ET.fromstring(ppt.read(key)) for key in ppt.namelist()
                 if key.startswith('ppt/charts/chart') and key.endswith('.xml')
                 and b'Quarterly orders' in ppt.read(key))
    assert chart.find('.//{*}lineChart') is not None and chart.find('.//{*}legend') is None
print('PASS conversion after shrink preserved embedded workbook bytes and applied legend preference')

# Optional real Office-authored OLE fixture from a published QA run. It has
# the reported blank worksheet and two separate chart workbooks.
if len(sys.argv)>2:
    original=pathlib.Path(sys.argv[2])
    deck=folder/'ole-qa-copy.pptx'
    shutil.copyfile(original, deck)
    before=embeddings(deck)
    assert revision(deck,'read_ole',slideId=257,id=3)['rows']==[[None]]
    revision(deck,'seed_native_ole',slideId=257,id=3,rows=rows)
    seeded=revision(deck,'read_ole',slideId=257,id=3)
    assert '已有数据' in revision(deck,'seed_native_ole',slideId=257,id=3,rows=rows,allow_error=True)['error']
    assert seeded['range']=='A1:C4' and seeded['rows'][3]==['Q3',680,.18]
    revision(deck,'write_ole',slideId=257,id=3,start='B2',rows=[[720]])
    revision(deck,'write_ole',slideId=257,id=3,start='A5',rows=[['Q4',801,'22%']])
    after=revision(deck,'read_ole',slideId=257,id=3)
    assert after['range']=='A1:C5' and after['rows'][0]==rows[0] and after['rows'][1:]==[
        ['Q1',720,.12],['Q2',515,.14],['Q3',680,.18],['Q4',801,.22]]
    after_books=embeddings(deck)
    assert [name for name in before if before[name]!=after_books[name]]==['ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx']
    assert revision(deck,'read_ole',slideId=257,id=4,allow_error=True).get('error')
    assert write(deck,slideId=257,id=4,sourceId=3,rows=after['rows'])['rows']==after['rows']
    assert revision(deck,'read_ole',slideId=257,id=3)==after
    print('PASS Office-authored OLE: initial seed, two durable patches, independent chart refresh')


    # Reproduce formatting as encountered on a real PowerPoint-authored OLE.
    # Replace only the synthetic data in the known blank workbook relationship.
    from openpyxl import Workbook
    from openpyxl.styles import Font
    native=folder/'ole-preview-qa-copy.pptx'
    work=Workbook()
    # Keep the synthetic workbook's default font to the subset checked by
    # the Open XML SDK used by this fixture validator.
    work._fonts[0]=Font()
    work.active.append(['Week','Amount','Ratio'])
    work.active.append(['W27',13205.4,.208901])
    work.active['B2'].number_format='#,##0.00'
    work.active['C2'].number_format='0.0%'
    book=io.BytesIO()
    work.save(book)
    with zipfile.ZipFile(original) as zin,zipfile.ZipFile(native,'w',zipfile.ZIP_DEFLATED) as out:
        for entry in zin.namelist():
            data=book.getvalue() if entry=='ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx' else zin.read(entry)
            out.writestr(entry,data)
    revision(native,'preview_ole',slideId=257,id=3,w=355)
    with zipfile.ZipFile(native) as ppt:
        preview=next(ppt.read(name).decode() for name in ppt.namelist() if name.startswith('ppt/media/LiveSheet') and name.endswith('.svg'))
        assert '13,205.40' in preview and '20.9%' in preview and '0.208901' not in preview
    assert embeddings(native)['ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx']==book.getvalue()
    print('PASS native OLE preview retained Excel percent precision and grouped currency values')
