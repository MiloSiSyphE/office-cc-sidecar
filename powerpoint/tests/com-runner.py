"""Run the embedded driver under pwsh with two stand-in COM pages sharing shape IDs."""
from pathlib import Path
import subprocess, json
driver = (Path(__file__).resolve().parents[1]/'bridge-win/ComRunner.ps1').read_text()
line = "$ppt = [Runtime.InteropServices.Marshal]::GetActiveObject('PowerPoint.Application')"
assert line in driver
driver = driver.replace(line, r"""
$pages = [pscustomobject]@{Map=@{}}
foreach ($n in @(256,257)) {
    $sh = [pscustomobject]@{Count=1;Object=[pscustomobject]@{Id=23;Left=$n;Name=''}}
    $sh | Add-Member ScriptMethod Item { param($i) if ($i -eq 1) { $this.Object } }
    $pages.Map[$n] = [pscustomobject]@{SlideID=$n;Shapes=$sh}
}
$pages | Add-Member ScriptMethod FindBySlideID { param($n) $this.Map[$n] }
$ppt=[pscustomobject]@{ActivePresentation=[pscustomobject]@{Slides=$pages;FullName='C:\工作\QA.pptx';ReadOnly=$payload.readOnly}}
""")
ref1=dict(slideId=256,ids=[23],refNo=1)
ref5=dict(slideId=257,ids=[23],refNo=5)
fixture=dict(refs=[ref1,ref5],target=ref5,readOnly=0,path=r'c:\工作\QA.pptx',rows=[['标题'],['测试 "引号"']])
def run(script, error=None, **options):
    text=json.dumps({**fixture, **options, 'script':script},ensure_ascii=False)
    p=subprocess.run(['pwsh','-NoLogo','-NoProfile','-NonInteractive','-Command',driver],
                     text=True,encoding='utf-8',input=text,capture_output=True,timeout=12)
    if error:
        assert p.returncode and error in p.stderr and not p.stdout,(p.stderr,p.stdout)
        return
    assert p.returncode==0,p.stderr
    return json.loads(p.stdout)['output']
assert run("""$shapes[0].Name=$rows[1][0]
$refs[5].Shapes[0].Left=$refs[1].Shapes[0].Left+11
@{source=$refs[1].Shapes[0].Left; dest=$shapes[0].Left; name=$refs[5].Shapes[0].Name; page=$slide.SlideID}""")==[
    dict(source=256,dest=267,name='测试 "引号"',page=257)]
assert run('$shapes.Count',target=dict(slideId=257,ids=[]))==[0]
for message,kwargs in [('writable working copy',dict(path='other.pptx')),
                      ('writable working copy',dict(readOnly=-1)),
                      ('Unknown shape ID',dict(refs=[dict(slideId=257,ids=[25],refNo=3)])),
                      ('Unknown slide ID',dict(target=dict(slideId=999,ids=[])))]:
    run("throw 'never execute'",message,**kwargs)
run("$deck.FullName='other.pptx'",'writable working copy')
print('PASS cross-slide IDs, UTF-8, empty selection, mismatched/readonly decks, stale refs and changed binding')
