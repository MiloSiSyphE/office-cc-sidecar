"""Exercise the actual named pipe relay using a short-lived test CLI, never a remote account."""
import tempfile,os,sys,subprocess,json,pathlib
if os.name=='nt':raise SystemExit('Use a Unix test machine for this simulated CLI.')
root=pathlib.Path(__file__).resolve().parents[1]
with tempfile.TemporaryDirectory() as temp:
    fake=pathlib.Path(temp)/'claude'
    fake.write_text('''#!/usr/bin/env python3
import json, subprocess, sys
from pathlib import Path
context=json.load(sys.stdin)
assert context['access']=='read only'
cfg=json.load(open(sys.argv[sys.argv.index('--mcp-config')+1]))['mcpServers']['ppt_live']
assert '--pipe' in cfg['args']
p=subprocess.Popen([cfg['command'],*cfg['args']],stdin=subprocess.PIPE,stdout=subprocess.PIPE,text=True)
def invoke(name,args):
    print(json.dumps(dict(jsonrpc="2.0",id=1,method='tools/call',params=dict(name=name,arguments=args))),file=p.stdin,flush=True)
    return json.loads(p.stdout.readline())['result']
assert invoke('chart_create',{'rows':[['m','x'],['q',1]]})['isError']
for name,args in [('selection_read',{}),('layout_preview',{'mode':'bottom','optical':True}),('chart_read',{}),('template_read',{}),('preferences_read',{})]:
    assert 'hello' in invoke(name,args)['content'][0]['text']
for name,args in [('template_add',{}),('excel_pair',{'rows':[['m','x'],['q',1]]}),('layout_align',{'mode':'bottom'}),('chart_open',{}),('excel_open',{}),('style_saved_apply',{})]:
    assert invoke(name,args)['isError']
p.stdin.close()
assert p.wait(timeout=5)==0
print(json.dumps({'type':'result','result':'verified relay'}))
''')
    fake.chmod(0o700)
    env={**os.environ,'PATH':temp+os.pathsep+os.environ['PATH']}
    subprocess.run(['dotnet',str(root/'bridge-win/bin/Debug/net8.0/PowerPointComBridge.dll'),'--test-pipe',temp],env=env,timeout=25,check=True)
    assert not list(pathlib.Path(temp).glob('*.json'))
