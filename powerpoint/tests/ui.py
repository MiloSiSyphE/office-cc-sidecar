"""Conversation acceptance tests with the local Tauri boundary substituted."""
import os,sys,threading,http.server,functools,pathlib
from playwright.sync_api import sync_playwright
root=pathlib.Path(__file__).resolve().parents[1]
class Quiet(http.server.SimpleHTTPRequestHandler):
    def log_message(self,*args):pass
http=http.server.ThreadingHTTPServer(('127.0.0.1',0),functools.partial(Quiet,directory=str(root)))
threading.Thread(target=http.serve_forever,daemon=True).start()
fixture="""
window.events={};window.ops=[];
window.info={version:'1.4.4',claude:true,tools:56,bound:false,profile:{},history:[]};
window.slide={name:'经营分析-Live-abcd12.pptx',total:2,slideId:257,slideIndex:2,shapes:[4,6,8,10].map((id,i)=>({id,kind:'文本',name:'数字 '+(i+1)}))};
window.__TAURI__={event:{listen:async(k,f)=>events[k]=f},core:{invoke:async(name,{op,args,title,mode,kind})=>{
 if(name==='dock'){window.dockMode=mode;events.bridge({payload:{event:'docking',data:mode==='pause'?'paused':'docked'}});return true;}
 if(name==='picker')return kind==='xlsx'?'W27.xlsx':kind==='image'?'figure.png':kind==='template'?'Brand.potx':kind==='save_zip'?'trace.zip':'example.pptx';
 ops.push({op,args});
 switch(op){
 case 'inspect_workbook':return {name:'W27.xlsx',sheets:['周趋势','渠道'],areas:[{name:'TrendBlock',sheet:'周趋势',range:'A1:C6'}]};
 case 'read_workbook':return {name:'W27.xlsx',path:args.path,sheet:args.sheet,range:'A1:C2',columns:[1,2,3],headers:['周','金额','比例'],rows:[['周','金额','比例'],['W27',13205.4,0.2361]],preview:[['周','金额','比例'],['W27','13,205.40','23.61%']],rowCount:2,columnCount:3,formulas:1};
 case 'status':return info;
 case 'open_documents':return [{key:'fixed-window-A',name:'同名.pptx',path:'C:/One/同名.pptx',window:1},{key:'fixed-window-B',name:'同名.pptx',path:'C:/Two/同名.pptx',window:2}];
 case 'connect_document':
   info={...info,original:true,bound:true,path:'C:/Two/同名.pptx',undo:0};
   return {status:info,selection:slide,overview:{slides:[{count:2},{count:9}]}};
 case 'tools':return [{name:'layout_preview'},{name:'data_insert'}];
 case 'selection_read':return slide;
 case 'selection_refs':return {current:slide,targets:window.multi||[slide]};
 case 'preferences':info.profile={...info.profile,...args.profile};info.prefs=args.text;return info;
 case 'template_choose':info.profile.templateName=args.path;return {};
 case 'new':if(window.fail){window.fail=false;info.pending='Pending.pptx';throw Error('模拟绑定失败');}
 case 'open':case 'rewind':case 'attach':case 'reconnect':
   info.pending=null;info.original=false;info.bindingLost=false;info.bound=true;info.path=slide.name;info.history=[];info.undo=0;
   return {status:info,selection:slide,overview:{slides:[{count:2},{count:9}]}};
 case 'chat':
   const custom=args.prompt.includes('替代文字');
   const tools=custom?['powershell_com','slide_read']:args.rows?['data_insert','chart_read']:args.allow?['layout_preview','layout_align','slide_read']:['layout_preview'];
   for(const op of tools)events.bridge({payload:{event:'progress',data:{op,script:op==='powershell_com'?"$refs[4].Shapes[0].AlternativeText = '季度订单量'":null}}});
   if(window.refuse){window.refuse=false;throw Error('模拟失败');}
   info.undo=1;return {tools,answer:custom?'已将第 2 页副标题的替代文字设为「季度订单量」，可见文字和位置保持原样。':args.rows?'已创建图表。':args.allow?'已对齐 4 个数字，月份标签保持原位。':'以第一个数字为准，另外三个向下 6.05 pt、向上 6.70 pt、向下 8.96 pt。没有移动对象。'};
 default:return {};
 }
}}};
"""
with sync_playwright() as p:
 b=p.chromium.launch(executable_path=os.environ.get('CHROMIUM','/usr/bin/chromium'),args=['--no-sandbox'])
 page=b.new_page(viewport={'width':438,'height':785},device_scale_factor=1.5)
 page.set_default_timeout(3500);errors=[]
 page.on('pageerror',lambda e:errors.append(str(e)))
 page.add_init_script(script=fixture)
 url='http://127.0.0.1:'+str(http.server_port)
 page.goto(url+'/src/')
 def shot(name):
    if len(sys.argv)>1:
        page.mouse.move(0,0)
        page.evaluate("document.getElementById('notice').hidden=true")
        page.screenshot(path=sys.argv[1]+'/'+name+'.png')
 def click(action):page.locator('[data-do="'+action+'"]:visible').first.click()
 def last(op):
    page.wait_for_function("ops.some(x=>x.op==='"+op+"')")
    return page.evaluate("ops.filter(x=>x.op==='"+op+"').at(-1).args")
 def send(prompt):
    page.locator('#ask').fill(prompt);page.locator('#ask').press('Enter')
 def accept():page.locator('#confirm button[value=yes]').click()
 def wait():page.wait_for_function("!document.querySelector('#ask').disabled")
 assert page.locator('nav').count()==0 and page.locator('#ask').is_visible()
 contact=page.locator('footer #contact')
 assert contact.is_visible() and contact.inner_text()=='Contact：Milo Zhuang'
 assert page.locator('#file').inner_text()=='PowerPoint Live'
 shot('home')
 click('files');click('logs');assert last('logs')['path']=='trace.zip'
 page.evaluate("window.fail=true");click('new');click('reconnect')
 assert last('reconnect')=={} and page.evaluate('dockMode')=='split'
 click('follow');assert page.evaluate('dockMode')=='pause'
 click('follow');shot('selection')
 page.locator('#allow').uncheck()
 send('以第一个为准，预览这四个数字的光学底对齐。');accept()
 page.wait_for_selector('article.answer')
 assert last('chat')['allow']==False and last('chat')['pinned']['slideId']==257
 page.locator('#allow').check();send('按刚才的方案应用，月份别动。')
 page.locator('article.answer').nth(1).wait_for();wait()
 assert page.locator('.trace').last.locator('small').text_content().count('layout_align')==1
 shot('chat')
 page.evaluate('events.reference({})')
 page.wait_for_selector('#refs .chip')
 page.evaluate("slide={...slide,slideId:256,slideIndex:1,shapes:[{id:4,kind:'图表',name:'订单量'}]}; events.bridge({payload:{event:'selection',data:slide}})")
 click('pin')
 assert page.locator('#refs .chip').count()==2
 page.evaluate("""()=>{const dt=new DataTransfer();dt.setData('text/plain',LiveData.tsv(LiveData.example));document.querySelector('#ask').dispatchEvent(new ClipboardEvent('paste',{clipboardData:dt,bubbles:true,cancelable:true}));}""")
 page.locator('#source').select_option('excel_pair')
 page.locator('#refs [data-do=sheet]').click();assert '142' in page.locator('#grid').input_value()
 click('keepSheet');page.locator('#ask').fill('按引用 2 的配色，在新页用这份数据做柱形图。左边保留能双击的 Excel 源表。')
 shot('excel')
 click('send');wait()
 turn=last('chat');assert turn['source']=='excel_pair' and turn['rows'][4][1]=='142' and [r['slideId'] for r in turn['references']]==[257,256]
 assert not page.evaluate("ops.some(a=>['layout_align','excel_pair','chart_create','text_add'].includes(a.op))")
 assert page.locator('#refs .chip').count()==2
 page.locator('#refs [data-remove="0"]').click()
 page.locator('#refs [data-ref="2"]').click()
 assert page.locator('#ask').input_value()=='@2 '
 page.evaluate("slide={...slide,slideId:257,slideIndex:2,shapes:[{id:4,name:'标题'},{id:8,name:'副标题'}]}")
 click('attachMenu');click('splitRefs')
 assert [e.get_attribute('data-ref') for e in page.locator('[data-ref]').all()]==['2','3','4']
 send('将 @4 的替代文字设为「季度订单量」，保留可见文字。');wait()
 assert 'AlternativeText' in page.locator('.trace').last.locator('pre').text_content()
 page.locator('.trace').last.locator('summary').click()
 page.evaluate("document.querySelector('#timeline').scrollTop=10000")
 shot('powershell')
 page.locator('.trace').last.locator('summary').click()
 assert [r['refNo'] for r in last('chat')['references']]==[2,3,4]
 page.evaluate("window.multi=[{slideId:256,slideIndex:1,shapes:[]},{slideId:257,slideIndex:2,shapes:[]}]")
 click('pin');click('pin')
 assert page.locator('#refs .chip').count()==5
 shot('references')
 click('attachMenu');click('clearRefs')
 assert not page.locator('#refs .chip').count()
 click('attachMenu');click('image');click('attachMenu');click('template')
 page.evaluate("window.refuse=true");send('加上这张图');page.wait_for_selector('article.error')
 assert page.locator('#ask').input_value()=='加上这张图' and last('chat')['imagePath']=='figure.png'
 send('再插入一次');wait()
 assert last('chat')['allow'] and not page.evaluate("ops.some(x=>x.op==='approve')")
 click('settings');page.locator('#step').fill('1.5');page.locator('#defaultSource').select_option('excel_pair');click('store')
 assert last('preferences')['profile']['step']==1.5
 click('rewind');accept();page.wait_for_selector('#ready')
 click('files');click('connect')
 page.locator('#openDocuments button[value=cancel]').click()
 last('cancel_selection')
 assert not page.evaluate("ops.some(o=>o.op==='connect_document')")
 click('files');click('connect')
 page.locator('#documentList button').nth(1).click()
 page.wait_for_function("document.getElementById('modeLabel').textContent==='只读'")
 assert last('connect_document')=={'key':'fixed-window-B'} and page.locator('#allow').is_disabled()
 send('只读检查当前原件')
 page.locator('article.answer').first.wait_for();wait()
 assert last('chat')['allow']==False
 page.evaluate("events.bridge({payload:{event:'selection',data:{lost:true,error:'目标关闭'}}})")
 assert '重新连接' in page.locator('#selected').inner_text()
 click('attachMenu');click('localExcel')
 page.locator('#localNamed').select_option('TrendBlock')
 click('previewExcel')
 assert '13,205.40' in page.locator('#localPreview').inner_text()
 click('keepExcel')
 assert "周趋势!A1:C2" in page.locator('#refs').inner_text()
 page.locator('[data-replace-data]').click()
 click('keepExcel')
 assert last('read_workbook')['headers']==['周','金额','比例']
 for width,height in [(355,455),(390,655),(520,900)]:
    page.set_viewport_size({'width':width,'height':height})
    assert contact.is_visible()
    note=contact.bounding_box()
    assert 0<=width-note['x']-note['width']<=26 and 0<=height-note['y']-note['height']<=10.5
    assert page.evaluate("document.documentElement.scrollWidth<=innerWidth&&document.querySelector('#send').getBoundingClientRect().right<=innerWidth"),width
    click('settings');click('close')
 assert not errors,errors
 print("UI passed",page.evaluate("ops.length"),"calls")
 page.goto(url+'/Tutorial.html')
 links=page.locator('#nav a').evaluate_all('els=>els.map(x=>x.hash)')
 assert '#templates' in links and '#prefs' in links and '#blank' in links
 for link in links:
    page.evaluate('(link)=>location.hash=link',link)
    page.wait_for_function('(link)=>document.querySelector("#nav [aria-current=page]").hash===link',arg=link)
    assert page.locator('article h1').inner_text()
    assert page.locator('[data-copy=prompt]').count()==1
    assert all(x in links for x in page.locator('article a[href^="#"]').evaluate_all('els=>els.map(x=>x.hash)'))
    if link=='#sync':
        page.locator('#b5').fill('160');page.locator('#simulate').click()
        assert '160' in page.locator('#simStatus').inner_text()
 assert not errors,errors
 print('Tutorial passed',len(links),'lessons')
 b.close()
http.shutdown()
