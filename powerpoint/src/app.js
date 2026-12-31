'use strict';
const $=id=>document.getElementById(id);
const {parse,tsv,escape:esc}=LiveData;
const bridge=window.__TAURI__;
const invoke=(name,args)=>bridge.core.invoke(name,args);
const request=(op,args={})=>invoke('request',{op,args});
const picker=kind=>invoke('picker',{kind});
const icon=name=>'<svg aria-hidden="true"><use href="icons.svg#'+name+'"></use></svg>';
const show=(id,on)=>$(id).hidden=!on;
const text=(id,v)=>$(id).textContent=v;
const nameOf=path=>path?.split(/[\\/]/).pop()||'';
const basename=s=>nameOf(s).replace(/-Live-[0-9a-f]{6}\.pptx$/i,'.pptx');
const onOff=(id,on)=>$(id).checked=on;
const attachName=rows=>'Excel · '+rows.length+' 行 × '+rows[0].length+' 列';
const titles={powershell_com:'通过 PowerShell 操作 PowerPoint',selection_read:'核对当前选区',presentation_read:'了解文稿结构',slide_read:'读取页面对象',chart_read:'核对图表源数据',chart_update:'更新内嵌工作簿',chart_create:'创建可编辑图表',chart_style:'调整图表格式',chart_detail:'调整图表细节',chart_sync:'从源表刷新图表',excel_chart:'从选中工作表制图',excel_pair:'嵌入 Excel 表对象并制图',excel_blank:'插入空白 Excel 表',excel_read:'读取 Excel 源表',excel_update:'更新源表单元格',excel_create:'嵌入工作表',layout_preview:'测量对齐位移',layout_align:'应用对齐',layout_audit:'检查页面排版',layout_transform:'调整对象位置与尺寸',style_extract:'提取样式',style_apply:'应用样式',style_remember:'记住对象样式',template_read:'读取母版与版式',template_apply:'套用版式',template_reuse:'复用参考页',template_add:'按版式新增页',template_remember:'记住默认版式',preferences_read:'读取偏好',slide_add:'新增页面',slide_goto:'定位页面',shape_select:'定位对象',shape_add:'添加形状',text_add:'添加文本',text_edit:'修改文字',data_insert:'使用所附数据',picture_insert:'插入所附图片',table_add:'创建表格',table_edit:'修改表格',delete_selected:'删除对象',delete_slide:'删除页面',template_deck:'应用模板'};
let status={},selection=null,refs=[],nextRef=1,rows=null,imagePath=null,following=true,running=false,working=false,steps=[],scripts=[],progress=null,noticeTimer,lastPath='';
let dataRefs=[],workbookDraft=null,replacing=null,sourceStatus=null,completed=[],planLines=[],clarifying=null;

const describe=s=>'第 '+s.slideIndex+' 页 · '+(s.shapes?.length===1?s.shapes[0].name:s.shapes?.length?s.shapes.length+' 个对象':'整页');
const srcLabel=()=>$('source').value?$('source').selectedOptions[0].textContent:'';
const profile=()=>status.profile||{};
function notice(message,error=false){
 clearTimeout(noticeTimer);text('notice',String(message?.message||message));$('notice').className=error?'error':'';
 const container=document.querySelector('dialog[open]')||document.body;container.append($('notice'));
 show('notice',true);noticeTimer=setTimeout(()=>show('notice',false),error?7000:3000);
}
function confirmAction(title,message){
 const d=$('confirm');text('confirmTitle',title);text('question',message);d.returnValue='cancel';
 return new Promise(resolve=>{d.onclose=()=>resolve(d.returnValue==='yes');d.showModal();});
}
function add(tag,css,value){
 const e=document.createElement(tag);e.className=css;e.textContent=value;$('conversation').append(e);show('empty',false);
 scrollEnd();return e;
}
function scrollEnd(){$('timeline').scrollTop=$('timeline').scrollHeight;}
function message(prompt,labels=[]){
 const article=add('article','user',prompt);
 if(labels.length){const line=document.createElement('small');line.textContent=labels.join('　·　');article.prepend(line);}
 scrollEnd();
}
function answer(value){
 const e=add('article','answer','');
 e.innerHTML=esc(value).replace(/\*\*([^*\n]+)\*\*/g,'<strong>$1</strong>').replace(/\x60([^\x60\n]+)\x60/g,'<code>$1</code>');
 scrollEnd();
}
function trace(ops=[],code=[]){
 if(!ops.length)return;
 const d=add('details','trace','');
 const summary=document.createElement('summary'),list=document.createElement('small');
 summary.textContent=ops.length+' 次 PowerPoint 工具调用';
 list.textContent=ops.map(op=>(titles[op]||'PowerPoint 操作')+'  ·  '+op).join('\n');d.append(summary,list);
 for(const source of code){
  const pre=document.createElement('pre');pre.textContent=source;d.append(pre);
 }
}
function updateStatus(s){
 status=s;$('undo').disabled=running||!s.undo;
 text('filename',basename(s.path));show('filename',!!s.path);$('file').title=s.path||'工作副本与导出';
 text('path',s.pending||s.path||'尚未打开文稿');show('recover',!!s.pending);
 text('pending',s.pending?'待固定 · '+nameOf(s.pending):'');
 $('allow').disabled=running||!!s.original;updateMode();
 text('cli',s.claude?'Claude Code':'未找到 Claude Code');$('cli').classList.toggle('ok',!!s.claude);
 text('info',(s.claude?'已找到本机 Claude Code。':'请先安装并登录 Claude Code，再重新启动。')+'版本 '+s.version+'。全工具模式不逐次询问。只读模式关闭本机命令并限制 PPT 写入。');
 text('templateName',profile().templateName||'使用当前文稿的母版和版式。');
 text('storedStyle',profile().style?'已保存 '+Object.keys(profile().style).length+' 项样式。':'可在对话中说“记住这个标题的字体和字号”。');
 show('welcome',!s.bound);show('ready',s.bound);show('target',s.bound);
 show('empty',!$('conversation').children.length);
 if(!s.bound)text('hint','先打开文稿，也可直接输入后新建副本');
 else text('hint','Enter 发送　Shift + Enter 换行');
 renderRefs();
}
function observe(s,force=false){
 if(!force&&!$('auto').checked&&selection&&!s?.error)return;
 if(s?.lost){status.bindingLost=true;text('summary','文稿连接已失效');if(following)invoke('dock',{mode:'pause'}).catch(()=>{});}
 selection=s;
 text('selected',s?.slideId?describe(s):s?.lost?'请选择文稿重新连接':s?.error?'等待 PowerPoint 恢复':'等待选区');
 $('selection').title=s?.shapes?.map(o=>o.name+' #'+o.id).join('\n')||'引用此页 · Alt + L';
 const shapes=s?.shapes||[],one=shapes[0],kind=one?.kind;
 let greeting='想怎么改这一页？',idea='把这一页整理成左右两栏，沿用现有标题样式，保留所有数字。';
 if(s?.total===1&&!shapes.length&&status.empty)idea='做一页季度汇报封面，标题为「经营回顾」，右下角留出日期。';
 if(shapes.length>1){greeting='已选中 '+shapes.length+' 个对象';idea='以第一个为准，把这几个对象按可见底边对齐，再水平等距排开。';}
 else if(one){greeting='已选中'+kind;idea=kind==='图表'?'把这张图改成折线图，保留数据和配色，只在末尾标注数值。':kind==='Excel 表'?'用这张表画一张实际与目标对比图，保留源表，图放在右边。':'把这个标题缩短到 15 个字以内，沿用第一页标题的字体和颜色。';}
 text('greeting',greeting);text('idea','“'+idea+'”');text('lead',status.claude?'可以直接告诉 Claude，例如':'请安装并登录本机 Claude Code，重启侧栏后再发送。');
}
function renderRefs(){
 const box=$('refs');box.replaceChildren();
 function chip(label,key,edit=false,refNo=0){
  const tag=document.createElement('div');tag.className='chip';tag.title=label;
  tag.innerHTML=(edit?'<button data-do="sheet">'+esc(label)+'</button>':'<span>'+esc(label)+'</span>')+'<button data-remove="'+key+'" title="移除">'+icon('x')+'</button>';if(refNo){
   const b=document.createElement('button');b.dataset.ref=refNo;b.textContent=label;
   b.title='点击插入 @'+refNo+' · '+label;tag.firstElementChild.replaceWith(b);
   if(refs[key]?.missing){tag.classList.add('expired');b.disabled=true;}
  }
  box.append(tag);
 }
 show('clearRefs',refs.length+dataRefs.length>0);
 refs.forEach((s,i)=>chip('@'+s.refNo+' · '+(s.missing?'已失效 · ':'')+describe(s),i,false,s.refNo));
 dataRefs.forEach((item,i)=>chip('@'+item.refNo+' · '+item.sheet+'!'+item.range,'data'+i,false,item.refNo));
 for(const b of box.querySelectorAll('[data-remove^="data"]')){
  const i=Number(b.dataset.remove.slice(4));
  const change=document.createElement('button');
  change.textContent='换表';change.dataset.replaceData=i;
  change.title='换文件或重新读取此区域';
  b.before(change);
 }
 for(const b of box.querySelectorAll('[data-remove]')){
  if(!/^\d+$/.test(b.dataset.remove))continue;
  const pin=refs[Number(b.dataset.remove)];
  if(!pin||pin.missing)continue;
  const locate=document.createElement('button');
  locate.textContent='定位';locate.dataset.locate=pin.refNo;locate.title='在 PowerPoint 中定位此引用';b.before(locate);
 }
 $('ask').placeholder=refs.length>1?'例如，把 @'+refs[0].refNo+' 的样式用到 @'+refs[1].refNo:'输入要求，或直接粘贴 Excel 数据…';
 if(rows)chip(attachName(rows),'rows',true);
 if(imagePath)chip(nameOf(imagePath),'image');
 if(profile().templateName&&status.bound)chip('模板 · '+profile().templateName,'template');
 $('dataChoice').classList.toggle('active',!!$('source').value);
}
function updateMode(){text('modeLabel',!status.original&&$('allow').checked?'全工具':'只读');}
function resetInputs(keepRefs=false){clarifying=null;if(!keepRefs){refs=[];}rows=null;imagePath=null;$('source').value=profile().source||'';renderRefs();}
function refreshDock(mode){
 text('dockText',({waiting:'待连接',docked:'已贴合',moving:'贴合中',paused:'已暂停',minimized:'已最小化',detached:'重新贴合'})[mode]||'贴合');
 $('dock').classList.toggle('matched',mode==='docked');
}
async function dock(on){
 if(on&&(status.original||status.bindingLost)){await invoke('dock',{mode:'pause'});refreshDock('paused');return;}
 if(on&&!status.bound)throw Error('请先打开文稿。');
 const ok=await invoke('dock',{mode:on?'split':'pause',title:nameOf(status.path)});
 following=on;$('follow').innerHTML=icon(on?'pause':'play');$('follow').title=on?'暂停贴合':'恢复贴合';
 if(!ok)refreshDock('waiting');if(!on)refreshDock('paused');
}
async function load(op,path,keep=false,key=null){
 if(op==='open'&&!path){path=await picker('pptx');if(!path)return false;}
 if(op==='rewind'&&!await confirmAction('回退上轮','修改过文稿时会打开恢复副本，保留当前版本。'))return false;
 updateSource(null);
 const r=await request(op,key?{key}:path?{path}:{});lastPath=r.status.path;
 $('conversation').replaceChildren();updateStatus(r.status);updateSource(r.excelState??null);
 const n=r.overview.slides.reduce((a,b)=>a+b.count,0);
 status.empty=n===0;text('summary',r.overview.slides.length+' 页　·　'+n+' 个对象　·　'+(status.original?'原件只读':'工作副本'));
 if(op==='rewind'||op==='reconnect'){
  const retained=[];
  for(const ref of refs){
   try{retained.push(await request('resolve_reference',ref));}
   catch{retained.push({...ref,missing:true});}
  }
  refs=retained.filter(Boolean);resetInputs(true);$('ask').value='';resize();
 }else if(!keep){resetInputs();$('ask').value='';resize();}else{refs=[];renderRefs();}
 observe(r.selection,true);
 for(const t of status.history||[]){message(t.ask,t.labels);trace(t.tools);answer(t.answer);}
 if(following)try{await dock(true);}catch(e){notice(e,true);}
 $('ask').focus();return true;
}
function setRunning(isRunning){
 running=isRunning;
 for(const b of document.querySelectorAll('header button,#actions button:not(#send),#actions select,#refs button,#selection,#allow,#ask'))b.disabled=running;
 $('allow').disabled=running||!!status.original;
 $('send').innerHTML=icon(running?'square':'arrow-up');$('send').title=running?'停止本轮':'发送 · Enter';$('undo').disabled=running||!status.undo;
}
async function send(){
 if(running){await request('cancel');return;}
 const prompt=$('ask').value.trim();if(!prompt)throw Error('请告诉 Claude 你想怎么做。');
 if(!status.claude)throw Error('请安装并登录 Claude Code，再重启侧栏。');
 if(!status.bound){
  if(status.pending)throw Error('请先重新连接已有工作副本。');
  if(!await confirmAction('新建工作副本','还没有连接文稿，要新建空白演示文稿并发送这条指令吗？'))return;
  await load('new',null,true);
 }
 if(localStorage.getItem('consent-dialog-120')!=='yes'){
  if(!await confirmAction('使用本机 Claude Code','问题、选区、引用、所附表格预览、偏好及工具读取的内容可能发送至模型服务。全工具模式允许 Claude 直接运行本机命令、操作文件和使用已配置的 MCP，工具调用不再逐项询问。回退只覆盖 PPT 副本。取消勾选可切换只读。'))return;
  localStorage.setItem('consent-dialog-120','yes');
 }
 if(status.bindingLost)throw Error('文稿连接已失效，请从文件菜单重新选择。');
 const source=$('source').value;
 const refsNow=refs.slice(),sel=$('auto').checked?await request('selection_read'):selection;
 if(!sel?.slideId)throw Error('请切回正在编辑的工作副本。');
 for(const [,number] of prompt.matchAll(/(?<![\w@])@(\d+)(?![\d.]*[a-zA-Z])/g)){
  if(![...refsNow,...dataRefs].some(ref=>ref.refNo===Number(number)&&!ref.missing))throw Error('@'+number+' 未在引用中，请重新引用或修改要求。');
 }
 const labels=dataRefs.map(s=>'@'+s.refNo+' · '+s.sheet+'!'+s.range).concat(refsNow.map(s=>'@'+s.refNo+' · '+describe(s)));
 if(!refsNow.length)labels.push(describe(sel));
 if(rows)labels.push(attachName(rows));
 if(imagePath)labels.push(nameOf(imagePath));
 if(source)labels.push(srcLabel());
 if(rows&&source==='excel_chart')throw Error('请选用粘贴的数据，或移除附件后从已有 Excel 表制图。');
 const payload={prompt,clarificationId:clarifying,labels,references:refsNow,dataReferences:dataRefs,pinned:refsNow.length===1?refsNow[0]:sel,source,rows,imagePath,allow:!status.original&&$('allow').checked};
 steps=[];scripts=[];completed=[];planLines=[];setRunning(true);
 message(prompt,labels);$('ask').value='';resize();
 progress=add('div','progress','Claude 正在处理…');
 try{
  const result=await request('chat',payload);
  trace(result.tools||steps,scripts);answer(result.answer);
  if(result.clarification){clarifying=result.clarificationId||null;return;}
  clarifying=null;
  if(completed.length)traceSummary();
  if(result.changed&&lastPath!==result.path) add('small','revision','已在经校验的新副本中继续编辑，先前版本保留。');
  if(result.references)refs=result.references;
  resetInputs(true);
 }catch(e){
  trace(steps,scripts);traceSummary();add('article','error',String(e?.message||e));$('ask').value=prompt;resize();
 }finally{
  if($('confirm').open)$('confirm').close();
  progress?.remove();progress=null;setRunning(false);
  updateStatus(await request('status'));
  if(status.bound&&lastPath!==status.path){lastPath=status.path;if(following)await dock(true);}
  if(status.bound)observe(await request('selection_read'),true);
  scrollEnd();$('ask').focus();
 }
}
function traceSummary(){
 if(!completed.length&&!planLines.length)return;
 const d=document.createElement('details');
 const summary=document.createElement('summary'),list=document.createElement('small');
 summary.textContent='计划和已完成步骤';
 list.textContent=[...planLines,...completed.map(x=>x.state==='ok'?'已验证 · '+x.op+(x.key?' · '+x.key:''):'未完成 · '+x.op)].join('\n');
 d.className='trace';d.append(summary,list);$('conversation').append(d);
}
function resize(){
 const a=$('ask');a.style.height='auto';a.style.height=Math.min(a.scrollHeight,Math.max(52,innerHeight*.26))+'px';
}
function range(){
 try{const grid=parse($('grid').value);text('range',grid.length?attachName(grid):'尚未粘贴数据');}catch(e){text('range',e.message);}
}
function defaults(){
 const p=profile();
 for(const [id,v] of Object.entries({auto:p.auto??true,split:p.splitOnLoad??true,edit:p.allow??true,useLayout:p.useLayout,legend:p.legend??true,labels:p.labels??false}))onOff(id,!!v);
 for(const [id,v] of Object.entries({prefs:status.prefs,font:p.font,size:p.size,defaultSource:p.source||'',kind:p.kind||'column',optical:String(p.optical??true),reference:p.reference||'selection',step:p.step??.5,threshold:p.threshold??.08}))$(id).value=v??'';
}
async function store(){
 for(const id of ['size','step','threshold'])if(!$(id).reportValidity())return;
 const p={};for(const id of ['auto','useLayout','legend','labels'])p[id]=$(id).checked;
 for(const id of ['size','threshold','step'])p[id]=$(id).value===''?null:Number($(id).value);
 for(const id of ['font','kind','reference'])p[id]=$(id).value;
 p.optical=$('optical').value==='true';p.source=$('defaultSource').value;p.splitOnLoad=$('split').checked;p.allow=$('edit').checked;
 const changed=(profile().splitOnLoad??true)!==p.splitOnLoad;
 updateStatus(await request('preferences',{profile:p,text:$('prefs').value}));
 onOff('allow',p.allow);updateMode();$('source').value=p.source;renderRefs();$('settings').close();
 if(changed){following=p.splitOnLoad;if(status.bound)await dock(following);}
 notice('已保存操作偏好。');
}
async function workbookDialog(previous=null,dropPath=null){
 const path=dropPath||await picker('xlsx');
 if(!path)return;
 const meta=await request('inspect_workbook',{path});
 workbookDraft={path,meta};
 replacing=previous;
 text('inputWorkbook',meta.name);
 $('localTab').replaceChildren(...meta.sheets.map(name=>new Option(name,name)));
 if(previous&&meta.sheets.includes(previous.sheet))$('localTab').value=previous.sheet;
 $('localRange').value=previous?.range||'';
 $('localCols').value=previous?.columns?.join(',')||'';
 localNames(previous?.named);
 text('localMeta','');$('localPreview').replaceChildren();
 $('localSheet').showModal();
}
function localNames(selected=''){
 const regions=workbookDraft?.meta.areas.filter(a=>a.sheet===$('localTab').value)||[];
 $('localNamed').replaceChildren(new Option('输入矩形范围',''),...regions.map(a=>new Option(a.name+' · '+a.range,a.name)));
 if(regions.some(a=>a.name===selected))$('localNamed').value=selected;
}
async function readWorkbook(){
 if(!workbookDraft)throw Error('请先选择 Excel 文件。');
 const names=$('localCols').value.trim();
 if(names&&!/^\d+(\s*,\s*\d+)*$/.test(names))throw Error('列映射请用逗号分隔的正整数。');
 const args={path:workbookDraft.path,sheet:$('localTab').value,range:$('localRange').value,named:$('localNamed').value};
 if(names)args.columns=names.split(',').map(Number);
 if(replacing)args.headers=replacing.headers;
 const result=await request('read_workbook',args);
 const table=document.createElement('table');
 result.preview.forEach((row,i)=>{
  const tr=table.insertRow();
  row.forEach(value=>{
   const cell=document.createElement(i?'td':'th');cell.textContent=value;tr.append(cell);
  });
 });
 $('localPreview').replaceChildren(table);
 text('localMeta',result.sheet+'!'+result.range+' · '+result.rowCount+' 行 × '+result.columnCount+' 列'+(result.formulas?' · '+result.formulas+' 个公式缓存值':''));
 return result;
}
function updateSource(data){
 sourceStatus=data;
 show('sourceState',!!data&&!status.original);
 if(!data)return;
 text('sourceStateLabel',data.message||({editing:'正在编辑 Excel 源表',pending:'Excel 源表已变化 · 待刷新',synced:'Excel 源表与图表已同步',busy:'正在等 Excel 退出编辑',unlinked:'可见 Excel 源表'})[data.state]||'');
 show('syncExcel',data.state==='pending'&&data.chartIds.length>0);
 show('finishExcel',['editing','busy','blocked','finish_failed'].includes(data.state));
}
async function act(id){
 if(id==='send')return send();
 if(running)return;
 if(['new','attach','open','rewind','reconnect'].includes(id))return load(id);
 if(id==='connect'){
  const items=await request('open_documents');
  if(!items.length)throw Error('没有可连接的 PowerPoint 编辑窗口。');
  const d=$('openDocuments'),list=$('documentList');
  list.replaceChildren();
  for(const item of items){
   const button=document.createElement('button');
   button.value=item.key;
   const title=document.createElement('strong'),path=document.createElement('small');
   title.textContent=item.name+' · 窗口 '+item.window;
   path.textContent=item.path;
   button.append(title,path);list.append(button);
  }
  d.returnValue='cancel';
  const key=await new Promise(resolve=>{d.onclose=()=>resolve(d.returnValue);d.showModal();});
  if(key==='cancel')return request('cancel_selection');
  return load('connect_document',null,false,key);
 }
 if(['save_pdf','save_pptx','logs'].includes(id)){
  if(id!=='logs'&&!status.bound)throw Error('请先打开文稿。');
  const path=await picker(id==='logs'?'save_zip':id);if(!path)return;
  await request(id==='logs'?'logs':'export',{path});return notice('已导出到 '+path);
 }
 switch(id){
  case 'save':await request('save');return notice('已保存工作副本。');
  case 'split':return dock(true);
  case 'follow':return dock(!following);
  case 'close':return document.querySelector('dialog[open]')?.close();
  case 'settings':defaults();$('settings').showModal();return;
  case 'store':return store();
  case 'image':imagePath=await picker('image')||imagePath;break;
  case 'clearRefs':refs=[];dataRefs=[];break;
  case 'localExcel':return workbookDialog();
  case 'previewExcel':return readWorkbook();
  case 'keepExcel':{
   const data=await readWorkbook();
   const existing=dataRefs.find(x=>x.path===data.path&&x.sheet===data.sheet&&x.range===data.range&&JSON.stringify(x.columns)===JSON.stringify(data.columns));
   const prior=replacing||existing;
   if(!prior&&dataRefs.length>=16)throw Error('最多保留 16 个 Excel 区域。');
   if(prior)Object.assign(prior,data);else dataRefs.push({...data,refNo:nextRef++});
   $('localSheet').close();break;
  }
  case 'editSource':await request('excel_open');break;
  case 'finishExcel':updateSource(await request('excel_edit_finish'));break;
  case 'syncExcel':{
   if(!sourceStatus?.chartIds.length)return;
   if(sourceStatus.chartIds.length>1){notice('这个源表关联多个图表，请点选目标图表后说“从源表刷新”。');return;}
   await request('chart_sync',{slideId:sourceStatus.slideId,ids:sourceStatus.chartIds});
   updateStatus(await request('status'));
   updateSource({...sourceStatus,state:'synced'});break;
  }
  case 'pin':case 'splitRefs':{
   if(!status.bound)throw Error('请先打开文稿。');
   const {current,targets}=await request('selection_refs');
   const items=id==='splitRefs'&&current.shapes?.length?current.shapes.map(sh=>({...current,shapes:[sh]})):targets;
   const key=s=>JSON.stringify(LiveData.target(s));
   const fresh=items.filter(item=>!refs.some(s=>key(s)===key(item)));
   if(refs.length+fresh.length>40)throw Error('最多保留 40 处引用，请减少选区或移除旧引用。');
   for(const item of fresh)refs.push({...item,refNo:nextRef++});
   if(!fresh.length)notice('选区已在引用中，点标签可插入编号。');
   observe(current,true);requestAnimationFrame(()=>{$('refs').scrollTop=$('refs').scrollHeight;});break;
  }
  case 'template':case 'current':{
   if(!status.bound)throw Error('请先打开工作副本。');
   const path=id==='current'?'':await picker('template');if(path===null)return;
   await request('template_choose',{path});updateStatus(await request('status'));onOff('useLayout',false);break;
  }
  case 'sheet':$('grid').value=rows?tsv(rows):'';range();$('sheet').showModal();$('grid').focus();return;
  case 'keepSheet':rows=parse($('grid').value);if(!rows.length)rows=null;$('sheet').close();break;
 }
 renderRefs();$('ask').focus();
}
function dispatch(id){
 if(working&&!(running&&id==='send'))return;
 if(running){if(id==='send')request('cancel').catch(e=>notice(e,true));return;}
 working=true;
 act(id).catch(async e=>{notice(e,true);try{updateStatus(await request('status'));}catch{}}).finally(()=>working=false);
}
function menus(id=''){
 for(const menu of ['files','attachMenu'])show(menu,id===menu&&$(menu).hidden);
}
async function push({payload:p}){
 if(p.event==='selection')observe(p.data);
 if(p.event==='excel_state')updateSource(p.data);
 if(p.event==='step'&&running)completed.push(p.data);
 if(p.event==='transaction'&&progress){
  const s=({save_copy:'保存工作副本',write_package:'写入工作簿和图表',verify_layout:'核对排版',open_revision:'打开修订',verified_saved_objects:'读回源表和图表',retry_occupied:'文件暂被占用，有限重试'})[p.data.stage];
  if(s)progress.textContent=s+' · 幻灯片 ID '+p.data.slideId;
 }
 if(p.event==='revision'){
  text('filename',p.data.name);
  if(following)invoke('dock',{mode:'split',title:p.data.name}).catch(e=>notice(e,true));
 }
 if(p.event==='docking')refreshDock(p.data);
 if(p.event==='warning')notice(p.data,true);
 if(p.event==='disconnect'){refs=[];updateSource(null);updateStatus({...status,path:null,bound:false});observe(null,true);notice(p.data,true);}
 if(p.event==='progress'&&progress){
  if(p.data.script)scripts.push(p.data.script);
  if(p.data.op){steps.push(p.data.op);progress.textContent=(titles[p.data.op]||'操作 PowerPoint')+'…';}
  else if(p.data.text){
   progress.textContent=p.data.text.slice(-210);
   if(planLines.length<12)planLines.push(p.data.text.slice(0,800));
  }
  scrollEnd();
 }
}
async function init(){
 for(const n of document.querySelectorAll('[data-i]'))n.insertAdjacentHTML('afterbegin',icon(n.dataset.i));
 $('kind').innerHTML=['column','bar','line','area','pie','doughnut','stacked','stackedBar','combo','scatter'].map((v,i)=>'<option value="'+v+'">'+['柱形图','条形图','折线图','面积图','饼图','圆环图','堆积柱形','堆积条形','组合图','散点图'][i]+'</option>').join('');
 document.addEventListener('click',e=>{
  const b=e.target.closest('button'),id=b?.dataset.do;
  if(e.target===$('notice'))show('notice',false);
  menus(id);
  if(b?.dataset.replaceData!=null&&!running){
   workbookDialog(dataRefs[Number(b.dataset.replaceData)]).catch(e=>notice(e,true));return;
  }
  if(b?.dataset.locate&&!running){
   const item=refs.find(r=>r.refNo===Number(b.dataset.locate));
   request('locate_reference',item).catch(e=>notice(e,true));return;
  }
  if(b?.dataset.ref&&!running){
   const a=$('ask');a.setRangeText('@'+b.dataset.ref+' ',a.selectionStart,a.selectionEnd,'end');
   a.focus();resize();return;
  }
  if(b?.dataset.remove!=null&&!running){
   const key=b.dataset.remove;
   if(key==='template')return dispatch('current');
   if(key==='rows')rows=null;else if(key==='image')imagePath=null;else if(key.startsWith('data'))dataRefs.splice(Number(key.slice(4)),1);else refs.splice(Number(key),1);
   renderRefs();return;
  }
  if(id&&!['files','attachMenu'].includes(id))dispatch(id);
 });
 document.addEventListener('keydown',e=>{if(e.key==='Escape')menus();});
 $('ask').onkeydown=e=>{if(e.key==='Enter'&&!e.shiftKey&&!e.isComposing){e.preventDefault();if(!running)dispatch('send');}};
 $('localTab').onchange=()=>localNames();$('allow').onchange=updateMode;$('ask').oninput=resize;$('grid').oninput=range;$('source').onchange=renderRefs;
 $('ask').onpaste=e=>{
  const raw=e.clipboardData.getData('text/plain');
  if(!raw.includes('\t')||running)return;
  try{
   const grid=parse(raw);if(!grid.length||grid[0].length<2)return;
   e.preventDefault();
   if(rows){$('grid').value=raw;range();$('sheet').showModal();return;}
   rows=grid;renderRefs();
  }catch(err){notice(err,true);}
 };
 if(!bridge)return notice('请从 Windows 测试包启动 PowerPointLive.exe。',true);
 await bridge.event.listen('bridge',push);await bridge.event.listen('reference',()=>dispatch('pin'));
 for(const type of ['enter','leave','drop'])await bridge.event.listen('tauri://drag-'+type,async({payload})=>{
  document.body.classList.toggle('drag',type==='enter');
  if(type!=='drop'||working||running)return;
  const path=payload.paths?.[0]||'';
  if(/\.(png|jpe?g)$/i.test(path)){imagePath=path;renderRefs();return;}
  if(/\.xlsx$/i.test(path)){workbookDialog(null,path).catch(e=>notice(e,true));return;}
  if(!/\.pptx$/i.test(path))return notice('请拖入 .pptx、.xlsx、PNG 或 JPG。',true);
  working=true;try{await load('open',path,true);}catch(e){notice(e,true);updateStatus(await request('status'));}finally{working=false;}
 });
 updateStatus(await request('status'));defaults();onOff('allow',$('edit').checked);updateMode();following=$('split').checked;resetInputs();
 if(status.bound)await load('reconnect');
 const tools=await request('tools');text('count','MCP 工具 · '+tools.length+' 项');text('tools',tools.map(t=>t.name).join(' · '));
}
init().catch(e=>notice(e,true));
