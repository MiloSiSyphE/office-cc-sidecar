'use strict';
const $=id=>document.getElementById(id);
const {parse,tsv,escape:esc}=LiveData;
const bridge=window.__TAURI__;
const invoke=(name,args)=>bridge.core.invoke(name,args);
const request=(op,args={})=>invoke('request',{op,args});
const picker=kind=>invoke('picker',{kind});
const pickMany=()=>invoke('picker_many',{kind:'pptx_multi'});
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
let canvasSelection=null,previewPlan=null,previewTimer,lastInvalidatedPlan=null,fastUndoBinding=null;
let styles={active:null,items:[]},job=false,tweak=null,tweakTimer,stripDone=true,rolling=null,chosen='controlled';
const FULL_CONFIRM='ENABLE-FULL-TOOLS',perm=()=>status.permission||{};

const describe=s=>'第 '+s.slideIndex+' 页 · '+(s.shapes?.length===1?s.shapes[0].name:s.shapes?.length?s.shapes.length+' 个对象':'整页');
const srcLabel=()=>$('source').value?$('source').selectedOptions[0].textContent:'';
const profile=()=>status.profile||{};
function cliIssue(error){
 const raw=String(error?.message??error);
 const missing=raw.match(/未找到本机 Claude Code|Claude Code (?:CLI )?(?:not found|is unavailable)|command not found: claude/i);
 const login=raw.match(/Not logged in(?: [·–—-] Please run \/login)?|Please run \/login|\bunauthorized\b|\bauthentication (?:failed|error|required)\b|invalid API key|API Error: 401/i);
 if(missing)return {detail:missing[0],message:'找不到 Claude Code。请先安装，在终端运行 claude --version 确认安装成功，然后点击「重新连接」。'};
 if(login)return {detail:login[0],message:'Claude Code 需要登录。请在终端运行 claude，输入 /login 完成登录，然后点击「重新连接」。'};
}
function showCliIssue(container,issue){
 const details=el('details');
 details.append(el('summary','','诊断详情'),el('small','',issue.detail));
 container.replaceChildren(el('p','',issue.message),details,btn('重新连接',async()=>{
  updateStatus(await request('status'));
  if(!status.claude)return notice('未找到本机 Claude Code',true);
  container.hidden=true;$('ask').focus();
 }));
}
function notice(message,error=false){
 clearTimeout(noticeTimer);
 const issue=error&&cliIssue(message);
 if(issue)showCliIssue($('notice'),issue);else text('notice',String(message?.message||message));$('notice').className=error?'error':'';
 const container=document.querySelector('dialog[open]')||document.body;container.append($('notice'));
 show('notice',true);if(!issue)noticeTimer=setTimeout(()=>show('notice',false),error?7000:3000);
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
 if(status.bindingId!==s.bindingId||s.bindingLost||!s.bound)clearPreview();
 if(status.bindingId!==s.bindingId||status.undo!==s.undo||s.bindingLost||!s.bound){show('fastFeedback',false);fastUndoBinding=null;}
 status=s;$('undo').disabled=running||!s.undo;
 text('filename',basename(s.path));show('filename',!!s.path);$('file').title=s.path||'工作副本与导出';
 text('path',s.pending||s.path||'尚未打开文稿');show('recover',!!s.pending);
 text('pending',s.pending?'待固定 · '+nameOf(s.pending):'');
 $('allow').disabled=running||!!s.original;updateMode();
 text('cli',s.claude?'Claude Code':'未找到 Claude Code');$('cli').classList.toggle('ok',!!s.claude);
 text('info',(s.claude?'已找到本机 Claude Code。':'请先安装并登录 Claude Code，再重新启动。')+'版本 '+s.version+'。受控编辑在写入前逐项请你确认，只读不修改文稿。');
 text('templateName',profile().templateName||'使用当前文稿的母版和版式。');
 text('storedStyle',profile().style?'已保存 '+Object.keys(profile().style).length+' 项样式。':'可在对话中说“记住这个标题的字体和字号”。');
 show('welcome',!s.bound);show('ready',s.bound);show('target',s.bound);
 show('empty',!$('conversation').children.length);
 if(!s.bound)text('hint','先打开文稿，也可直接输入后新建副本');
 else text('hint','Enter 发送　Shift + Enter 换行');
 renderRefs();renderQuick();
}
function observe(s,force=false){
 canvasSelection=s;
 if(previewPlan&&s?.slideId!==previewPlan.slideId)clearPreview();
 if(s?.lost){show('fastFeedback',false);fastUndoBinding=null;}
 renderQuick();
 if(!force&&!$('auto').checked&&selection&&!s?.error)return;
 if(s?.lost){status.bindingLost=true;renderQuick();text('summary','文稿连接已失效');if(following)invoke('dock',{mode:'pause'}).catch(()=>{});}
 selection=s;
 text('selected',s?.slideId?describe(s):s?.lost?'请选择文稿重新连接':s?.error?'等待 PowerPoint 恢复':'等待选区');
 $('selection').title=s?.shapes?.map(o=>o.name+' #'+o.id).join('\n')||'引用此页 · Alt + L';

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
const MODE={readonly:'只读',controlled:'受控编辑',full_tools:'显式全工具'};
const MODE_TIP={readonly:'Claude 只能读取，不会修改文稿。',controlled:'每次写入前在对话里请你确认。',full_tools:'已绕过逐项确认，外部副作用无法回退。'};
function effMode(){
 if(status.original)return 'readonly';
 if(chosen==='full_tools'&&!perm().fullTools)chosen='controlled';
 return chosen;
}
function updateMode(){
 const m=effMode(),copy=!!perm().copyAllow,label=$('modeLabel');
 for(const r of $('allow').querySelectorAll('input'))r.checked=r.value===m;
 $('modeFull').disabled=!perm().fullTools;
 text('modeLabel',m==='controlled'&&copy?'受控编辑·副本放行中':MODE[m]);
 label.dataset.mode=m;label.title=MODE_TIP[m];$('permission').closest('.compose').dataset.mode=m;
 show('copyChip',copy);
}
async function setPermission(op,args){
 const r=await request(op,args);status={...status,permission:{...perm(),...r}};updateMode();onOff('fullSwitch',!!perm().fullTools);
}
function resetInputs(){clarifying=null;rows=null;imagePath=null;$('source').value=profile().source||'';renderRefs();}
function resetDocumentRefs(){refs=[];dataRefs=[];nextRef=1;workbookDraft=null;replacing=null;}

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
async function load(op,path,keepAttachments=false,key=null){
 if(op==='open'&&!path){path=await picker('pptx');if(!path)return false;}
 if(op==='rewind'&&!await confirmAction('回退上轮','修改过文稿时会打开恢复副本，保留当前版本。'))return false;
 const sameDocument=op==='rewind'||(op==='reconnect'&&!status.pending);
 const r=await request(op,key?{key}:path?{path}:{});lastPath=r.status.path;
 $('conversation').replaceChildren();hideTweak();clearPreview();show('fastFeedback',false);fastUndoBinding=null;updateStatus(r.status);updateSource(r.excelState??null);
 const n=r.overview.slides.reduce((a,b)=>a+b.count,0);
 text('summary',r.overview.slides.length+' 页　·　'+n+' 个对象　·　'+(status.original?'原件只读':'工作副本'));
 if(sameDocument){
  const retained=[];
  for(const ref of refs){
   try{retained.push(await request('resolve_reference',ref));}
   catch{retained.push({...ref,missing:true});}
  }
  refs=retained.filter(Boolean);
 }else if(!keepAttachments)resetDocumentRefs();
 if(!keepAttachments){resetInputs();$('ask').value='';resize();}
 else renderRefs();
 observe(r.selection,true);
 for(const t of status.history||[]){message(t.ask,t.labels);trace(t.tools);answer(t.answer);}
 if(following)try{await dock(true);}catch(e){notice(e,true);}
 $('ask').focus();return true;
}
function setRunning(isRunning){
 running=isRunning;
 for(const b of document.querySelectorAll('header button,#actions button:not(#send),#actions select,#refs button,#selection,#allow,#ask'))b.disabled=running;
 $('allow').disabled=running||!!status.original;
 $('send').innerHTML=icon(running?'square':'arrow-up');$('send').title=running?'停止本轮':'发送 · Enter';$('undo').disabled=running||!status.undo;renderQuick();
}
async function send(){
 if(running){await request('cancel');return;}
 const prompt=$('ask').value.trim();if(!prompt)throw Error('请告诉 Claude 你想怎么做。');
 if(!status.claude)throw Error('未找到本机 Claude Code');
 if(!status.bound){
  if(status.pending)throw Error('请先重新连接已有工作副本。');
  if(!await confirmAction('新建工作副本','还没有连接文稿，要新建空白演示文稿并发送这条指令吗？'))return;
  await load('new',null,true);
 }
 if(localStorage.getItem('consent-dialog-120')!=='yes'){
  if(!await confirmAction('使用本机 Claude Code','问题、选区、引用、所附表格预览、偏好及工具读取的内容可能发送至模型服务。受控编辑模式下，写入 PowerPoint 或运行脚本前会在对话里逐项请你确认，只读模式不会修改文稿。回退只覆盖 PPT 副本。'))return;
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
 const payload={prompt,clarificationId:clarifying,labels,references:refsNow,dataReferences:dataRefs,pinned:refsNow.length===1?refsNow[0]:sel,source,rows,imagePath,mode:effMode(),allow:effMode()!=='readonly',fullToolsConfirmed:effMode()==='full_tools'};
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
  resetInputs();
 }catch(e){
  trace(steps,scripts);traceSummary();
  const issue=cliIssue(e), error=add('article','error',issue?'':String(e?.message||e));
  if(issue)showCliIssue(error,issue);
  $('ask').value=prompt;resize();
 }finally{
  if($('confirm').open)$('confirm').close();
  permissionsEnd();progress?.remove();progress=null;setRunning(false);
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
 for(const [id,v] of Object.entries({auto:p.auto??true,split:p.splitOnLoad??true,useLayout:p.useLayout,legend:p.legend??true,labels:p.labels??false}))onOff(id,!!v);
 for(const [id,v] of Object.entries({prefs:status.prefs,font:p.font,size:p.size,defaultSource:p.source||'',kind:p.kind||'column',optical:String(p.optical??true),reference:p.reference||'selection',step:p.step??.5,threshold:p.threshold??.08}))$(id).value=v??'';
 onOff('fullSwitch',!!perm().fullTools);
}
async function store(){
 for(const id of ['size','step','threshold'])if(!$(id).reportValidity())return;
 const p={};for(const id of ['auto','useLayout','legend','labels'])p[id]=$(id).checked;
 for(const id of ['size','threshold','step'])p[id]=$(id).value===''?null:Number($(id).value);
 for(const id of ['font','kind','reference'])p[id]=$(id).value;
 p.optical=$('optical').value==='true';p.source=$('defaultSource').value;p.splitOnLoad=$('split').checked;
 const changed=(profile().splitOnLoad??true)!==p.splitOnLoad;
 updateStatus(await request('preferences',{profile:p,text:$('prefs').value}));
 updateMode();$('source').value=p.source;renderRefs();$('settings').close();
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
  case 'absorb':return exclusive(absorb);
  case 'alignSelection':
   if(!canvasSelection?.shapes?.length)return notice('请先在 PowerPoint 选中要对齐的对象。');
   return exclusive(applyFast);
  case 'applyFast':return exclusive(applyFast);
  case 'refineSlide':case 'draftChart':{
   const ask=$('ask');
   const draft=id==='refineSlide'?'请整理当前页的版面层次，统一标题、正文和图表的对齐与间距，保留原有文字和数据。先给我看调整建议。':
    '请用我提供或当前选中的表格数据画一张对比图。先确认类别和要比较的系列，把图放在当前页并保留源数据。';
   ask.value=[ask.value.trimEnd(),draft].filter(Boolean).join('\n');
   resize();ask.focus();return;
  }
  case 'optical':return advanced();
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
  case 'finishExcel':{
   updateSource(await request('excel_edit_finish'));
   if(!['editing','busy','blocked','finish_failed'].includes(sourceStatus?.state)){
    updateStatus(await request('status'));
    observe(await request('selection_read'),true);
   }
   break;
  }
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
const MENUS=['files','attachMenu','profileMenu'];
function menus(id=''){
 for(const menu of MENUS)show(menu,id===menu&&$(menu).hidden);
 $('profileChip').setAttribute('aria-expanded',String(!$('profileMenu').hidden));
}
const PRIVACY='仅统计数据和色板离开文稿解析步骤，不含幻灯片文字，由本机 Claude Code 归纳。';
const STAGE_STATE={pending:'等待',running:'进行中',done:'完成',reviewed:'已复核',skipped:'已跳过',failed:'失败',idle:'未执行'};
const OUTCOME={applied:'已应用',geometry_only:'已完成（仅本地几何）',preview_only:'仅预览，原稿未改动',overload:'页面信息密度过高，原稿未改动',stale:'页面已变化，未应用',cancelled:'已取消',failed:'未完成'};
const str=v=>typeof v==='string'?v:JSON.stringify(v);
const guard=fn=>(...a)=>fn(...a).catch(e=>notice(e,true));
const activeStyle=()=>styles.items.find(x=>x.id===styles.active);
const busy=()=>running||job;
function el(tag,css='',value=''){const e=document.createElement(tag);e.className=css;e.textContent=value;return e;}
function btn(label,fn,css=''){const b=el('button',css,label);b.dataset.lock='';b.disabled=busy();b.onclick=guard(fn);return b;}
function iconBtn(name,label,fn){const b=btn('',fn);b.innerHTML=icon(name);b.title=label;b.setAttribute('aria-label',label);return b;}
function card(title){
 const c=el('section','card'),h=el('strong','',title);
 c.setAttribute('role','group');c.setAttribute('aria-label',title);c.append(h);
 $('conversation').append(c);show('empty',false);return c;
}
const line=(c,value,css='')=>{const e=c.appendChild(el('small',css,value));scrollEnd();return e;};
async function exclusive(fn){job=true;renderQuick();try{return await fn();}finally{job=false;renderQuick();}}
function renderQuick(){
 const on=activeStyle(),off=busy()?'正在处理，请稍候':'',gone=!status.bound?'请先打开文稿':status.bindingLost?'文稿连接已失效，请重新连接':'';
 const gate=(id,reason,tip)=>{$(id).disabled=!!reason;$(id).title=reason||tip;};
 const learn='导入 1–5 份参考 PPT，提取配色、字体和版式规范。'+PRIVACY;
 const edit=off||gone||(status.original?'原件只读，请先创建工作副本':'');
 const count=canvasSelection?.shapes?.length||0;
 gate('absorb',off,learn);
 gate('applyFast',edit,'使用当前风格的排版规则对齐选区或整页');
 gate('opticalBtn',off||gone,'检查版面并生成美化预览');
 gate('scenarioAlign',edit,count?'对齐当前选区':'请先在 PowerPoint 选中要对齐的对象');
 gate('scenarioLearn',off,learn);
 gate('scenarioRefine',off||gone,'填入可编辑的版面调整指令');
 gate('scenarioChart',off||gone,'填入可编辑的对比图指令');
 $('profileChip').disabled=!!off;$('profileChip').title=on?on.name+' · 切换、重命名、删除或回退':'风格库';
 text('profileName',on?on.name+' v'+on.version:'默认风格');
 text('applyFast',count?`对齐选中 (${count})`:'一键对齐');
 text('opticalBtn',count?`美化选中 (${count})`:'智能美化');
 text('selectionHint',count?`已选中 ${count} 个对象。可点下方「对齐选中」或「美化选中」，也可以描述修改要求。`:'');
 show('selectionHint',count>0&&!gone);
 for(const id of ['previewApply','previewDiscard','fastUndo'])$(id).disabled=busy();
 for(const b of document.querySelectorAll('[data-lock]'))b.disabled=busy();
}
function setStyles(s){styles={active:s?.active??null,items:s?.items||[]};renderStyles();}
async function refreshStyles(){try{setStyles(await request('style_list'));}catch{setStyles(null);}}
async function styleOp(op,args){rolling=null;setStyles(await request(op,args));menus();}
function renameRow(row,it){
 const input=el('input');input.value=it.name;input.maxLength=60;input.setAttribute('aria-label','样式名称');
 const save=async()=>{const name=input.value.trim();if(!name||name===it.name)return renderStyles();await styleOp('style_rename',{id:it.id,name});};
 input.onkeydown=e=>{if(e.key==='Enter'){e.preventDefault();guard(save)();}if(e.key==='Escape'){e.stopPropagation();renderStyles();}};
 row.replaceChildren(input,iconBtn('check','保存名称',save));input.focus();input.select();
}
function renderStyles(){
 const box=$('profileMenu');box.replaceChildren();
 if(!activeStyle())box.append(el('small','','导入参考 PPT 学习风格，或直接使用内置规范对齐'));
 for(const it of styles.items){
  const row=el('div','styleRow'),pick=btn((it.id===styles.active?'✓ ':'')+it.name+' · v'+it.version+(it.llmSynthesized?'':' · 未语义综合'),()=>styleOp('style_activate',{id:it.id}));
  if(it.id===styles.active)pick.setAttribute('aria-current','true');
  row.append(pick,iconBtn('pencil','重命名「'+it.name+'」',async()=>renameRow(row,it)));
  if(it.versions?.length>1)row.append(iconBtn('undo-2','回退「'+it.name+'」的版本',async()=>{rolling=rolling===it.id?null:it.id;renderStyles();}));
  row.append(iconBtn('trash-2','删除「'+it.name+'」',async()=>{if(await confirmAction('删除样式','从样式库删除「'+it.name+'」及其所有版本？'))await styleOp('style_delete',{id:it.id});}));
  box.append(row);
  if(rolling===it.id){
   const sub=el('div','styleRow older');sub.append(el('small','','回退到：'));
   for(const v of [...it.versions].sort((a,b)=>b-a).filter(v=>v!==it.version))sub.append(btn('v'+v,()=>styleOp('style_rollback',{id:it.id,version:v})));
   box.append(sub);
  }
 }
 renderQuick();
}
async function absorb(){
 const paths=await pickMany();
 if(!paths?.length)return;
 const c=card('学习风格');line(c,PRIVACY);
 const state=line(c,'正在学习 '+paths.length+' 份参考文稿：'+paths.map(nameOf).join('、')+'…');
 try{
  const r=await request('style_absorb',{paths});
  await refreshStyles();
  state.textContent='已保存样式「'+r.name+'」v'+r.version+'。';
  line(c,r.llmSynthesized?'语义综合已完成':'语义综合未执行',r.llmSynthesized?'ok':'warn');
  if(r.note)line(c,r.note);
  for(const n of r.lowConfidence||[])line(c,'低置信度：'+n,'warn');
  if(r.id!==styles.active){const use=btn('设为当前样式',async()=>{await styleOp('style_activate',{id:r.id});use.remove();});c.append(use);scrollEnd();}
 }catch(e){state.textContent=String(e?.message||e);state.classList.add('error');}
}
function opticalScope(){
 const selectedIds=canvasSelection?.shapes?.map(o=>o.id)||[];
 return {scope:selectedIds.length?'selection':'slide',selectedIds,
  slideId:canvasSelection?.slideId,bindingId:status.bindingId};
}
async function applyFast(){
 if(!status.bound||status.bindingLost||status.original)throw Error('请先连接有效的工作副本。');
 const r=await request('style_apply_fast',opticalScope());
 updateStatus(await request('status'));
 if(r.moved){
  fastUndoBinding=status.bindingId;
  text('fastFeedbackText',`已微调 ${r.moved} 个对象 ·`);
  show('fastFeedback',true);
 }else notice(r.message||'当前布局无需微调。');
}
function clearPreview(){
 clearTimeout(previewTimer);previewPlan=null;show('opticalPreview',false);
}
function showPreview(plan,critic,visual){
 if(plan.planId===lastInvalidatedPlan||plan.bindingId!==status.bindingId||
    plan.slideId!==canvasSelection?.slideId||status.bindingLost)return;
 const ttl=Date.parse(plan.expiresUtc)-Date.now();
 if(!(ttl>0))return;
 clearPreview();previewPlan=plan;previewTimer=setTimeout(clearPreview,ttl);
 text('previewTitle',`${plan.scope==='selection'?'选中对象':'整页'}预览 · ${plan.changedObjects.length} 个对象`);
 const delta=n=>`${n>0?'+':''}${Number(n.toFixed(2))} pt`;
 $('previewChanges').replaceChildren(...plan.changedObjects.map(o=>{
  const changes=[['横向',o.dx],['纵向',o.dy],['宽度',o.dw],['高度',o.dh],['字号',o.fontDelta]]
   .filter(([,v])=>Math.abs(v)>=.005).map(([label,value])=>`${label} ${delta(value)}`);
  return el('li','',`${o.name} (#${o.id}) · ${changes.join(' · ')}`);
 }));
 const scores=[['留白',critic?.whitespace],['对比',critic?.contrast],['阅读流',critic?.flow],['平衡',critic?.balance]]
  .filter(([,v])=>Number.isFinite(v)).map(([label,value])=>`${label} ${value}/10`);
 text('previewScores',scores.join(' · '));show('previewScores',scores.length>0);
 const summary=[visual?.startsWith('partial:')?'已复核，视觉评分未达标。可查看评分和几何调整建议。':'',critic?.summary].filter(Boolean).join(' ');
 text('previewSummary',summary);show('previewSummary',!!summary);
 show('opticalPreview',true);
}
async function resolvePreview(action){
 if(!previewPlan||busy())return;
 const planId=previewPlan.planId;
 await exclusive(async()=>{
  try{
   const r=await request('optical_resolve_plan',{planId,action});
   finishStrip(r.message);
   updateStatus(await request('status'));
  }finally{clearPreview();}
 });
}
function opticalConfirm(r){
 const d=$('opticalDlg'),box=$('consentUpload'),can=!!r.canUpload,{seconds,tokens}=r.estimate||{};
 text('opticalEstimate',seconds!=null?'预计约 '+seconds+' 秒，约 '+tokens+' Token。':'');
 $('opticalNotice').replaceChildren(...(r.notice||[]).map(n=>el('li','',n)));
 box.checked=false;box.disabled=!can;show('uploadRow',can);
 const label=()=>text('opticalMode',can&&box.checked?'本次运行：几何求解加视觉评审，当前页渲染图将上传给本机 Claude Code。':'本次运行：仅本地几何，页面渲染图不离开本机。'+(!can&&r.reason?'（'+r.reason+'）':''));
 box.onchange=label;label();d.returnValue='cancel';
 return new Promise(resolve=>{d.onclose=()=>{const go=d.returnValue==='yes',up=go&&can&&box.checked;box.checked=false;resolve(go?up:null);};d.showModal();});
}
async function advanced(){
 if(!status.bound)throw Error('请先打开文稿。');
 const scope=opticalScope();
 const consent=await opticalConfirm(await request('optical_prepare'));
 if(consent!==null)await exclusive(()=>runOptical(consent,scope));
}
async function runOptical(consentUpload,scope){
 clearPreview();
 openStrip(consentUpload?'几何求解加视觉评审（本次已授权上传当前页渲染图）':'仅本地几何');
 try{
  const r=await request('optical_run',{...scope,consentUpload,previewOnly:true});
  finishStrip([OUTCOME[r.outcome]||r.outcome,r.moved?(r.outcome==='preview_only'?'建议调整 ':'移动 ')+r.moved+' 处':'',r.visual?.startsWith('partial:')?'已复核，评分未达标':r.visual==='reviewed'?'已复核':r.visual?'视觉评审已跳过':'',r.message].filter(Boolean).join(' · '),r.outcome==='failed');
  updateStatus(await request('status'));
  if(r.preview)showPreview(r.preview,r.critic,r.visual);
 }catch(e){finishStrip(String(e?.message||e),true);throw e;}
}
function openStrip(label){
 for(const li of $('stages').children)setStage(li,'pending');
 text('opticalLabel',label);show('opticalLabel',!!label);text('opticalDetail','');$('opticalDetail').classList.remove('error');
 stripDone=false;text('opticalStop','取消');$('opticalStop').disabled=false;show('opticalStrip',true);
}
function finishStrip(detail,bad=false){
 for(const li of $('stages').children)if(li.dataset.state==='pending')setStage(li,'idle');
 stripDone=true;text('opticalDetail',detail);$('opticalDetail').classList.toggle('error',bad);
 text('opticalStop','收起');$('opticalStop').disabled=false;
}
function setStage(li,state){li.dataset.state=state;li.lastElementChild.textContent=STAGE_STATE[state]||state;}
function opticalEvent({stage,state,detail}){
 if((stage==='ShadowClone'&&state==='running'&&stripDone)||$('opticalStrip').hidden)openStrip('');
 const li=[...$('stages').children].find(x=>x.dataset.stage===stage);
 if(li)setStage(li,stage==='VisualReview'&&detail?.startsWith('partial:')?'reviewed':state);
 if(detail&&!stripDone)text('opticalDetail',detail);
 if(stage==='Apply'&&['done','skipped','failed'].includes(state)&&!stripDone&&!job)finishStrip(detail||'',state==='failed');
}
function hideTweak(){clearTimeout(tweakTimer);tweak=null;show('tweakBar',false);}
function showTweak(d){
 clearTimeout(tweakTimer);tweak=d;
 const moved=d.summary?.moved||0,font=d.summary?.fontChanged||0;
 text('tweakText','检测到你手动微调了 '+(moved+font)+' 处，是否据此更新样式「'+d.profile+'」？');
 $('tweakBar').title='位置 '+moved+' 处，字号 '+font+' 处';
 show('tweakYes',true);show('tweakNo',true);show('tweakBar',true);
}
async function tweakAnswer(yes){
 const t=tweak;if(!t)return;
 $('tweakYes').disabled=$('tweakNo').disabled=true;
 try{
  if(!yes){await request('tweak_dismiss',{id:t.id});if(tweak===t)hideTweak();return;}
  const r=await request('tweak_confirm',{id:t.id});await refreshStyles();
  if(tweak!==t)return;
  text('tweakText','样式「'+r.profile+'」已更新到 v'+r.version+'，可在样式菜单中回退。');show('tweakYes',false);show('tweakNo',false);
  tweakTimer=setTimeout(hideTweak,8000);
 }finally{$('tweakYes').disabled=$('tweakNo').disabled=false;}
}
const OVERLOAD_METRICS=new Map(Object.entries({boxes:'对象数',textChars:'字数',requiredArea:'所需面积',availableArea:'可用面积',minFontPt:'最小字号'}));
const OVERLOAD_VIOLATIONS=new Map(Object.entries({overlap:'对象重叠',margin:'超出安全边距',overflow:'内容溢出',text_width:'文本框太窄',font:'字号低于下限',font_too_small:'字号低于下限'}));
function overloadValue(value){
 return value==null?'':typeof value==='object'?JSON.stringify(value):String(value);
}
function overloadDetail({id,detail}){
 if(id==='split'&&Array.isArray(detail?.page1)&&Array.isArray(detail?.page2))
  return `第 1 页保留 ${detail.page1.length} 项，第 2 页放入 ${detail.page2.length} 项`;
 if(id==='relax_font'&&Number.isFinite(detail?.suggestedMinFontPt))return `建议字号下限 ${detail.suggestedMinFontPt} pt`;
 return overloadValue(detail);
}
function overloadViolation(v){
 if(!v||typeof v!=='object')return overloadValue(v);
 const label=OVERLOAD_VIOLATIONS.get(v.type)||overloadValue(v.type)||'布局违规';
 const ids=Array.isArray(v.ids)?v.ids.filter(Number.isInteger).map(id=>'#'+id):[];
 return ids.length?label+'（对象 '+ids.join('、')+'）':label;
}
function overloadCard(d){
 const c=card('页面信息密度过高'),opts=el('div','opts');
 line(c,d.reason||'在保持可读性的前提下无法排出美观的版面。');
 const metrics=Object.entries(d.metrics||{}).map(([k,v])=>(OVERLOAD_METRICS.get(k)||k)+'：'+overloadValue(v)).join('　·　');
 if(metrics)line(c,metrics);
 if(d.violations?.length){const ul=el('ul');for(const v of d.violations)ul.append(el('li','',overloadViolation(v)));c.append(ul);}
 const state=line(c,'原稿未改动。','ok');
 const options=(d.options||[]).some(o=>o.id==='cancel')?d.options:[...(d.options||[]),{id:'cancel',label:'取消',detail:'保持原样'}];
 for(const o of options){
  const b=btn('',async()=>{
   if(o.id==='cancel'){try{await request('overload_resolve',{id:d.id,option:'cancel'});}catch{}return c.remove();}
   const r=await request('overload_resolve',{id:d.id,option:o.id}),follow=r.followUpPrompt;
   const draft=!!$('ask').value.trim();
   state.textContent=follow?(draft?'后续指令待发送。':'已生成后续指令并交给对话。'):(r.message||'已处理。');
   opts.replaceWith(el('small','ok','已选择「'+o.label+'」。'+(follow&&draft?' 输入框有未发送内容，后续指令未自动发送：'+follow:'')));
   if(follow&&!draft){$('ask').value=follow;resize();dispatch('send');}
  });
  b.append(el('strong','',o.label),el('small','',overloadDetail(o)));opts.append(b);
 }
 c.append(opts);scrollEnd();
}
const PERM_RISK={regular:'需要确认',high:'高风险',script:'脚本 · 高风险'};
const PERM_DONE={allow_once:'允许一次',copy_allow:'副本放行',deny:'已拒绝'};
const permCards=new Map();let permSeq=0;
function permTag(){
 for(const [k,e] of permCards)if(!e.el.isConnected)permCards.delete(k);
 const open=[...permCards.values()].filter(e=>e.state==='pending'||e.state==='sending');
 open.forEach((e,i)=>{e.tag.textContent=open.length>1?'待确认 '+(i+1)+'/'+open.length:'';});
}
function permissionCard(d){
 if(!d||!['string','number'].includes(typeof d.id)||permCards.has(d.id))return;
 const risk=d.risk==='regular'||d.risk==='script'?d.risk:'high',n=++permSeq,c=el('section','card perm');
 const title=String(d.title||'需要确认'),e={id:d.id,el:c,title,state:'pending',btns:[],tag:el('small','queueTag')};
 c.dataset.risk=risk;c.dataset.permId=String(d.id);c.setAttribute('role','alertdialog');c.setAttribute('aria-modal','false');
 const head=el('div','permHead'),name=el('strong','',title),sum=el('div','sum',String(d.summary||''));
 name.id='permT'+n;sum.id='permS'+n;c.setAttribute('aria-labelledby',name.id);c.setAttribute('aria-describedby',sum.id);
 head.append(el('span','risk',PERM_RISK[risk]),name,e.tag);c.append(head,sum);
 const t=d.detail||{},ids=Array.isArray(t.ids)?t.ids.filter(Number.isInteger):[];
 const where=[Number.isInteger(t.slideId)?'幻灯片 ID '+t.slideId:'',ids.length?'对象 '+ids.map(i=>'#'+i).join(' '):'',Number.isInteger(t.refNo)?'引用 @'+t.refNo:''].filter(Boolean);
 if(where.length)c.append(el('small','where','目标：'+where.join('　·　')));
 if(risk==='script'||(typeof d.script==='string'&&d.script)){
  const pre=el('pre','script',typeof d.script==='string'?d.script:'');
  pre.tabIndex=0;pre.setAttribute('role','region');pre.setAttribute('aria-label','将执行的脚本全文');c.append(pre);
  if(!pre.textContent)c.append(el('small','warn','未收到脚本全文，建议拒绝。'));
 }
 if(risk==='script')c.append(el('small','note','具本机用户权限，外部副作用不可回退'));
 if(typeof d.warning==='string'&&d.warning)c.append(el('small','warn',d.warning));
 if(risk!=='regular')c.append(el('strong','always','每次都需确认。'));
 const bar=el('div','permBtns');
 const mk=(label,decision,css='')=>{const b=el('button',css,label);b.type='button';b.onclick=()=>permDecide(e,decision);e.btns.push(b);bar.append(b);};
 mk('允许一次','allow_once');
 if(risk==='regular'&&d.canCopyAllow===true)mk('本次副本放行','copy_allow');
 mk('拒绝','deny','deny');
 c.append(bar);permCards.set(d.id,e);$('conversation').append(c);show('empty',false);permTag();scrollEnd();
}
async function permDecide(e,decision){
 if(e.state!=='pending')return;
 e.state='sending';for(const b of e.btns)b.disabled=true;
 try{
  const r=await request('permission_decide',{id:e.id,decision});
  if(r?.ok!==true)throw Error('主机未确认这项决定，请重试或拒绝。');
  if(e.state==='cancelled')return;
  e.state='done';
  const voided=decision!=='deny'&&r.allowed===false;
  e.el.replaceChildren(el('small','permLog',(voided?'授权已作废（'+(r.reason||'绑定已变化')+'）':PERM_DONE[decision])+' · '+e.title));
  e.el.classList.add('done');e.el.removeAttribute('role');e.el.removeAttribute('aria-labelledby');e.el.removeAttribute('aria-describedby');e.el.setAttribute('aria-label','权限记录');
  if(decision==='copy_allow'&&!voided){status={...status,permission:{...perm(),copyAllow:true}};updateMode();}
 }catch(err){
  if(e.state==='sending'){e.state='pending';for(const b of e.btns)b.disabled=false;}
  notice(err,true);
 }finally{permTag();}
}
function permissionCancel(d){
 const e=permCards.get(d?.id);
 if(!e||e.state==='done'||e.state==='cancelled')return;
 e.state='cancelled';for(const b of e.btns)b.disabled=true;
 e.el.classList.add('cancelled');e.tag.textContent='已取消';permTag();
}
const permissionsEnd=()=>{for(const e of permCards.values())permissionCancel(e);};
function permissionState(d){
 status={...status,permission:{...perm(),copyAllow:!!d?.copyAllow}};updateMode();
 if(!d?.copyAllow&&d?.reason)notice('副本放行已关闭：'+d.reason);
}
function fullDialog(){
 const d=$('fullDlg'),input=$('fullConfirm'),go=$('fullGo');
 input.value='';go.disabled=true;d.returnValue='cancel';input.oninput=()=>{go.disabled=input.value!==FULL_CONFIRM;};
 return new Promise(resolve=>{d.onclose=()=>resolve(d.returnValue==='yes'&&input.value===FULL_CONFIRM);d.showModal();});
}
async function fullSwitch(){
 const sw=$('fullSwitch');
 try{
  if(!sw.checked)return await setPermission('permission_full_tools',{enable:false,confirm:''});
  sw.checked=false;
  if(await fullDialog())await setPermission('permission_full_tools',{enable:true,confirm:FULL_CONFIRM});
 }finally{$('fullConfirm').value='';onOff('fullSwitch',!!perm().fullTools);}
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
  if(!running)request('status').then(updateStatus).catch(e=>notice(e,true));
 }
 if(p.event==='docking')refreshDock(p.data);
 if(p.event==='warning')notice(p.data,true);
 if(p.event==='optical')opticalEvent(p.data);
 if(p.event==='optical_plan_invalidated'){
  lastInvalidatedPlan=p.data.planId;if(previewPlan?.planId===lastInvalidatedPlan)clearPreview();
 }
 if(p.event==='tweak')showTweak(p.data);
 if(p.event==='overload')overloadCard(p.data);
 if(p.event==='permission')permissionCard(p.data);
 if(p.event==='permission_cancel')permissionCancel(p.data);
 if(p.event==='permission_state')permissionState(p.data);
 if(p.event==='disconnect'){permissionsEnd();hideTweak();refs=[];updateSource(null);updateStatus({...status,path:null,bound:false});observe(null,true);notice(p.data,true);}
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
  if(id&&!MENUS.includes(id))dispatch(id);
 });
 document.addEventListener('keydown',e=>{if(e.key==='Escape')menus();});
 $('ask').onkeydown=e=>{if(e.key==='Enter'&&!e.shiftKey&&!e.isComposing){e.preventDefault();if(!running)dispatch('send');}};
 $('profileMenu').onclick=e=>e.stopPropagation();
 $('quick').onkeydown=e=>{
  const k={ArrowRight:1,ArrowLeft:-1}[e.key],bs=[...$('quick').querySelectorAll(':scope>button:not(:disabled)')],i=bs.indexOf(document.activeElement);
  if(k&&i>=0){e.preventDefault();bs[(i+k+bs.length)%bs.length].focus();}
 };
 $('copyChip').onclick=guard(()=>setPermission('permission_revoke'));
 $('fullSwitch').onchange=guard(fullSwitch);
 $('tweakYes').onclick=guard(()=>tweakAnswer(true));$('tweakNo').onclick=guard(()=>tweakAnswer(false));
 $('previewApply').onclick=guard(()=>resolvePreview('apply'));
 $('previewDiscard').onclick=guard(()=>resolvePreview('discard'));
 $('fastUndo').onclick=guard(()=>{if(!busy()&&fastUndoBinding===status.bindingId)return load('rewind');return Promise.resolve();});
 $('opticalStop').onclick=()=>{
  if(stripDone)return show('opticalStrip',false);
  $('opticalStop').disabled=true;text('opticalDetail','正在取消…');
  request('optical_cancel').catch(e=>{notice(e,true);$('opticalStop').disabled=false;});
 };
 $('localTab').onchange=()=>localNames();$('allow').onchange=e=>{if(e.target.name==='mode'){chosen=e.target.value;updateMode();}};$('ask').oninput=resize;$('grid').oninput=range;$('source').onchange=renderRefs;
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
  working=true;try{await load('open',path);}catch(e){notice(e,true);updateStatus(await request('status'));}finally{working=false;}
 });
 updateStatus(await request('status'));await refreshStyles();defaults();updateMode();following=$('split').checked;resetInputs();
 if(status.bound)await load('reconnect');
 const tools=await request('tools');text('count','MCP 工具 · '+tools.length+' 项');text('tools',tools.map(t=>t.name).join(' · '));
}
init().catch(e=>notice(e,true));
