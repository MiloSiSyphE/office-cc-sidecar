// Run through cargo test --lib permission_cli_smoke -- --ignored --nocapture.
// No API credentials or installed MCPs are copied into the temporary profile.
import {createInterface} from 'node:readline';
import {createServer} from 'node:http';
import {spawn} from 'node:child_process';
import {mkdtempSync,readFileSync,writeFileSync,mkdirSync,rmSync} from 'node:fs';
import {join} from 'node:path';
import {fileURLToPath} from 'node:url';
import {tmpdir} from 'node:os';
import assert from 'node:assert/strict';

const policy=JSON.parse(process.env.SIDECAR_TEST_POLICY);
const prefix='mcp__excel-live__';
const regular=['plan_task','vba_project_status','get_active_context','read_range','manage_sheet','batch_write','batch_format','create_chart','verify_report'];
const risk=['set_dashboard_filters','advanced_batch','build_live_dashboard','polish_dashboard','vba_run_macro','write_range','edit_range','excel_object','Bash'];
const cli=process.env.SIDECAR_TEST_CLAUDE || (process.platform==='win32' ? 'claude.exe' : 'claude');
const fixture=fileURLToPath(new URL('./permission-fixture.mjs',import.meta.url));

const weeks=Array.from({length:12},(_,i)=>'W'+String(i+1).padStart(2,'0'));
const batch={sheet:'直播看板',steps:[
  {action:'list',range:'B3',items:['全站','US','UK','DE'],expected:'全站',value:'UK'},
  {action:'list',range:'E3',items:['全部','收藏卡','潮玩','腕表'],expected:'全部',value:'腕表'},
  {action:'list',range:'H3',items:weeks,value:'W09'},
  {action:'list',range:'K3',items:weeks,value:'W08'},
  {action:'list',range:'N3',items:['净成交额','支付额','退款额','退款金额率','支付单量'],expected:'净成交额',value:'支付单量'},
  {action:'ratio',range:'P3',value:0.1}
]};

const dashboard={source_sheet:'Raw',sheet:'直播看板',calc_sheet:'联动计算'};
function serve(calls,approveBatch) {
  let turn=0;
  return createServer(async(req,res)=>{
    let body='';
    for await (const data of req) body+=data;
    if(!req.url.startsWith('/v1/messages')||req.url.includes('count_tokens')){
      res.writeHead(200,{'Content-Type':'application/json'});
      return res.end('{"input_tokens":10}');
    }
    const input=JSON.parse(body);
    if(!input.stream){
      res.writeHead(200,{'Content-Type':'application/json'});
      return res.end(JSON.stringify({type:'message',id:'msg_other',role:'assistant',content:[{type:'text',text:'OK'}],
        stop_reason:'end_turn',usage:{input_tokens:1,output_tokens:1}}));
    }
    const call=calls[turn++];
    const name=call==='Bash'||call==='AskUserQuestion'?call:prefix+call;
    const args=call==='AskUserQuestion'?{questions:[{question:'确认追加修改范围直播看板!E3',header:'修改范围',multiSelect:false,options:[{label:'追加 E3 并继续',description:'恢复两项筛选'},{label:'取消本轮',description:'保持不变'}]}]}:call==='Bash'?{command:'echo fixture'}:call==='plan_task'?
      (approveBatch?{mode:'advanced',reason:'调整联动看板输入',dependencies:['核对六项输入与两图'],roles:[]}:{mode:'standard',reason:'只读比较',roles:[]}):
      call==='set_dashboard_filters'?{sheet:'直播看板',B3:'全站',E3:'全部'}:call==='advanced_batch'?batch:call==='build_live_dashboard'?dashboard:
      call==='check_presentation'?{color_pairs:['#142F4E/#FFFFFF','#B84919/#FFFFFF']}:{};

    res.writeHead(200,{'Content-Type':'text/event-stream','Cache-Control':'no-cache','Connection':'keep-alive'});
    const send=(type,props)=>res.write('event: '+type+'\ndata: '+JSON.stringify({type,...props})+'\n\n');
    send('message_start',{message:{id:'msg_'+turn,type:'message',role:'assistant',model:input.model,content:[],
      stop_reason:null,stop_sequence:null,usage:{input_tokens:8,output_tokens:1}}});
    send('content_block_start',{index:0,content_block:call?{type:'tool_use',id:'toolu_'+turn,name,input:{}}:{type:'text',text:''}});
    send('content_block_delta',{index:0,delta:call?{type:'input_json_delta',partial_json:JSON.stringify(args)}:{type:'text_delta',text:'done'}});
    send('content_block_stop',{index:0});
    send('message_delta',{delta:{stop_reason:call?'tool_use':'end_turn',stop_sequence:null},usage:{output_tokens:6}});
    send('message_stop',{});
    res.end();
  });
}

async function test(mode) {
  const auto=mode!=='manual';
  const custom=mode==='custom';
  const approveBatch=mode==='six-controls';
  const board=mode==='dashboard'||mode==='dashboard-with-palette';
  const calls=mode==='scope'?['plan_task','AskUserQuestion','set_dashboard_filters','vba_project_status']:board?['plan_task','get_active_context',...(mode==='dashboard-with-palette'?['check_presentation']:[]),'build_live_dashboard']:approveBatch?['plan_task','advanced_batch']:auto?[...regular,...risk]:['read_range','read_range','vba_run_macro'];
  const server=serve(calls,approveBatch||board);
  const asks=[], actual=[];
  let result=false;
  await new Promise(r=>server.listen(0,'127.0.0.1',r));
  const root=mkdtempSync(join(tmpdir(),'local-sidecar-test-'));
  const path=join(root,'calls');
  writeFileSync(path,'');
  mkdirSync(join(root,'claude'));
  if(custom){
    // A stricter local ask must still prompt, and a general user allow must
    // not silence Sidecar's explicit request for macro review.
    writeFileSync(join(root,'claude','settings.json'),JSON.stringify({
      permissions:{ask:[prefix+'read_range'],allow:[prefix+'vba_run_macro']}
    }));
  }
  const cfg=join(root,'mcp.json');
  writeFileSync(cfg,JSON.stringify({mcpServers:{'excel-live':{
    type:'stdio',command:process.execPath,args:[fixture],
    env:{NAMES:JSON.stringify([...new Set(calls)].filter(t=>!['Bash','AskUserQuestion'].includes(t))),EVENTS:path}
  }}}));
  const child=spawn(cli,['-p','--verbose','--input-format','stream-json','--output-format','stream-json',
    '--include-partial-messages','--permission-prompt-tool','stdio','--mcp-config',cfg,...policy[auto?'auto':'manual'],'--no-session-persistence'],{
    cwd:root,windowsHide:true,env:{PATH:process.env.PATH,HOME:root,USERPROFILE:root,TEMP:tmpdir(),TMP:tmpdir(),
      ...(process.platform==='win32'?{SystemRoot:process.env.SystemRoot,COMSPEC:process.env.COMSPEC,APPDATA:root,LOCALAPPDATA:root}:{}),
      CLAUDE_CONFIG_DIR:join(root,'claude'),CLAUDE_CODE_DISABLE_NONESSENTIAL_TRAFFIC:'1',
      ANTHROPIC_API_KEY:'fixture-only',ANTHROPIC_BASE_URL:'http://127.0.0.1:'+server.address().port,
      NO_PROXY:'127.0.0.1,localhost',ENABLE_TOOL_SEARCH:'false'}
  });
  const push=x=>child.stdin.write(JSON.stringify(x)+'\n');
  const timer=setTimeout(()=>child.kill(),35000);
  let problem;
  child.on('error',e=>{problem=e;});
  child.stderr.resume();
  child.stdin.on('error',e=>{problem=e;});
  try{
    push({type:'control_request',request_id:'initialize',request:{subtype:'initialize'}});
    for await(const line of createInterface({input:child.stdout})){
      const q=JSON.parse(line);
      if(q.type==='control_response' && q.response.request_id==='initialize'){
        const info=q.response.response;
        console.log('initialize',info?.current_permission_mode,info?.claude_code_version);
        push({type:'user',message:{role:'user',content:'Check the local fixture for regression tests.'}});
      }
      if(q.type==='system' && q.permissionMode) actual.push(q.permissionMode);
      if(q.type==='control_request'){
        const t=q.request.tool_name?.replace(/^mcp__excel-live__/,'');
        asks.push(t);
        const allow=t==='read_range' && (custom||!auto);
        if(t==='advanced_batch') assert.deepEqual(q.request.input,batch);
        if(t==='build_live_dashboard')assert.deepEqual(q.request.input,dashboard);
        const response=t==='AskUserQuestion'?{behavior:'allow',updatedInput:{...q.request.input,answers:{'确认追加修改范围直播看板!E3':'追加 E3 并继续'}}}:(approveBatch&&t==='advanced_batch')||(board&&t==='build_live_dashboard')?{behavior:'allow',updatedInput:q.request.input}:allow?{behavior:'allow',updatedInput:q.request.input,updatedPermissions:policy.remember}
          :{behavior:'deny',message:'Declined in test.'};
        push({type:'control_response',response:{subtype:'success',request_id:q.request_id,response}});
      }
      if(q.type==='result'){result=!q.is_error;child.stdin.end();}
    }
    if(problem) throw problem;
    const executed=readFileSync(path,'utf8').trim().split('\n');
    console.log(JSON.stringify({mode,actual,asks,executed,result}));
    assert.ok(result);
    assert.ok(actual.includes(auto?'auto':'default'));
    if(mode==='scope'){
      assert.deepEqual(asks,['AskUserQuestion','set_dashboard_filters']);
      assert.deepEqual(executed,['plan_task','vba_project_status']);
      return;
    }
    if(board){
      assert.deepEqual(asks,['build_live_dashboard']);
      assert.deepEqual(executed,calls);
      return;
    }
    if(approveBatch){
      assert.deepEqual(asks,['advanced_batch']);
      assert.deepEqual(executed,calls);
      assert.deepEqual(JSON.parse(readFileSync(path+'.batch','utf8')),batch);
      return;
    }
    assert.deepEqual(asks,custom?['read_range',...risk]:auto?risk:['read_range','vba_run_macro']);
    assert.deepEqual(executed,auto?regular:['read_range','read_range']);
  }finally{
    clearTimeout(timer);
    if(child.exitCode===null) child.kill();
    server.close();
    server.closeAllConnections();
    rmSync(root,{recursive:true,force:true,maxRetries:3});
  }
}
// Pipe a real CLI process to the Rust application's stream-json adapter.
// Use an ephemeral model endpoint and an MCP stub, never a desktop workbook.
async function hostRoundTrip(root) {
  const calls=['plan_task','build_live_dashboard','polish_dashboard','advanced_batch','batch_write','batch_format','modify_chart','vba_project_status','plan_task','AskUserQuestion','set_dashboard_filters','vba_run_macro','Bash'];
  const config=join(root,'mcp.json');
  const server=serve(calls,true);
  await new Promise(r=>server.listen(0,'127.0.0.1',r));
  mkdirSync(join(root,'claude'));
  writeFileSync(config,JSON.stringify({mcpServers:{'excel-live':{type:'stdio',command:process.execPath,args:[fixture],env:{
    NAMES:JSON.stringify([...new Set(calls)].filter(t=>!['Bash','AskUserQuestion'].includes(t))),EVENTS:join(root,'calls'),SIDE_TEST:root
  }}}}));
  const child=spawn(cli,['-p','--verbose','--input-format','stream-json','--output-format','stream-json','--include-partial-messages','--permission-prompt-tool','stdio','--mcp-config',config,...policy.auto,'--no-session-persistence'],{
    cwd:root,stdio:'inherit',windowsHide:true,env:{PATH:process.env.PATH,HOME:root,USERPROFILE:root,TEMP:tmpdir(),TMP:tmpdir(),
       ...(process.platform==='win32'?{SystemRoot:process.env.SystemRoot,COMSPEC:process.env.COMSPEC,APPDATA:root,LOCALAPPDATA:root}:{}),
       CLAUDE_CONFIG_DIR:join(root,'claude'),CLAUDE_CODE_DISABLE_NONESSENTIAL_TRAFFIC:'1',
       ANTHROPIC_API_KEY:'fixture-only',ANTHROPIC_BASE_URL:'http://127.0.0.1:'+server.address().port,
       NO_PROXY:'127.0.0.1,localhost',ENABLE_TOOL_SEARCH:'false'}
  });
  const stop=setTimeout(()=>child.kill(),30000);
  await new Promise(r=>child.once('exit',r));
  clearTimeout(stop);server.close();server.closeAllConnections();
}

if(process.env.SIDECAR_HOST_E2E){await hostRoundTrip(process.env.SIDECAR_HOST_E2E)}else{
await test('auto');
await test('manual');
await test('custom');
await test('six-controls');
await test('dashboard');
await test('dashboard-with-palette');

await test('scope');
}
