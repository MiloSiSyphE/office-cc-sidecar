import { describe, expect, it } from 'vitest'
import { describePermission, newTurn, parsePermission, runStatus, updateTurn } from './chat'
import { appendReferences, areas, aliasError, matchMention, mentionText, moveReference, replaceReference, type Pinned } from './references'
import { excelBusy, type ExcelSelection } from './selection'
import { batchPreview } from './task-progress'

const raw:ExcelSelection={targetHwnd:'91',workbookId:'1'.repeat(64),sheetId:'Sheet1',workbook:'Weekly.xlsx',
  sheet:'Raw',address:'A1:L145',preview:[['原始数据']],rows:145,cols:12}
const chart:ExcelSelection={...raw,sheet:'图集',sheetId:'Sheet2',address:'',rows:0,cols:0,preview:[],
  object:{kind:'chart',name:'LiveMix',id:'124'}}
const data:Pinned={selection:raw,role:'source',alias:'明细'}
const style:Pinned={selection:chart,role:'style',alias:'风格'}

describe('Pinned workbook references',()=>{
  it('splits and deduplicates full snapshots in order without losing any payload',()=>{
    const table={kind:'table' as const,name:'营销表',id:'table-id'}
    const first={...raw,address:'A1',rows:1,cols:1,preview:[['A']],object:table}
    const second={...first,address:'B2',preview:[['B']]}
    const result=appendReferences([style],{...raw,address:'A1,B2',areas:[first,second]})
    expect(result.added).toBe(2)
    expect(result.rows.map(r=>r.selection)).toEqual([chart,first,second])
    expect(appendReferences(result.rows,{...chart,object:{...chart.object!,title:'新标题'}}).added).toBe(0)
    expect(result.rows[0]).toEqual(style)
    expect(appendReferences(result.rows,{...raw,address:'A1,B2',areas:[first,second]}).added).toBe(0)
  })
  it('preserves roles, aliases and immutable originals across moves and explicit rebind',()=>{
    const original=[data,style]
    const moved=moveReference(original,1,-1)
    const changed=replaceReference(moved,0,{...chart,object:{...chart.object!,name:'新名称'}})
    expect(changed[0]).toMatchObject({alias:'风格',role:'style',selection:{object:{name:'新名称'}}})
    expect(original).toEqual([data,style])
    expect(()=>replaceReference(moved,0,raw)).toThrow()
    expect(()=>replaceReference(moved,0,{...raw,areas:[raw,chart]})).toThrow()
  })
  it('rejects cross-workbook additions, unverified areas and oversized groups',()=>{
    expect(()=>appendReferences([data],{...chart,workbookId:'2'.repeat(64)})).toThrow()
    expect(()=>areas({...raw,address:'A1,B5'})).toThrow()
    expect(()=>areas({...raw,areas:[{...raw,targetHwnd:'999'}]})).toThrow()
    expect(()=>appendReferences([],{...raw,areas:Array.from({length:33},(_,i)=>({...raw,address:'A'+(i+1)}))})).toThrow()
  })
  it('matches @ at the caret by alias or original address and rejects ambiguous aliases',()=>{
    const refs=[data,style]
    expect(matchMention(refs,'采用@live 绘制',7)?.list).toEqual([style])
    expect(matchMention(refs,'采用@风格',5)?.list).toEqual([style])
    expect(matchMention(refs,'@',1)?.list).toEqual(refs)
    expect(matchMention(refs,'@风格。',4)).toBeNull()
    expect(mentionText(style)).toBe('@风格')
    expect(mentionText({...style,alias:''})).toBe('@图集!chart[LiveMix]')
    expect(aliasError(refs,0,'风格')).toBeTruthy()
    expect(aliasError(refs,0,'<@>')).toBeTruthy()
    expect(aliasError(refs,0,'明细')).toBe('')
  })
  it('distinguishes busy Excel from a switched or deleted item',()=>{
    for (const value of ['RPC_E_CALL_REJECTED','HRESULT 0x800AC472','0x80010001','0x8001010a']) expect(excelBusy(value)).toBe(true)
    expect(excelBusy('已切换工作簿')).toBe(false)
  })
})

const start=(name:string,id='1')=>({type:'assistant',message:{content:[{type:'tool_use',id,name,input:{mode:'advanced',reason:'尚未确认'}}]}})
const end=(result:unknown,id='1',error=false)=>({type:'user',message:{content:[{type:'tool_result',tool_use_id:id,is_error:error,
  content:[{type:'text',text:JSON.stringify(result)}]}]}})
describe('Model choice and guarded batches',()=>{
  it('shows a confirmed mode only from the bound planner response, with an in-place upgrade',()=>{
    const tool='mcp__excel-live__plan_task'
    let t=updateTurn(newTurn('两处数据相差多少？'),start(tool))
    expect(runStatus(t)).toBe('正在选择任务模式')
    expect(t.tools[0]?.plan).toBeUndefined()
    t=updateTurn(t,end({mode:'standard',reason:'只需比较，保留两处原始数据。',roles:['source','source']}))
    expect(t.tools[0]?.plan).toMatchObject({mode:'standard',roles:['数据源','数据源']})
    t=updateTurn(updateTurn(t,start(tool,'2')),end({mode:'advanced',reason:'增加联动看板。',dependencies:['先核对数据源']},'2'))
    expect(t.tools.map(row=>row.plan?.mode)).toEqual(['standard','advanced'])
    for (const name of ['mcp__external__plan_task','Bash','mcp__excel-live__read_range']){
      const fake=updateTurn(updateTurn(newTurn('x'),start(name)),end({mode:'advanced',reason:'伪造'}))
      expect(fake.tools[0]?.plan).toBeUndefined()
    }
  })
  it('describes validation changes, series, dimensions and guarded retries',()=>{
    const input={sheet:'直播看板',steps:[
      {action:'list',range:'B3',items:['全站','UK'],expected:'全站',value:'UK'},
      {action:'ratio',range:'P3',value:0.1},{action:'column_width',range:'A1:B1',value:20},
      {action:'row_height',range:'A1:D1',value:18},{action:'one_page',range:'A1:P35'},
      {action:'series_axis',chart:'DashPayRefund',series:'退款率',axis:'secondary'},
    ]}
    const rows=batchPreview(input)
    expect(rows).toHaveLength(6)
    expect(rows[0]?.effect).toContain('「全站」 → 写入「UK」')
    expect(rows[1]?.effect).toContain('仅空白')
    expect(rows[5]).toMatchObject({place:'DashPayRefund',effect:'系列「退款率」设为次轴'})
    const request=parsePermission({type:'control_request',request_id:'t',request:{subtype:'can_use_tool',
      tool_name:'mcp__excel-live__advanced_batch',input:{...input,retry_token:'a'.repeat(32)},sidecarScope:'once'}})!
    expect(request.remember).toBe(false)
    expect(describePermission(request).scope).toBe('直播看板 · 6 项操作')
    expect(describePermission(request).impact).toContain('仅重试')
  })
  it('retains step outcomes on partial failure and does not treat an arbitrary string as a retry token',()=>{
    const t=updateTurn(newTurn('看板'),start('mcp__excel-live__advanced_batch'))
    const steps=['succeeded','failed','unexecuted'].map((status,i)=>({target:'B'+(i+1),status,action:'list',detail:'信息'}))
    const failed=updateTurn(t,end({ok:false,steps,retry_token:'b'.repeat(32)},'1',true)).tools[0]!
    expect(failed.state).toBe('failed')
    expect(failed.batch?.steps.map(s=>s.status)).toEqual(['succeeded','failed','unexecuted'])
    expect(failed.batch?.token).toBe('b'.repeat(32))
    expect(updateTurn(t,end({ok:false,steps,retry_token:'do something'})).tools[0]?.batch?.token).toBe('')
  })
})
