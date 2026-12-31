import { describe, expect, it } from 'vitest'
import { describePermission, groupTools, newTurn, parsePermission, runStatus, updateTurn, type Tool } from './chat'
import { describeMode, type PermissionPolicy } from './permission-policy'

const policy:PermissionPolicy = {
  autoMode:true,regularExcel:true,always:[],session:[],effectiveMode:'unknown',
  model:'example-model',cliVersion:'2.1.358',reason:'',
}
const ask=(tool_name:string,input:Record<string,unknown>,sidecarScope?:string)=>parsePermission({
  type:'control_request',request_id:'x',request:{subtype:'can_use_tool',tool_name,input,sidecarScope},
})!

describe('Runtime permission mode',()=>{
  it('only reports Auto Mode on an actual acknowledgement',()=>{
    expect(describeMode(null).label).toBe('模式待确认')
    expect(describeMode(policy).label).toBe('模式待确认')
    expect(describeMode({...policy,effectiveMode:'default'}).label).toBe('默认模式')
    expect(describeMode({...policy,effectiveMode:'auto'}).label).toBe('Auto')
    expect(describeMode({...policy,effectiveMode:'test-mode'}).detail).toBe('test-mode')
  })
  it('defaults to one-time decisions and only honors host-scoped Excel grants',()=>{
    const action = 'mcp__excel-live__read_range'
    expect(ask(action,{}).remember).toBe(false)
    expect(ask(action,{},'once').remember).toBe(false)
    expect(ask(action,{sidecarScope:'remember'}).remember).toBe(false)
    expect(ask(action,{},'remember').remember).toBe(true)
    expect(ask('Bash',{},'remember').remember).toBe(false)
    expect(ask('mcp__excel-other__read_range',{},'remember').remember).toBe(false)
    expect(ask('mcp__excel-live__vba_run_macro',{macro_name:'例程'},'once').remember).toBe(false)
  })
  it('describes commands, sensitive macros and chart destinations in readable terms',()=>{
    expect(describePermission(ask('Bash',{command:'dir'})).label).toBe('运行系统命令')
    const macro = describePermission(ask('mcp__excel-live__vba_run_macro',{macro_name:'例程',args:['机密']}))
    expect(macro.impact).toContain('外部系统')
    expect(macro.scope).toBe('例程')
    expect(JSON.stringify(macro)).not.toContain('机密')
    const chart=describePermission(ask('mcp__excel-live__create_chart',{
      source_sheet:'周报',source_range:'A1:E13',dest_sheet:'看板',dest_range:'A2:I14',series_names:['净成交额'],
    }))
    expect(chart.scope).toBe('周报!A1:E13 → 看板!A2:I14')
    expect(chart.impact).toContain('净成交额')
    expect(describePermission(ask('mcp__excel-live__excel_object',{action:'set',member:'Weight'})).label).toContain('修改')
  })
  it('summarizes batches without expanding workbook values',()=>{
    const write=ask('mcp__excel-live__batch_write',{sheet:'周报',blocks:[
      {start_cell:'A1',values:[['表头','净成交额']]},{start_cell:'A2',values:[['W09',22748.31]]},
    ]})
    expect(describePermission(write).scope).toBe('周报 · 2 个区域')
    expect(describePermission(write).impact).toContain('A2 起 1 行 × 2 列')
    expect(describePermission(write).impact).not.toContain('22748')
    const format=ask('mcp__excel-live__batch_format',{sheet:'周报',formats:[{range:'B2:B14',autofit:'rows'}]})
    expect(describePermission(format).impact).toContain('整行或整列')
  })
})

describe('Chat progress',()=>{
  it('prioritizes a pending decision and a stop over streamed text or execution',()=>{
    const pending=ask('mcp__excel-live__read_range',{sheet:'数据'})
    const question=ask('AskUserQuestion',{questions:[{question:'统计周期？'}]})
    const turn=newTurn('周报')
    expect(runStatus(turn)).toBe('正在思考')
    const text={...turn,partial:'开始'}
    expect(runStatus(text)).toBe('正在生成回答')
    const tool = {type:'tool_use',id:'f',name:'mcp__excel-live__batch_write',input:{sheet:'周报',blocks:[{start_cell:'A1'}]}}
    const executing=updateTurn(text,{type:'assistant',message:{content:[tool]}})
    expect(runStatus(executing)).toBe('正在执行')
    expect(runStatus(executing,pending)).toBe('等待授权')
    expect(runStatus(executing,question)).toBe('等待你回答')
    expect(runStatus(executing,pending,true)).toBe('正在停止')
    expect(executing.tools[0]).toMatchObject({label:'批量写入',scope:'周报 · 1 个区域'})
  })
  it('only groups consecutive successes and preserves every target and failure',()=>{
    const read:Tool = {id:'a',label:'读取单元格',scope:'周报!A1',state:'done'}
    const items:Tool[] = [read,{...read,id:'b',scope:'周报!B1'},{...read,id:'c',state:'failed'},
      {...read,id:'d'},{...read,id:'e',label:'批量写入'},{...read,id:'f',state:'unknown'}]
    const groups=groupTools(items)
    expect(groups.map(g=>g.length)).toEqual([2,1,1,1,1])
    expect(groups.flat()).toEqual(items)
  })
})
