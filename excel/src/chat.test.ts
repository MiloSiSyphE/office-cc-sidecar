import { describe, it, expect } from 'vitest'
import { newTurn, operationHistory, parsePermission, toolLabel, updateTurn } from './chat'
const delta = (text:string) => ({ type:'stream_event', event:{ type:'content_block_delta', delta:{ type:'text_delta', text } } })
const done = { type:'result', subtype:'success', result:'第一行' }

describe('Claude stream-json', () => {
  it('orders overlapping COM calls by start and preserves scopes and missing results',()=>{
    const read = {seq:1,tool:'read_range',mutating:false,phase:'started' as const,sheet:'明细',range:'A1'}
    const write = {seq:2,tool:'write_range',mutating:true,phase:'started' as const,sheet:'汇总',range:'C2:C5'}
    const history = operationHistory([
      {...write,seq:3,callSeq:2,phase:'failed',range:undefined},
      {...read,seq:4,callSeq:1,phase:'succeeded'},
      write,read,{...write,seq:5,callSeq:5},
    ])
    expect(history.map(row=>[row.seq,row.phase,row.range])).toEqual([
      [1,'succeeded','A1'],[2,'failed','C2:C5'],[5,'started','C2:C5'],
    ])
    expect(toolLabel('write_range')).toBe('写入单元格')
    expect(toolLabel('mcp__excel-live__write_range')).toBe('写入单元格')
    expect(toolLabel('other_tool')).toBe('other_tool')
  })
  it('deduplicates deltas, assistant and final result without exposing private blocks', () => {
    let t = updateTurn(newTurn('问题'),delta('第一'))
    expect(t.partial).toBe('第一')
    t = updateTurn(t,delta('行'))
    t = updateTurn(t,{ type:'assistant',message:{ content:[{type:'thinking',thinking:'不可见'},{type:'text',text:'第一行'}] } })
    expect(updateTurn(t,done)).toMatchObject({text:'第一行',partial:'',state:'done'})
    expect(JSON.stringify(t)).not.toContain('不可见')
  })
  it('merges tool lifecycle by id and never infers success without a tool result', () => {
    const tool = {type:'tool_use', id:'1',name:'mcp__excel-live__read_range'}
    let t = updateTurn(newTurn('问题'),{type:'stream_event',event:{type:'content_block_start',content_block:tool}})
    t = updateTurn(t,{type:'assistant',message:{content:[{...tool,input:{sheet:'明细',range:'A1'}},{...tool,id:'2'}]}})
    expect(t.tools).toHaveLength(2)
    expect(t.tools[0]?.scope).toBe('明细!A1')
    t = updateTurn(t,{type:'user',message:{content:[{type:'tool_result',tool_use_id:'1',is_error:true,content:'忙'}]}})
    expect(updateTurn(t,done).tools.map(x=>x.state)).toEqual(['failed','unknown'])
  })
  it('handles interrupt, failure and stale events', () => {
    const t = updateTurn(newTurn('问题'),delta('已分析'))
    const stopped = updateTurn(t,{type:'result',is_error:true},true)
    expect(stopped).toMatchObject({state:'stopped',text:'已分析'})
    expect(updateTurn(stopped,done)).toBe(stopped)
    expect(updateTurn(t,{type:'result',errors:['登录失效'],subtype:'error_during_execution'}).error).toBe('登录失效')
  })
  it('only interprets AskUserQuestion as a questionnaire', () => {
    const request = {subtype:'can_use_tool',tool_name:'AskUserQuestion',input:{questions:[{question:'要按月吗？'}]}}
    const packet = {type:'control_request',request_id:'q',request}
    expect(parsePermission(packet)?.questions).toHaveLength(1)
    expect(parsePermission({...packet,request:{...request,tool_name:'Write'}})?.questions).toHaveLength(0)
    expect(parsePermission({type:'control_response'})).toBeNull()
  })
})
