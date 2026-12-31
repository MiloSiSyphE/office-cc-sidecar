import { describe,it,expect } from 'vitest'
import { dashboardStatus,workbookKey } from './dashboard-state'
import { describePermission,newTurn,updateTurn,type Turn } from './chat'
import { findingPreview, visibilityContext, visibilityReport,failureMessage,type Visibility } from './visibility'

const book={sheet:'Raw',workbook:'样本.xlsx',workbookId:'f'.repeat(64),targetHwnd:'101',
  address:'A1',rows:1,cols:1,preview:[]}
const start=(id:string,name:string)=>({type:'assistant',message:{content:[{type:'tool_use',id,name,input:{sheet:'直播看板'}}]}})
const end=(id:string,payload:unknown,error=false)=>({type:'user',message:{content:[{type:'tool_result',tool_use_id:id,is_error:error,
  content:[{type:'text',text:typeof payload==='string'?payload:JSON.stringify(payload)}]}]}})
const done={type:'result',subtype:'success',result:'完成'}
const receipt={
  ok:true,status:'complete',sheet:'直播看板',workbook:book.workbook,sourceUnchanged:true,
  controls:Array(6).fill({}),charts:[{},{}],balances:{N26:0,N27:0,N28:0,N29:0},
  amountFormats:{A6:'#,##0',E6:'#,##0'},valuesAndFormulasPreserved:true,checkedFormulas:{board:72,helper:131},
    printSetup:{verified:true,zoom:false,fitToPagesWide:1,fitToPagesTall:1,orientation:2,centerHorizontally:true},
  contrast:{verified:true,samples:[{}]},view:{zoom:60,fitsWidth:true},warnings:[],
}
const phase=(turn:Turn)=>dashboardStatus(turn,book,false,false,false)?.phase
describe('Excel completion is independent of the CLI result',()=>{
  const first={...newTurn('做看板'),workbookKey:workbookKey(book)}
  const running=updateTurn(first,start('b','mcp__excel-live__build_live_dashboard'))
  const result=updateTurn(running,end('b',receipt))
  it('only offers filtering for a verified dashboard after the turn ends in the original workbook',()=>{
    expect(phase(running)).toBe('working')
    expect(phase(result)).toBe('working')
    const t=updateTurn(result,done)
    expect(phase(t)).toBe('ready')
    expect(t.tools[0]?.dashboard?.checks.join(' ')).toContain('宽 1 页 × 高 1 页')
    expect(dashboardStatus(t,{...book,sheet:'直播看板'},false,false,false)?.phase).toBe('ready')
    expect(dashboardStatus(t,{...book,workbookId:'e'.repeat(64)},false,false,false)?.phase).toBe('waiting')
    expect(dashboardStatus(t,book,true,false,false)?.phase).toBe('waiting')
    expect(dashboardStatus(t,null,false,false,false)?.phase).toBe('waiting')
    expect(phase(updateTurn(result,done,true))).toBe('review')
    expect(phase(updateTurn(result,{...done,is_error:true}))).toBe('review')
  })
  it('does not trust generic tool results, missing receipts, incomplete checks or unconfirmed tools',()=>{
    const spoof=updateTurn(first,start('b','mcp__unknown__build_live_dashboard'))
    expect(phase(updateTurn(updateTurn(spoof,end('b',receipt)),done))).toBeUndefined()
    for(const item of ['ok',{ok:true},{...receipt,status:'partial'},{...receipt,controls:[]},
      {...receipt,amountFormats:{A6:'#,##0',E6:'#,##0.00'}},{...receipt,checkedFormulas:{board:72,helper:0}},
      {...receipt,valuesAndFormulasPreserved:false},{...receipt,contrast:{}},{...receipt,balances:{N26:1}},{...receipt,printSetup:{}},{...receipt,warnings:['缺少打印机']}]) {
      expect(phase(updateTurn(updateTurn(running,end('b',item)),done))).toBe('review')
    }
    expect(phase(updateTurn(updateTurn(result,start('f','mcp__excel-live__batch_format')),done))).toBe('review')
  })
  it('preserves busy errors after a successful CLI turn',()=>{
    const t=updateTurn(updateTurn(updateTurn(result,start('f','mcp__excel-live__batch_format')),end('f','0x800AC472',true)),done)
    expect(phase(t)).toBe('review')
    expect(t.state).toBe('done')
    expect(t.tools[1]?.error).toBe('0x800AC472')
  })
  it('describes a scoped read-only color and print check',()=>{
    const d=describePermission({requestId:'a',input:{sheet:'报表',color_pairs:['#142F4E/#FFFFFF']},
      tool:'mcp__excel-live__check_presentation',remember:true,questions:[]})
    expect(d.label).toBe('检查配色与打印')
    expect(d.scope).toBe('报表')
    expect(d.impact).toContain('#142F4E/#FFFFFF')
  })
})

describe('hidden dimensions during import',()=>{
  const rows:Visibility={sheet:'Raw',axis:'rows',address:'1:145',hiddenCount:null,knownHidden:2,
    probes:4,unknown:['18:20'],errors:[{address:'1:145',method:'EntireRow',code:'0x800A03EC',rows:145,cols:16384}]}
  const failure={sheet:'Raw',item:'隐藏行',reason:'读取失败（0x800a03ec）',code:'0x800A03EC'}
  it('replaces first-of-kind samples with all returned spans from the v0.7.0 regression',()=>{
    const scans:Visibility[]=[
      {...rows,hiddenCount:2,hiddenSpans:['5:5','9:9'],unknown:[],errors:[],probes:145},
      {...rows,axis:'columns',address:'A:L',hiddenCount:1,knownHidden:1,hiddenSpans:['C:C'],unknown:[],errors:[],probes:12},
    ]
    const samples=[{sheet:'Raw',kind:'hidden_rows',address:'5:5'},{sheet:'Raw',kind:'hidden_columns',address:'C:C'}]
    expect(findingPreview(samples,scans).map(s=>s.address)).toEqual(['5:5','9:9','C:C'])
    expect(findingPreview(samples)).toEqual(samples)
    const clear=scans.map(row=>({...row,hiddenCount:0,knownHidden:0,hiddenSpans:[]}))
    expect(findingPreview(samples,clear)).toEqual([])
    expect(visibilityContext(clear).ranges).toEqual([])
    expect(visibilityContext(scans).ranges.map(item=>item.hiddenSpans)).toEqual([['5:5','9:9'],['C:C']])
  })
  it('retains more than eight spans together with unknown ranges, and flags chat truncation',()=>{
    const spans=Array.from({length:12},(_,i)=>(2*i+1)+':'+(2*i+1))
    const scan={...rows,knownHidden:12,hiddenSpans:spans}
    const dim=visibilityReport([scan]).incomplete[0]?.dimensions[0]
    expect(dim?.hiddenSpans).toEqual(spans)
    expect(dim?.unknown).toEqual(['18:20'])
    expect(visibilityContext([scan]).ranges[0]).toMatchObject({hiddenCount:null,hiddenSpans:spans,unknown:['18:20']})
    expect(visibilityContext(Array(90).fill(scan)).truncated).toBe(true)
  })
  it('groups two axes by sheet, preserves missing ranges and deduplicates HRESULTs',()=>{
    const d=visibilityReport([rows],[failure,{...failure,item:'隐藏列'},{...failure,sheet:'周报'}])
    expect(d.problemCount).toBe(2)
    expect(d.incomplete[0]?.dimensions.map(r=>r.label)).toEqual(['隐藏行 未知（已确认 2）','隐藏列 未知'])
    expect(d.incomplete[0]?.dimensions[0]?.unknown).toEqual(['18:20'])
    expect(d.incomplete[0]?.message).toBe('读取失败（0x800A03EC）')
    expect(failureMessage([{...failure,item:'外部链接'}])).toBe('读取失败（0x800A03EC）')
  })
  it('keeps recovered probes available but never maps null or a missing axis to zero',()=>{
    const recovered={...rows,hiddenCount:0,knownHidden:0,unknown:[]}
    const d=visibilityReport([recovered])
    expect(d.completed[0]?.probes).toHaveLength(1)
    expect(d.completed[0]?.dimensions.map(r=>r.label)).toEqual(['隐藏行 0'])
    expect(d.problemCount).toBe(0)
    expect(visibilityReport([{...recovered,hiddenCount:null}]).incomplete[0]?.dimensions[0]?.label).toBe('隐藏行 未知')
  })
})
