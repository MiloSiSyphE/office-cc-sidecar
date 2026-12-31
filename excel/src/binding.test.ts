import {describe,expect,it} from 'vitest'
import {bindingRetry,belongsTo,matchesRetry,observeSelection,observeStatus,restoredCopy} from './binding'
import type {Binding,ExcelSelection,Status} from './selection'
import {appendReferences,replaceReference} from './references'
import {previewChanges} from './reference-preview'
import {parsePermission,runStatus,newTurn,describePermission} from './chat'

const binding:Binding={name:'A.xlsx',path:'C:/A.xlsx',bindingId:'a'.repeat(32),workbookId:'e'.repeat(64),
  valid:true,targetHwnd:'30',excelPid:20,kind:'copy',copyAccess:true}
const original:ExcelSelection={bindingId:binding.bindingId,workbook:binding.name,workbookId:binding.workbookId,
  targetHwnd:binding.targetHwnd,sheet:'直播看板',sheetId:'Sheet4',rows:1,cols:1,address:'N3',preview:[['支付单量']]}
const active:Status={binding,selection:original,excel:true,watch:true,watchError:null,dockError:null,docked:true,pinned:false}

describe('Current binding alone owns the interaction',()=>{
  it('offers retry only for a host ticket, and checks the full candidate after activation',()=>{
    const ticket={message:'Excel 已打开，但固定失败',retryId:'pending',candidate:binding}
    expect(bindingRetry(ticket)).toEqual(ticket)
    expect(bindingRetry(ticket.message)).toBeNull()
    expect(bindingRetry({...ticket,retryId:''})).toBeNull()
    for (const [field,value] of Object.entries({kind:'guess',path:'',name:'',excelPid:0,targetHwnd:'0'})) {
      expect(bindingRetry({...ticket,candidate:{...binding,[field]:value}})).toBeNull()
    }
    expect(matchesRetry(binding,ticket.candidate)).toBe(true)
    for (const [field,value] of Object.entries({kind:'original',path:'D:/A.xlsx',name:'B.xlsx',excelPid:12,targetHwnd:'99'})) {
      expect(matchesRetry({...binding,[field]:value},ticket.candidate)).toBe(false)
    }
  })
  it('rejects another workbook including recycled handles, same path reopen and stale multi-area segments',()=>{
    for(const field of ['workbook','workbookId','bindingId','targetHwnd']){
      const other={...original,[field]:'other'}
      expect(belongsTo(other,binding)).toBe(false)
      expect(observeSelection(active,other)).toBe(active)
      expect(observeSelection(active,{...original,areas:[original,other]})).toBe(active)
      expect(observeStatus(active,{...active,selection:other}).selection).toBeNull()
      expect(()=>appendReferences([{selection:original,role:'auto',alias:''}],other)).toThrow()
      expect(()=>replaceReference([{selection:original,role:'auto',alias:''}],0,other)).toThrow()
    }
  })
  it('requires a matching confirmation ID for any replacement, clears stale selection, keeps stale invalidations away',()=>{
    const next={...binding,bindingId:'b'.repeat(32),copyAccess:false}
    const replacement={...active,binding:next}
    expect(observeStatus(active,replacement)).toBe(active)
    const committed=observeStatus(active,replacement,next.bindingId)
    expect(committed.binding).toEqual(next)
    expect(committed.selection).toBeNull()
    expect(observeStatus(committed,active)).toBe(committed)
    expect(observeSelection(committed,original)).toBe(committed)
    expect(observeStatus(active,{...active,binding:{...binding,path:'D:/A.xlsx'}})).toBe(active)
    expect(observeStatus(active,{...active,binding:{...binding,excelPid:25}})).toBe(active)
  })
  it('resumes after cell editing, never auto-resumes a lost binding',()=>{
    const edited=observeStatus(active,{...active,watchError:'0x800AC472'})
    expect(edited.selection).toBeNull()
    expect(observeSelection(edited,original)).toEqual(active)
    const lost=observeStatus(active,{...active,binding:{...binding,valid:false,copyAccess:false}})
    expect(lost.selection).toBeNull()
    expect(observeSelection(lost,original)).toBe(lost)
    expect(observeStatus(lost,active)).toBe(lost)
  })
  it('preserves immutable snapshots, reports actual changed cell addresses and metadata',()=>{
    const current={...original,preview:[['净成交额']]}
    expect(previewChanges(original,current)).toEqual(['N3　支付单量 → 净成交额'])
    expect(original.preview).toEqual([['支付单量']])
    expect(previewChanges({...original,address:'AA4:AB5',preview:[[1,2],[3,4]]},
      {...original,address:'AA4:AB5',preview:[[1,2],[3,0]]})).toEqual(['AB5　4 → 0'])
    expect(()=>previewChanges(original,{...current,bindingId:'bad'})).toThrow()
    expect(()=>previewChanges(original,{...current,address:'N4'})).toThrow()
    const chart={...original,address:'',preview:[],object:{kind:'chart' as const,name:'趋势',id:'44',title:'净额'}}
    expect(previewChanges(chart,{...chart,object:{...chart.object,title:'支付额'}})).toEqual(['标题　净额 → 支付额'])
  })
  it('distinguishes host-verified scope clarification from permission and freeform questions',()=>{
    const input={questions:[{question:'确认追加修改范围直播看板!E3',options:[{label:'追加 E3 并继续'},{label:'取消本轮'}]}]}
    const request={subtype:'can_use_tool',tool_name:'AskUserQuestion',input,sidecarScope:'clarify'}
    const packet={type:'control_request',request_id:'q',request}
    const scope=parsePermission(packet)!
    expect(scope.clarify).toBe(true)
    expect(scope.remember).toBe(false)
    expect(runStatus(newTurn('恢复筛选'),scope)).toBe('等待确认修改范围')
    expect(parsePermission({...packet,request:{...request,sidecarScope:'once'}})?.clarify).toBe(false)
    expect(parsePermission({...packet,request:{...request,tool_name:'Write'}})?.clarify).toBe(false)
    const details=describePermission({...scope,tool:'mcp__excel-live__set_dashboard_filters',input:{B3:'全站',E3:'全部',sheet:'直播看板'}})
    expect(details.scope).toBe('直播看板 · B3 · E3')
    expect(details.impact).toContain('B3 → 全站，E3 → 全部')
  })
})

describe('Rewind handoff to a new copy of the same workbook',()=>{
  const copy:Binding={...binding,bindingId:'b'.repeat(32),workbookId:'f'.repeat(64),
    path:'C:/recovered/A.xlsx',excelPid:25,targetHwnd:'71',copyAccess:false}
  const receipt={
    id:42,workbookRestored:true,restoredPath:copy.path,
    status:{...active,binding:copy,watch:false},
    report:{...copy,sheets:1,formulas:2,tables:0,pivots:0,charts:0,issues:0,partial:false,findings:[]},
  }
  it('accepts a matching receipt before the watcher starts and discards old events',()=>{
    const handoff=restoredCopy(binding,receipt)!
    expect(observeStatus(active,receipt.status)).toBe(active)
    const waiting=observeStatus(active,handoff.status,handoff.report.bindingId)
    expect(waiting.binding).toEqual(copy)
    expect(waiting.watch).toBe(false)
    expect(waiting.selection).toBeNull()
    expect(observeStatus(waiting,active)).toBe(waiting)
    const selection={...original,bindingId:copy.bindingId,workbookId:copy.workbookId,targetHwnd:copy.targetHwnd}
    const ready=observeStatus(waiting,{...waiting,watch:true,selection})
    expect(ready.selection).toEqual(selection)
    expect(observeSelection(ready,original)).toBe(ready)
    expect(observeStatus(ready,{...active,binding:{...binding,valid:false}})).toBe(ready)
    expect(restoredCopy(copy,receipt)).toBeNull()
  })
  it('refuses stale, partial and inconsistent host receipts',()=>{
    expect(restoredCopy(binding,{...receipt,workbookRestored:false})).toBeNull()
    expect(restoredCopy(binding,{...receipt,status:undefined})).toBeNull()
    expect(restoredCopy(binding,{...receipt,report:undefined})).toBeNull()
    expect(restoredCopy(binding,{...receipt,report:{...receipt.report,workbookId:undefined}})).toBeNull()
    expect(restoredCopy(binding,{...receipt,report:{...receipt.report,excelPid:undefined}})).toBeNull()
    expect(restoredCopy(binding,{...receipt,restoredPath:binding.path})).toBeNull()
    for(const [field,value] of Object.entries({bindingId:binding.bindingId,workbookId:binding.workbookId,
      excelPid:binding.excelPid,targetHwnd:binding.targetHwnd,path:binding.path,name:'other.xlsx'})) {
      expect(restoredCopy(binding,{...receipt,report:{...receipt.report,[field]:value}})).toBeNull()
    }
  })
  it('never reuses an old identity, the original workbook or an earlier approval',()=>{
    for(const change of [{bindingId:binding.bindingId},{workbookId:binding.workbookId},{path:binding.path.toLowerCase()},
      {kind:'original' as const},{valid:false},{copyAccess:true}]) {
      const candidate={...copy,...change}
      expect(restoredCopy(binding,{...receipt,restoredPath:candidate.path,
        report:{...receipt.report,...change},status:{...receipt.status,binding:candidate}})).toBeNull()
    }
  })
})
