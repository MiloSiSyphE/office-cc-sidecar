// Offline summary of a Sidecar log. Print counts, timings and standard tool
// categories only. COM events can arrive after turn.finished, so join by key.
import { readFileSync } from 'node:fs'
if (!process.argv[2]) throw Error('Usage: node scripts/review-log.mjs FILE.jsonl')
const rows=readFileSync(process.argv[2],'utf8').replace(/^\uFEFF/,'').trim().split(/\r?\n/).filter(Boolean).map(s=>JSON.parse(s))
const active=new Map(),turns=new Map(),key=(x)=>x.id+'/'+x.turnId
for (const e of rows) {
  if(e.event==='turn.sent'){
    const t={turn:e.turnId,bindingId:/^[0-9a-f]{32}$/i.test(e.bindingId)?e.bindingId:null,copyAllowed:0,scopeBlocks:0,mode:null,cliOk:null,elapsedMs:null,calls:0,failed:0,review:0,requests:0,questions:0,waitMs:0,
      approvals:{build:0,object:0,shell:0,vba:0,other:0},buildReturnedMs:null,callsAfterBuild:0,comFailed:0,excelBusy:0,comMs:0}
    active.set(e.id,{t,start:e.tsMs,pending:new Map()})
    turns.set(key(e),t)
  }
  if(e.event.startsWith('com.')){
    const t=turns.get(key(e))
    if (t&&['com.failed','com.succeeded'].includes(e.event)){
      t.comMs+=e.durationMs??0
      if(e.event==='com.failed')t.comFailed++
      if(['0x800AC472','0x80010001','0x8001010A'].includes(e.hresult))t.excelBusy++
    }
    continue
  }
  const turn=active.get(e.id)
  if(!turn)continue
  const {t,pending,start}=turn
  if(e.event==='permission.copy_allow')t.copyAllowed++
  if(e.event==='permission.preflight_block')t.scopeBlocks++
  if(e.event==='task.mode'&&e.succeeded&&['standard','advanced'].includes(e.requested))t.mode=e.requested
  if(e.event==='tool.started'){
    t.calls++
    if(t.buildReturnedMs!=null)t.callsAfterBuild++
  }
  if(e.event==='tool.failed'||e.event==='tool.unfinished')t.failed++
  if(e.event==='tool.review')t.review++
  if(e.event==='tool.succeeded'&&e.tool==='build_live_dashboard'&&t.buildReturnedMs==null)t.buildReturnedMs=e.tsMs-start
  if(e.event==='permission.request'){
    const category=e.category==='question'?'question':e.tool==='build_live_dashboard'?'build':e.tool==='excel_object'?'object':
      ['Bash','PowerShell'].includes(e.tool)?'shell':e.category==='vba'?'vba':'other'
    if(category==='question')t.questions++
    else {t.approvals[category]++;t.requests++}
    pending.set(e.seq,{ts:e.tsMs,category})
  }
  if(e.event==='permission.reply'&&pending.size){
    const [n,v]=pending.entries().next().value
    if(v.category!=='question')t.waitMs+=Math.max(0,e.tsMs-v.ts)
    pending.delete(n)
  }
  if(e.event==='turn.finished'){
    t.cliOk=e.cliOk??e.ok
    t.elapsedMs=e.durationMs??(e.tsMs-start)
    t.review=e.reviewTools??t.review
    active.delete(e.id)
  }
}
console.log(JSON.stringify({events:rows.length,turns:[...turns.values()]},null,2))
