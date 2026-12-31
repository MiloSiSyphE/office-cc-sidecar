import { tr, systemText } from './i18n'
export type Failure={item:string;reason:string;sheet:string;code?:string}
export type Finding={sheet:string;address:string;kind:string}
export type Visibility={
  sheet:string
  axis:'rows'|'columns'
  address:string
  hiddenCount:number|null
  knownHidden:number
  unknown:string[]
  hiddenSpans?:string[]
  probes:number
  errors:{address:string;rows:number;cols:number;method:string;code:string}[]
}
type Group={
  sheet:string
  incomplete:boolean
  rows?:Visibility
  columns?:Visibility
  problems:Failure[]
}

const axisLabel={rows:'隐藏行',columns:'隐藏列'}
function axisFor(item:string) {
  if(item===axisLabel.rows || item==='hidden_rows') return 'rows'
  if(item===axisLabel.columns || item==='hidden_columns') return 'columns'
}

// Import.findings has only one example per kind across the workbook.
// Rebuild hidden locations from the per-sheet scan, including a second
// span on the same sheet and any sheets absent from the sampled findings.
export function findingPreview(findings:Finding[],visibility:Visibility[]=[],limit=3) {
  const samples=findings.filter(f=>{
    const axis=axisFor(f.kind)
    return !axis || !visibility.some(scan=>scan.sheet===f.sheet && scan.axis===axis && scan.hiddenSpans)
  }).slice(0,limit)
  for (const row of visibility) {
    for (const address of row.hiddenSpans??[]) {
      if(samples.length>=limit) return samples
      samples.push({sheet:row.sheet,address,kind:'hidden_'+row.axis})
    }
  }
  return samples
}

// Keep very large workbooks within a reasonable follow-up message. The
// interactive report always retains the complete set of returned ranges.
export function visibilityContext(visibility:Visibility[]=[]) {
  let remaining=8192
  const ranges=[]
  for(const row of visibility) {
    if(!row.hiddenSpans?.length && row.hiddenCount===0 && !row.unknown?.length) continue
    const item={sheet:row.sheet,axis:row.axis,hiddenSpans:row.hiddenSpans,
      hiddenCount:row.unknown?.length?null:row.hiddenCount,knownHidden:row.knownHidden,unknown:row.unknown}
    remaining-=JSON.stringify(item).length
    if(remaining<0) return {ranges,truncated:true}
    ranges.push(item)
  }
  return {ranges,truncated:false}
}

// Older Excel versions include the HRESULT in the reason as well as
// returning it separately. Keep each code once per group, never per probe.
export function failureMessage(failures:Failure[],probes:Visibility['errors']=[]) {
  const codes=new Set<string>()
  const reasons=new Set<string>()
  const add=(raw:string)=>{
    if(raw) codes.add(/^0x[0-9a-f]{8}$/i.test(raw)?'0x'+raw.slice(2).toUpperCase():raw)
  }
  for(const f of failures) {
    add(f.code?.trim() || '')
    const reason=(f.reason || '').replace(/(?:HRESULT\s*[:：=]?\s*)?0x([\da-f]{8})/ig,(_,hex:string)=>{
      add('0x'+hex)
      return ''
    }).replace(/[（(]\s*[)）]/g,'').trim()
    if (reason && !/^[.,，。：:\s]+$/.test(reason)) reasons.add(reason)
  }
  for (const error of probes) add(error.code)
  return [...reasons].map(systemText).join(' ') + (codes.size ? tr('（',' (')+[...codes].join(tr('、',', '))+tr('）',')'):'')
}

export function visibilityReport(visibility:Visibility[]=[],failures:Failure[]=[]) {
  const groups=new Map<string,Group>()
  const other:Failure[]=[]
  function entry(sheet:string) {
    const group:Group=groups.get(sheet) ?? {sheet,incomplete:false,problems:[]}
    groups.set(sheet,group)
    return group
  }
  for (const result of visibility) {
    const g=entry(result.sheet)
    g[result.axis]=result
    if (result.hiddenCount==null || result.unknown?.length) g.incomplete=true
  }
  for (const failure of failures) {
    if (!axisFor(failure.item)) {
      other.push(failure)
      continue
    }
    const g=entry(failure.sheet)
    g.incomplete=true
    g.problems.push(failure)
  }
  const grouped=[...groups.values()].map(g=>{
    const probes:Visibility['errors']=[]
    const dimensions=(['rows','columns'] as const).flatMap(axis=>{
      const row=g[axis]
      const failed=g.problems.some(f=>axisFor(f.item)===axis)
      if(!row && !failed) return []
      const hiddenCount=failed || row?.unknown?.length?null:row?.hiddenCount
      const count=hiddenCount==null?tr('未知','unknown')+(row?.knownHidden?tr('（已确认 '+row.knownHidden+'）',' ('+row.knownHidden+' confirmed)'):''):String(hiddenCount)
      probes.push(...row?.errors || [])
      const label=tr(axisLabel[axis],axis==='rows'?'Hidden rows':'Hidden columns')
      return [{label:label+' '+count, ...row}]
    })
    return {...g,dimensions,message:failureMessage(g.problems,probes),probes}
  })
  const incomplete=grouped.filter(g=>g.incomplete)
  const completed=grouped.filter(g=>!g.incomplete)
  return {incomplete,completed,other,problemCount:incomplete.length+other.length}
}
