import type { Binding, Candidate, ExcelSelection, Status } from './selection'
import type { RewindResult } from './chat'

export type BindingRetry={
  retryId:string
  message:string
  candidate:Candidate & Pick<Binding,'kind'>
}

// Only a host-issued ticket can retry a pending workbook. Do not infer a
// workbook from a localized error, a file path, or the current Excel window.
export function bindingRetry(error:unknown):BindingRetry|null {
  if (!error || typeof error!=='object') return null
  const {retryId,message,candidate:c}=error as Partial<BindingRetry>
  if (typeof retryId!=='string' || !retryId || typeof message!=='string' || !message ||
    !c || (c.kind!=='copy' && c.kind!=='original') ||
    typeof c.name!=='string' || !c.name || typeof c.path!=='string' || !c.path ||
    typeof c.targetHwnd!=='string' || !/^[1-9]\d*$/.test(c.targetHwnd) ||
    !Number.isSafeInteger(c.excelPid) || c.excelPid<=0) return null
  return {retryId,message,candidate:c}
}

export function matchesRetry(actual:Binding,expected:BindingRetry['candidate']) {
  return actual.kind===expected.kind && actual.path===expected.path && actual.name===expected.name &&
    actual.excelPid===expected.excelPid && actual.targetHwnd===expected.targetHwnd
}

export function belongsTo(s:ExcelSelection | null,b:Binding | null):s is ExcelSelection {
  if (!s || !b?.valid || !b.bindingId || !b.workbookId || !b.targetHwnd) return false
  const match=(item:ExcelSelection)=>item.bindingId===b.bindingId && item.workbookId===b.workbookId &&
    item.targetHwnd===b.targetHwnd && item.workbook===b.name
  return match(s) && (!s.areas || s.areas.every(match))
}

// The recovery receipt is the only authority for a switch that preserves the
// conversation. A status event, even one from the foreground book, is not.
export function restoredCopy(previous:Binding,result:RewindResult) {
  const {status,report,restoredPath}=result
  const next=status?.binding
  if (!result.workbookRestored || !status || !report || !next?.valid ||
      next.kind!=='copy' || next.copyAccess!==false ||
      !next.bindingId || next.bindingId===previous.bindingId || next.bindingId!==report.bindingId ||
      !next.workbookId || next.workbookId===previous.workbookId ||
      !next.path || next.path.toLowerCase()===previous.path.toLowerCase() || next.path!==restoredPath || next.path!==report.path ||
      !next.name || next.name!==report.name || !next.targetHwnd || next.targetHwnd!==report.targetHwnd ||
      !Number.isSafeInteger(next.excelPid) || next.excelPid<=0 ||
      next.excelPid!==report.excelPid || next.workbookId!==report.workbookId) return null
  return {status,report}
}

// A watcher message can refresh or invalidate the current binding. Changing
// identity requires a successful explicit import, connection or rewind.
export function observeStatus(prev:Status,snapshot:Status,expectedId?:string):Status {
  const prior=prev.binding, b=snapshot.binding
  const current=prior?.bindingId
  const incoming=b?.bindingId
  if (current!==incoming && (!expectedId || incoming!==expectedId)) return prev
  if (prior && b && current===incoming) {
    if (!prior.valid && b.valid) return prev
    if (prior.path!==b.path || prior.name!==b.name || prior.targetHwnd!==b.targetHwnd ||
        prior.excelPid!==b.excelPid || prior.kind!==b.kind || prior.workbookId!==b.workbookId) return prev
  }
  return {...snapshot,selection:snapshot.watch && snapshot.excel && !snapshot.watchError &&
    belongsTo(snapshot.selection,b) ? snapshot.selection : null}
}
export function observeSelection(prev:Status,s:ExcelSelection|null):Status {
  if (!prev.watch || !prev.excel || !belongsTo(s,prev.binding)) return prev
  return {...prev,watchError:null,selection:s}
}
