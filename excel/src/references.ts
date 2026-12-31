import { tr } from './i18n'
import { citation, reference, type ExcelSelection } from './selection'

export const roleNames = {
  get auto() {return tr('自动判断','Auto')},
  get source() {return tr('数据源','Data source')},
  get style() {return tr('样式参考','Style guide')},
  get target() {return tr('修改目标','Edit target')},
} as const
export type Role = keyof typeof roleNames
export type TaskMode = 'auto'|'standard'|'advanced'
export type Pinned = {selection:ExcelSelection,alias:string,role:Role}
export type RefStatus = {state:'valid'|'invalid'|'busy',reason:string}
export const valid:RefStatus = {state:'valid',reason:''}
export const busy:RefStatus = {state:'busy',get reason(){return tr('暂时无法核实引用，退出 Excel 编辑后自动复查。草稿已保留。','Finish editing in Excel to recheck references. Your draft is saved.')}}
export const changed:RefStatus = {state:'invalid',get reason(){return tr('此引用不属于当前固定工作簿，请移除后重新添加。','This reference is outside the pinned workbook. Remove it and add it again.')}}

export function sameBook(a:ExcelSelection,b:ExcelSelection) {
  return a.bindingId===b.bindingId && a.targetHwnd===b.targetHwnd && a.workbook===b.workbook && a.workbookId===b.workbookId
}

// Preserve the original watcher snapshot, including all opaque identifiers.
// Sheet display names alone are insufficient when another Excel instance is open.
export function keyOf(s:ExcelSelection) {
  const o = s.object
  return JSON.stringify([s.bindingId,s.targetHwnd,s.workbook,s.workbookId,s.sheetId,s.sheet,
    ...(o ? [o.kind,o.id,o.name,o.seriesIndex,o.pointIndex,
      o.kind==='table' || o.kind==='pivotTable' ? s.address : undefined] : [s.address.toUpperCase()])])
}
export function areas(s:ExcelSelection) {
  const list=s.areas?.length ? s.areas : [s]
  if (list.some(item=>!sameBook(item,s) || !reference(item) || (!item.object && /[,;]/.test(item.address)))) {
    throw Error(tr('无法独立识别每个区域，请分别选中后再添加。','Select and add each range separately.'))
  }
  return list
}
export function appendReferences(prev:Pinned[],selection:ExcelSelection) {
  if (prev.some(row=>!sameBook(row.selection,selection))) throw Error(tr('只能引用当前固定工作簿中的内容。','All references must belong to the pinned workbook.'))
  const rows=prev.slice()
  let added=0,focus=''
  for (const item of areas(selection)) {
    focus=keyOf(item)
    if (!rows.some(row=>keyOf(row.selection)===focus)) {
      rows.push({selection:item,role:'auto',alias:''})
      added++
    }
  }
  if (rows.length>32) throw Error(tr('最多同时引用 32 处，请减少区域数量。','You can pin up to 32 references. Remove some ranges first.'))
  return {rows,added,focus}
}

export function replaceReference(prev:Pinned[],index:number,selection:ExcelSelection) {
  const [item,...others]=areas(selection)
  if (!item || others.length) throw Error(tr('重新绑定时请只选一个区域或对象。','Choose a single range or object to replace this reference.'))
  const rest=prev.filter((_,i)=>i!==index)
  if (!prev[index] || prev.some(row=>!sameBook(row.selection,item))) throw Error(tr('仅可在同一固定工作簿中重新绑定。','Choose a replacement in the same pinned workbook.'))
  if (rest.some(row=>keyOf(row.selection)===keyOf(item))) throw Error(tr('该位置已在引用列表中。','That location is already pinned.'))
  return prev.map((row,i)=>i===index ? {...row,selection:item} : row)
}

export function referenceTitle(row:Pinned) {
  const full=citation(row.selection) || ''
  return row.alias ? '@'+row.alias+' · '+full : full
}
export function citationList(rows:Pinned[]) {
  return rows.map(item=>referenceTitle(item)+(item.role==='auto'?'':' · '+roleNames[item.role])).join('\n')
}
export function aliasError(rows:Pinned[],index:number,alias:string) {
  if (!alias) return ''
  if (alias.length>40 || /[\p{Cc}\p{Cf}\s@!<>{}\[\]]/u.test(alias)) return tr('使用不超过 40 个字符的简短名称，避免空格和特殊符号。','Use up to 40 characters without spaces or special symbols.')
  if (rows.some((r,i)=>i!==index && r.alias.toLowerCase()===alias.toLowerCase())) return tr('这个别名已被另一处引用使用。','Another reference already uses this alias.')
  return ''
}
export function moveReference(rows:Pinned[],index:number,by:number) {
  const next=rows.slice(), to=index+by
  if (next[index] && next[to]) next.splice(to,0,...next.splice(index,1))
  return next
}
export function mentionText(row:Pinned) {
  return row.alias ? '@'+row.alias : reference(row.selection) || ''
}
// Match only the unfinished token at the insertion point. No intent or mode
// inference is done in the composer, even for single-chart instructions.
export function matchMention(rows:Pinned[],text:string,caret:number) {
  const token=text.slice(0,caret).match(/@([^@\s，。、；！？,;]{0,80})$/u)
  if (!token) return null
  const query=token[1]!.toLowerCase()
  const list=rows.filter(row=>referenceTitle(row).toLowerCase().includes(query))
  return list.length ? {list,start:caret-token[0].length,end:caret} : null
}
