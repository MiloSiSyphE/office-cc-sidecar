import { tr } from './i18n'
import { columnLabel, previewOrigin, type ExcelObject, type ExcelSelection } from './selection'
import { keyOf, type RefStatus } from './references'

// Keep the host-authenticated pin intact. A refreshed preview is display data,
// never a replacement address, object identifier, or proof of authority.
export interface LivePreview {
  selection:ExcelSelection
  checkedAt:number
  changes:string[]
}
export type CheckedReference=RefStatus & {selection?:ExcelSelection}

const show=(v:unknown)=>{
  if (v==null || v==='') return tr('（空）','(blank)')
  const text=typeof v==='string' ? v : JSON.stringify(v)
  return text.length>80 ? text.slice(0,79)+'…' : text
}
const properties: [keyof ExcelObject,string,string][]=[
  ['title','标题','Title'],['chartType','图表类型','Chart type'],['seriesCount','系列数','Series count'],['series','系列','Series'],
  ['range','范围','Range'],['source','数据源','Data source'],['rowFields','行字段','Row fields'],['columnFields','列字段','Column fields'],
  ['dataFields','值字段','Value fields'],['pageFields','筛选字段','Filter fields'],['selectedItems','选中项','Selected items'],
]
export function previewChanges(original:ExcelSelection,current:ExcelSelection) {
  if (keyOf(original)!==keyOf(current) || !Array.isArray(current.preview))
    throw new Error(tr('预览与固定引用不匹配，请重新核对。','The preview does not match the pinned reference. Check it again.'))
  const changes:string[]=[]
  const origin=previewOrigin(original.address)
  const before=original.preview, after=current.preview
  for(let j=0;j<Math.max(before.length,after.length);j++) {
    const left=before[j]||[], right=after[j]||[]
    for(let i=0;i<Math.max(left.length,right.length);i++) {
      if (left[i]===right[i]) continue
      const cell=origin ? columnLabel(origin.col+i)+(origin.row+j) : tr('预览','Preview')
      changes.push(cell+'　'+show(left[i])+' → '+show(right[i]))
    }
  }
  for(const [key,zh,en] of properties) {
    const a=original.object?.[key], b=current.object?.[key]
    if (JSON.stringify(a)!==JSON.stringify(b)) changes.push(tr(zh,en)+'　'+show(a)+' → '+show(b))
  }
  return changes
}
export function displayTime(at:number) {
  return new Date(at).toLocaleTimeString(tr('zh-CN','en-GB'),{hour12:false,hour:'2-digit',minute:'2-digit',second:'2-digit'})
}
