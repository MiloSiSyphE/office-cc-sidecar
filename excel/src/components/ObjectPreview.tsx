import { tr } from '../i18n'
import { ChartColumn, ChartColumnStacked, Filter, Shapes, Table2, TableProperties } from 'lucide-react'
import { chartPart, objectKinds, type ExcelObject, type ExcelSelection } from '../selection'

export const objectIcon = {
  chart:ChartColumn, chartSheet:ChartColumn, pivotChart:ChartColumnStacked,
  pivotTable:TableProperties, table:Table2, shape:Shapes, slicer:Filter,
}

function chartTypes():Record<number,string> {return {
  4:tr('折线图','Line'),5:tr('饼图','Pie'),51:tr('簇状柱形图','Clustered column'),52:tr('堆积柱形图','Stacked column'),53:tr('百分比堆积柱形图','100% stacked column'),
  57:tr('簇状条形图','Clustered bar'),58:tr('堆积条形图','Stacked bar'),65:tr('带标记折线图','Line with markers'),1:tr('面积图','Area'),[-4169]:tr('散点图','Scatter'),
}}

export function ObjectPreview({object:o,selection,id='selection-preview'}:{object:ExcelObject;selection:ExcelSelection;id?:string}) {
  const info:[string,string][] = []
  function add(label:string, value?:unknown) {
    const text = Array.isArray(value) ? value.join(tr('、',', ')) : value
    if (typeof text==='string' && text.trim()) info.push([label,text])
  }
  const series = Array.isArray(o.series) ? o.series : []
  const count = o.seriesCount || series.length
  const current = series.find((s,i)=>(s.index || i+1)===o.seriesIndex)
  const chart = o.chartType && (chartTypes()[o.chartType] || tr('图表类型 ','Chart type ')+o.chartType)
  add(tr('名称','Name'),o.title && o.title!==o.name ? o.name+' · '+o.title : o.name)
  add(tr('图表','Chart'),[chart, count && count+tr(' 个系列',' series'), count > series.length && tr('仅预览部分','Partial preview')].filter(Boolean).join(' · '))
  add(tr('选中','Selected'),[selection.address,chartPart(o) || o.part, current?.name].filter(Boolean).join(' · '))
  if (selection.address) {
    add(tr('单元格','Cell'),selection.preview?.[0]?.join(' · '))
    add(tr('行项目','Row items'),o.rowItems)
    add(tr('列项目','Column items'),o.columnItems)
  }
  add(tr('透视表','PivotTable'),[o.pivotSheet,o.pivotName].filter(Boolean).join('!'))
  add(tr('行字段','Row fields'),o.rowFields)
  add(tr('列字段','Column fields'),o.columnFields)
  add(o.kind==='table'?tr('表头','Headers'):tr('值字段','Values'),o.dataFields)
  add(tr('筛选','Filters'),o.pageFields)
  add(tr('已选项','Selected items'),o.selectedItems)
  add(tr('区域','Range'),o.range)
  add(tr('来源','Source'),o.source)
  add(tr('文字','Text'),o.text)
  add(tr('类型','Type'),o.shapeType ? tr('形状类型 ','Shape type ')+o.shapeType : undefined)
  return (
    <dl className="preview object-preview" id={id} aria-label={objectKinds[o.kind]+tr('预览',' preview')}>
      {info.map(([label,value])=><div key={label}><dt>{label}</dt><dd title={value}>{value}</dd></div>)}
      {series.map((s,i)=><div key={i} data-selected={(s.index || i+1)===o.seriesIndex}>
        <dt>{tr('系列','Series')} {s.index || i+1}</dt>
        <dd title={s.formula || s.name}>{s.name}{s.points != null && ' · '+s.points+tr(' 个点',s.points===1?' point':' points')}</dd>
      </div>)}
    </dl>
  )
}
