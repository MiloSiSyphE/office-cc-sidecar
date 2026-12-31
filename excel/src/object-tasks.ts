import { tr, locale } from './i18n'
import { defaultPreferences, numberPattern, slate, type ExcelPreferences } from './preferences'
import { objectKinds, type ExcelObject, type ExcelSelection } from './selection'

export type Preset = [string, '只读' | '写入' | '运行', string]
const details = {
  table:'表头、数据范围、计算列和筛选条件',
  pivotTable:'数据源、行列字段、值字段、汇总方式和筛选条件',
  chart:'图表类型、系列公式和数据范围',
  chartSheet:'图表类型、系列公式和数据范围',
  pivotChart:'图表系列、关联透视表、字段和筛选条件',
  shape:'类型、文本、位置和尺寸',
  slicer:'字段、已选项及关联透视表',
}
const englishDetails:Record<ExcelObject['kind'],string>={
  table:'headers, data range, calculated columns and filters',
  pivotTable:'source, row, column and value fields, aggregation and filters',
  chart:'chart type, series formulas and data ranges',
  chartSheet:'chart type, series formulas and data ranges',
  pivotChart:'series, linked PivotTable, fields and filters',
  shape:'type, text, position and dimensions',
  slicer:'field, selected items and connected PivotTables',
}
function englishObjectTasks(o:ExcelObject):Preset[] {
  const label=objectKinds[o.kind]
  const read=(title:string,task:string):Preset=>[title,'只读','Inspect the referenced '+label+'. '+task+'. Leave the workbook unchanged.']
  const edit=(title:string,task:string):Preset=>[title,'写入','Verify the referenced sheet, object name and current state of the original '+label+'. '+task+'. Edit in place using my preferences, then verify the result. Ask me first if my request is unclear, data could be lost or confirmation is required. Never delete, rebuild or replace the object. Explain any unsupported operation.']
  const inspect=read('Inspect '+label,'Describe the '+englishDetails[o.kind])
  switch(o.kind) {
    case 'table':return [inspect,edit('Adjust filters','List the available fields and ask which filters to apply'),edit('Format table','Adjust the table style and total row while preserving the source data and calculated columns')]
    case 'pivotTable':return [inspect,edit('Change rows and columns','Ask for row fields, column fields and their order. Keep existing filters'),edit('Change summary','Confirm the value field, unit and aggregation method'),edit('Change PivotTable filters','Check available fields and items, then apply my chosen filters')]
    case 'shape':return [inspect,edit('Edit text','Ask for the new text. Preserve position and dimensions'),edit('Move or resize','Ask where to place it and how large it should be. Avoid covering other objects')]
    case 'slicer':return [inspect,edit('Choose items','List available items and affected PivotTables. Let me choose items'),edit('Clear this filter','Clear only this slicer and keep all other filters')]
    default:{
      const part=o.pointIndex || o.part==='point' ? 'data point' : o.seriesIndex || o.part==='series' ? 'series' : ''
      const tasks=[
        part?read('Trace selected '+part,'Use the series and point indices in the snapshot to trace the selected '+part+' to its category, value and source cells. Say if you cannot verify the source'):inspect,
        edit('Edit chart style','Ask for the title, legend or chart type. Keep series and data sources'),
        part?edit('Highlight selected '+part,'Use the series and point indices in the snapshot to verify the selected '+part+' and adjust its color or label. Keep all other styling'):edit('Edit series','List series and source ranges, then ask which series to change'),
      ]
      if(part) tasks.push(inspect)
      if(o.kind==='pivotChart') tasks.push(edit('Edit linked PivotTable','Verify the linked PivotTable and what it controls. Ask for fields and filters. Preserve the native link'))
      return tasks
    }
  }
}
export function objectTasks(o: ExcelObject):Preset[] {
  if(locale()==='en')return englishObjectTasks(o)
  const label = objectKinds[o.kind]
  const read = (title:string, task:string):Preset=>[title,'只读','请只读检查引用的'+label+'，'+task+'。不要修改工作簿。']
  const edit = (title:string, task:string):Preset=>[title,'写入','请按引用中的工作表和对象名核实原'+label+'的最新状态，'+task+'。按我的偏好原地修改并复核。需求不清、可能丢失数据或有明确确认要求时，先询问我。不要删除、重建或新增替代对象。不支持时请说明原因。']
  const inspect = read('检查'+label,'说明'+details[o.kind])
  switch(o.kind) {
    case 'table': return [inspect,edit('调整筛选','先列出可用字段，让我指定筛选条件'),edit('调整表格样式','调整表格样式与汇总行，保留原始数据及计算列')]
    case 'pivotTable': return [inspect,edit('调整行列字段','让我指定行列字段和顺序，保留现有筛选'),edit('更改汇总方式','确认值字段、单位及需要的汇总方式'),edit('修改透视筛选','核实可选字段和项，按我的要求筛选')]
    case 'shape': return [inspect,edit('修改文字','让我指定新文字，保留位置与大小'),edit('调整位置和大小','让我指定目标位置和尺寸，避免遮挡其他对象')]
    case 'slicer': return [inspect,edit('更改筛选项','列出可选项和受影响的透视表，让我选择筛选项'),edit('清空筛选','仅清空这个切片器的筛选，保留其他筛选条件')]
    default: {
      const part = o.pointIndex || o.part==='point' ? '数据点' : o.seriesIndex || o.part==='series' ? '系列' : ''
      const tasks = [
        part ? read('追溯选中'+part,'根据快照中的系列与点索引，追溯所选'+part+'的分类、数值及来源单元格，若无法确认请明确说明') : inspect,
        edit('调整图表样式','让我指定标题、图例或图表类型，保留系列和数据来源'),
        part ? edit('突出选中'+part,'根据快照中的系列与点索引，核对所选'+part+'并调整其颜色或标签，保留其余样式') :
          edit('调整数据系列','列出系列及源区域，让我指定要更改的系列'),
      ]
      if (part) tasks.push(inspect)
      if (o.kind==='pivotChart') tasks.push(edit('修改关联透视表','核实关联透视表和联动范围，让我指定字段和筛选条件，保留原生透视关联'))
      return tasks
    }
  }
}

export function excelTasks():Preset[] {
  return [
    [tr('查看工作簿对象','Workbook objects'),'只读',tr('请只读列出当前工作簿各表中的结构化表、图表、透视表、形状、切片器与名称，标明范围和关联关系。不要修改工作簿。',
      'List tables, charts, PivotTables, shapes, slicers and names by sheet, including ranges and links. Keep this workbook unchanged.')],
    [tr('查找内容或公式','Find values or formulas'),'只读',tr('请先问我要查找什么、查找范围和匹配方式，再列出匹配单元格、值与公式。只读，不修改。',
      'Ask what to find, where to look and how to match. List matching cells, values and formulas without editing.')],
    [tr('排序与筛选','Sort and filter'),'写入',tr('请检查明细区域、表头和已有筛选，让我指定排序字段、方向和筛选条件。确认范围与规则、备份后再操作，保持整行对应。',
      'Check the detail range, headers and filters. Ask me for the sort fields, direction and filters. Confirm the range and rules and back up the data before editing. Keep each row intact.')],
    [tr('数据验证与条件格式','Validation and conditional formatting'),'写入',tr('请先检查当前区域已有的验证和条件格式，让我指定规则。按已指定的规则设置，保留已有规则，遇到冲突先问我。',
      'Inspect validation and conditional formatting in this range. Ask which rules to apply. Keep existing rules and ask before resolving conflicts.')],
    [tr('调整视图与布局','Sheet view and layout'),'写入',tr('请检查当前工作表的冻结窗格、行高、列宽和隐藏行列。按我指定的范围和偏好调整，可能隐藏内容或影响其他区域时先问我。',
      'Check frozen panes, row heights, column widths and hidden rows or columns. Adjust the specified range using my preferences. Ask first if anything could be hidden or other areas affected.')],
    [tr('新建切片器','Add a slicer'),'写入',tr('请列出可用的透视表和字段，让我指定目标、字段及位置，在空白区域添加原生切片器并检查联动。',
      'List available PivotTables and fields. Ask for the target, field and position. Add a native slicer in a blank area and verify linked filters.')],
    [tr('管理名称','Manage names'),'写入',tr('请列出工作簿中已定义的名称和引用范围。先询问我要调整的名称与引用，检查影响，等我确认后再修改。',
      'List defined names and their ranges. Ask which name and reference to change. Check the impact and wait for my confirmation before editing.')],
    [tr('导出工作表 PDF','Export sheet to PDF'),'写入',tr('请先确认目标工作表、打印范围和 PDF 保存路径。我确认后再导出，不覆盖已有文件。',
      'Confirm the sheet, print area and PDF destination. Export only after I confirm. Never overwrite a file.')],
    [tr('另存工作簿副本','Save a workbook copy'),'写入',tr('请先核实当前工作簿格式，确认副本路径及文件名后另存副本，不覆盖已有文件，不切换当前工作簿。',
      'Check the workbook format and confirm the copy name and path before saving. Never overwrite a file or switch the active workbook.')],
  ]
}

function englishFormatTasks(s:ExcelSelection,p:ExcelPreferences):Preset[] {
  const o=s.object
  const palette=p.style==='slate'?slate:p
  const numbers=numberPattern(p.amountDecimals,p.percentDecimals)
  const dates=p.dateFormat==='preserve'?'Keep existing date formats.':'Use '+p.dateFormat+' for dates.'
  const fit=p.autofit?'AutoFit affects entire rows and columns. Check other content and chart placement first. Ask before affecting anything outside the selection.':'Do not change row heights or column widths.'
  const edit=(label:string,...instructions:string[]):Preset=>[label,'写入',[
    'Confirm the referenced workbook and target. Edit in place using my preferences. Use batch_format for multiple ranges on the same sheet.',
    ...instructions,
    'Keep all data, formulas and existing conditional formatting. Read the result back to verify it. Ask if the range or units are unclear. Explain unsupported settings.',
  ].join(' ')]
  if(o && ['chart','chartSheet','pivotChart'].includes(o.kind))return [
    ['Check chart formatting','只读','Inspect the legend, series colors and number formats on axes and labels. Flag inconsistencies in metric units. Leave the workbook unchanged.'],
    edit('Format chart','Style only the referenced chart. Put the legend at the bottom. Match axis and existing label formats to the metric units.',numbers,dates,
      p.style==='preserve'?'Keep all current series colors.':
        'Check each series first. For line and column charts, use '+palette.primaryColor+' for the primary metric, '+palette.refundColor+' for refunds and '+palette.netColor+' for net sales. Keep the remaining colors.',
      'Keep the chart source, type, axis groups and position. Do not recreate the chart.'),
  ]
  if(!s.address || o && o.kind!=='table' && o.kind!=='pivotTable')return []
  const colors=p.style==='preserve'?'Keep the current colors.':
    'Confirm headers before applying fill '+palette.headerColor+' and text '+palette.headerTextColor+'. '+
    (p.style==='slate'?'Use a #D5DDEA bottom border for headers and a #EEF3FF fill for totals.':'Keep existing borders and total row colors.')
  const fonts=p.style==='preserve'?'Keep font, size and weight. Center headers, left-align text and right-align numbers.':
    p.style==='slate'?'Keep fonts. Center bold 11 pt headers horizontally and vertically. Use 10 pt body text. Left-align text and right-align numbers.':
    'Center headers horizontally and vertically. Use '+(p.headerFont||'the existing header font')+' at '+p.headerSize+' pt, '+(p.headerBold?'bold':'regular')+
    '. Use '+(p.bodyFont||'the existing body font')+' at '+p.bodySize+' pt. Left-align text and right-align numbers.'
  return [
    ['Compare formatting','只读','Compare fonts, alignment, number and date formats in headers, details and totals within the referenced range. List checked cells, discrepancies and recommendations. Leave the workbook unchanged.'],
    edit('Format table','Only format the referenced range.',colors,fonts,'Keep number formats and alert highlights.',fit),
    edit('Format numbers and dates','Only change display formats in the referenced range.',numbers,dates,'Skip IDs, text, dates containing times and columns with unclear definitions. Keep data types and values.'),
    edit('Add conditional highlights','Check current conditional formatting and units. Ask for thresholds and comparison directions. Apply '+(p.style==='slate'?'light orange #FFE5CC':'a confirmed color matching the current palette')+' to confirmed numeric ranges only. Exclude titles and totals. Skip duplicate rules and stop on conflicts.'),
    edit('Align and space cells','Center and wrap headers. Center body cells vertically, left-align text and right-align numbers. Do not merge cells.',fit),
  ]
}

// A formatting draft always targets the selection that was previewed when
// the panel opened. Do not infer a whole table from a single selected cell.
export function formatTasks(s:ExcelSelection | null,p:ExcelPreferences=defaultPreferences):Preset[] {
  if (!s) return []
  if(locale()==='en')return englishFormatTasks(s,p)
  const object = s.object
  const palette = p.style==='slate' ? slate : p
  const numbers = numberPattern(p.amountDecimals,p.percentDecimals)
  const dates = p.dateFormat==='preserve' ? '保留现有日期格式。' : '日期用 '+p.dateFormat+'。'
  const chartColors = p.style==='preserve' ? '保留所有系列的现有配色。' :
    '折线或柱形图的主指标用 '+palette.primaryColor+'，退款用 '+palette.refundColor+'，净成交额用 '+palette.netColor+'，先核实系列含义，保留其他系列配色。'
  const tableColors = p.style==='preserve' ? '保留现有配色。' :
    '确认表头后用 '+palette.headerColor+' 底色、'+palette.headerTextColor+' 字色。'+
    (p.style==='slate'?'表头用 #D5DDEA 底边框。合计行用 #EEF3FF 浅蓝底色。':'保留原有边框和合计行配色。')
  const fonts = p.style==='preserve' ? '沿用已有字体、字号与字重，表头居中，文本左对齐，数字右对齐。' :
    p.style==='slate' ? '沿用字体。表头 11 磅，加粗，水平垂直居中。正文 10 磅，文本左对齐，数字右对齐。' :
    '表头'+(p.headerFont?'字体用「'+p.headerFont+'」，':'保留字体，')+p.headerSize+' 磅，'+
    (p.headerBold?'加粗':'不加粗')+'，水平垂直居中。正文'+(p.bodyFont?'字体用「'+p.bodyFont+'」，':'保留字体，')+p.bodySize+' 磅，文本左对齐，数字右对齐。'
  const autofit = p.autofit ? '自动调整列宽和行高会影响整行整列，请先检查其他内容和图表位置，可能影响选区外的内容时先征得我同意。' : '不改行高或列宽。'
  const highlight = p.style==='slate' ? '#FFE5CC 浅橙色' : '与现有配色协调且已确认的'
  const edit = (label:string, task:string):Preset=>[label,'写入',
    '先核对引用的工作簿和目标，按我的偏好原地修改。对同表的多处格式使用 batch_format 合并处理。'+task+
    '保留数据、公式及已有条件格式，完成后回读核对。范围或单位不明确时先问我，遇到不支持的设置请说明。']
  if (object && ['chart','chartSheet','pivotChart'].includes(object.kind)) return [
    ['检查图表格式','只读','请只读检查引用的图表，列出图例、系列配色、坐标轴和标签的显示格式，指出与指标单位不一致之处，不修改工作簿。'],
    edit('统一图表样式','只美化引用的这张图。图例放底部，按指标单位统一坐标轴和已有数据标签的数字格式。'+numbers+dates+chartColors+'保留数据源、图表类型、轴分组和位置，不重建图表。'),
  ]
  if (object && object.kind!=='table' && object.kind!=='pivotTable') return []
  if (!s.address) return []
  return [
    ['检查格式差异','只读','只读检查引用的区域，比较表头、明细和合计的字体、对齐、数字及日期格式。列出检查过的单元格、发现的差异及建议，不修改工作簿。'],
    edit('统一表格样式','只处理引用的区域。'+tableColors+fonts+'保留原数字格式及告警高亮。'+autofit),
    edit('统一数字与日期','只在引用的区域设置显示格式。'+numbers+dates+'跳过 ID、文本、带时间的日期和口径不明的列，不转换类型或更改数值。'),
    edit('条件格式高亮','先检查引用区域已有的条件格式和数值单位，让我指定阈值与比较方向。只给确认的数字区域增加'+highlight+'条件高亮，排除标题和合计。相同规则不重复添加，冲突时先停止。'),
    edit('整理对齐与间距','引用区域内表头居中并自动换行，正文垂直居中，文本靠左、数字靠右。不要合并单元格。'+autofit),
  ]
}
