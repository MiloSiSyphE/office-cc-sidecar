import { tr, systemText } from './i18n'
import { roleNames, type TaskMode } from './references'

type Json=Record<string,unknown>
const text=(v:unknown)=>typeof v==='string' ? v : ''
const asObject=(v:unknown):Json=>v && typeof v==='object' ? v as Json : {}
const strings=(v:unknown)=>Array.isArray(v) ? v.map(text).filter(Boolean) : []

export type Plan={
  mode:Exclude<TaskMode,'auto'>
  reason:string
  dependencies:string[]
  roles:string[]
}
type Step={target:string;action:string;status:'succeeded'|'failed'|'unexecuted';detail:string}
export type BatchResult={steps:Step[];token:string;audit:string;ok:boolean}
export type ProgressKind='build_live_dashboard'|'polish_dashboard'|'plan_task'|'advanced_batch'|'vba_list_modules'|'verify_report'
export function progressKind(tool:string):ProgressKind|undefined {
  switch(tool) {
    case 'mcp__excel-live__build_live_dashboard':return 'build_live_dashboard'
    case 'mcp__excel-live__polish_dashboard':return 'polish_dashboard'
    case 'mcp__excel-live__plan_task':return 'plan_task'
    case 'mcp__excel-live__advanced_batch':return 'advanced_batch'
    case 'mcp__excel-live__verify_report':return 'verify_report'
    case 'mcp__excel-live__vba_list_modules':return 'vba_list_modules'
    default:return undefined
  }
}

// Only consume typed MCP results paired with the corresponding excel-live
// call. Never render arbitrary tool results or infer a mode from a question.
function payload(content:unknown):Json {
  const values=Array.isArray(content)?content:[content]
  for (const v of values) {
    const raw=text(v)||text(asObject(v).text)
    if (!raw || raw.length>256_000) continue
    try { return asObject(JSON.parse(raw)) } catch { continue }
  }
  return {}
}
export const verificationHeaderError = /(?:Expected one matching value-column header for (.+?), found (\d+)\.|在数据区域的表头中找到了 (\d+) 个「(.+?)」，需要恰好一个。)/

export function readVerification(content:unknown) {
  const data=payload(content)
  if (typeof data.ok!=='boolean') return
  const errors=strings(data.errors)
  return {ok:data.ok,chartVerified:data.chartVerified===true,error:errors[0]?.slice(0,300),
    headerOnly:errors.length>0 && errors.every(error=>verificationHeaderError.test(error))}
}
export function readPlan(content:unknown):Plan|undefined {
  const result=payload(content)
  const {mode,reason,dependencies,roles}=result.status==='needs_scope' ? asObject(result.plan) : result
  if ((mode!=='standard' && mode!=='advanced') || !text(reason).trim()) return
  const keys=strings(roles).slice(0,32)
  return {mode,reason:text(reason).slice(0,500),dependencies:strings(dependencies).slice(0,64),
    get roles(){return keys.map(v=>Object.hasOwn(roleNames,v)?roleNames[v as keyof typeof roleNames]:tr('未指定','Unassigned'))}}
}

type Pair=[string,string]
const actions:Record<string,Pair>={
  list:['下拉选项','Dropdown list'],ratio:['比例验证','Ratio validation'],row_height:['行高','Row height'],
  column_width:['列宽','Column width'],one_page:['单页打印','Fit to one page'],series_axis:['图表系列轴组','Series axis'],
  number_format:['数字格式','Number format'],fill:['填充颜色','Fill color'],
}
function actionLabel(value:unknown) {
  const op=text(value)
  return Object.hasOwn(actions,op) ? tr(...actions[op]!) : tr('未识别的操作','Unknown operation')
}
export function readBatch(content:unknown):BatchResult|undefined {
  const {steps,ok,retry_token,audit_path}=payload(content)
  if (typeof ok!=='boolean' || !Array.isArray(steps) || !steps.length || steps.length>256) return
  const list:Step[]=[]
  for (const value of steps) {
    const {target,status,detail,action}=asObject(value)
    if (!text(target) || (status!=='succeeded' && status!=='failed' && status!=='unexecuted')) return
    const key=text(action)
    list.push({target:text(target),get action(){return actionLabel(key)},status,detail:text(detail).slice(0,700)})
  }
  const token=!ok && /^[\da-f]{32}$/i.test(text(retry_token)) ? text(retry_token) : ''
  return {steps:list,token,audit:text(audit_path),ok}
}

function value(v:unknown) {
  return typeof v==='string' || typeof v==='number' ? String(v) : ''
}
export function batchPreview(input:Json) {
  if (!Array.isArray(input.steps)) return []
  return input.steps.map(item=>{
    const s=asObject(item)
    const place=text(s.range) || text(s.chart) || tr('待核实','To verify')
    const label=actionLabel(s.action)
    let effect=''
    switch(s.action) {
      case 'ratio':
      case 'list': {
        const choices=s.action==='ratio' ? tr('允许 0 至 1','Allow 0 to 1') : strings(s.items).join(tr('、',', '))
        const change=s.expected!==undefined ? tr('当前值须为「'+value(s.expected)+'」 → 写入「'+value(s.value)+'」',
          'Only if the current value is “'+value(s.expected)+'” → write “'+value(s.value)+'”') :
          s.value!==undefined ? tr('仅空白时填入「'+value(s.value)+'」','Fill blank cells only with “'+value(s.value)+'”') : tr('保留已有合法值','Keep valid values')
        effect=choices+tr('。','. ')+change
        break
      }
      case 'series_axis': {
        const axis=s.axis==='primary'?tr('主轴','primary axis'):s.axis==='secondary'?tr('次轴','secondary axis'):tr('未知轴组','unknown axis')
        effect=tr('系列「'+text(s.series)+'」设为'+axis,'Assign “'+text(s.series)+'” to the '+axis)
        break
      }
      case 'one_page':effect=tr('设置打印区域并缩放至一页','Set the print area and fit it to one page');break
      case 'row_height':effect=tr('整行设为 '+value(s.value)+' 磅','Set row height to '+value(s.value)+' pt');break
      case 'column_width':effect=tr('整列设为 '+value(s.value),'Set column width to '+value(s.value));break
      case 'fill':
      case 'number_format':effect=value(s.value);break
      default:effect=tr('请核对原始参数','Review the original arguments')
    }
    return {place,label,effect,validation:s.action==='list'||s.action==='ratio'}
  })
}
export function dashboardImpact(input:Json,build:boolean) {
  const refs=strings(input.style_refs)
  const sep=tr('、',', ')
  const samples=refs.map(n=>'#'+n).join(sep)
  const styles=refs.length?tr(' 仅读取样式参考 '+samples+'。',' Style references '+samples+' are read-only.'):''
  // The actual default worksheet name belongs to the Excel data contract.
  const calc=text(input.calc_sheet)||'联动计算'
  if(build) return tr('读取「'+text(input.source_sheet)+'」A:L，新建「'+text(input.sheet)+'」A1:P35 和「'+calc+'」A1:I28。两张表必须均不存在。创建 DashPayRefund、DashTrend 与以下六个控件，统一样式并设置单页打印。',
    'Read “'+text(input.source_sheet)+'” A:L. Create “'+text(input.sheet)+'” A1:P35 and “'+calc+'” A1:I28. Both sheets must be new. Add DashPayRefund, DashTrend and the six controls below. Apply consistent formatting and set up one-page printing.')+styles
  const zones=[['title',tr('标题','Title')],['metrics',tr('指标','Metrics')],['details',tr('明细','Details')],['alerts',tr('预警','Alerts')],['amounts',tr('金额','Amounts')]]
    .flatMap(([key,label])=>text(input[key!]) ? [label+' '+text(input[key!])] : [])
  return (zones.length?zones.join(sep)+tr('。','. '):'')+tr('调整样式和单页打印，金额按整数显示，保留计算精度。检查布局、图表和引用。','Update styles and fit printing to one page. Display whole amounts without rounding underlying values. Verify layout, charts and references.')+styles
}

// Dashboard data is shown only when it arrived as the paired result of an
// excel-live tool. Do not expose the rest of the MCP response (e.g. cells).
export type DashboardResult={
  ok:boolean
  sheet:string
  workbook:string
  checks:string[]
  warnings:string[]
}
export function readDashboard(content:unknown,build:boolean):DashboardResult|undefined {
  const data=payload(content)
  if(typeof data.ok!=='boolean' || !text(data.sheet)) return
  // Keep app-authored messages separate from worksheet content. The getters
  // allow a locale switch after a turn has ended without storing raw cells.
  const notes=strings(data.warnings).map(v=>v.slice(0,500))
  const warnings:Pair[]=[], checks:Pair[]=[]
  const seen=(word:string)=>notes.some(w=>w.includes(word))||warnings.some(([zh])=>zh.includes(word))
  const print=asObject(data.printSetup)
  if (print.verified===true && (print.orientation===2 || print.orientation===1) && print.zoom===false && print.fitToPagesWide===1 && print.fitToPagesTall===1)
    checks.push(['打印 · '+(print.orientation===2?'横向':'纵向')+'，宽 1 页 × 高 1 页'+(print.centerHorizontally===true?'，水平居中':''),
      'Print · '+(print.orientation===2?'Landscape':'Portrait')+', 1 page wide × 1 page tall'+(print.centerHorizontally===true?', centered horizontally':'')])
  else if (print.verified===false || data.status==='complete') warnings.push(['单页打印设置未通过核对。','Check the one-page print settings.'])
  const contrast=asObject(data.contrast)
  if(contrast.verified===true && Array.isArray(contrast.samples)) checks.push(['配色 · '+contrast.samples.length+' 组对比度已核对','Color contrast · '+contrast.samples.length+' pairs verified'])
  if(contrast.verified===false && !seen('对比度')) warnings.push(['部分配色对比度未通过核对。','Some colors failed contrast checks.'])
  const view=asObject(data.view)
  if(typeof view.zoom==='number') checks.push(['工作表缩放 · '+view.zoom+'%'+(view.fitsWidth===true?'，横向可见':''),'Sheet zoom · '+view.zoom+'%'+(view.fitsWidth===true?', full width visible':'')])
  if(view.fitsWidth===false && !seen('宽度')) warnings.push(['当前窗口宽度有限，部分控件可能需要水平滚动。','Scroll horizontally to reach controls outside the current window.'])
  if (build) {
    const controls=Array.isArray(data.controls) ? data.controls.length : 0
    const charts=Array.isArray(data.charts) ? data.charts.length : 0
    if (controls===6 && charts===2) checks.unshift(['控件 6 个 · 原生图表 2 张','6 controls · 2 native charts'])
    else warnings.push(['未确认全部六个控件和两张图表。','Could not verify all six controls and both charts.'])
    if(data.sourceUnchanged!==true) warnings.push(['源数据尚未通过核对。','Source data still needs verification.'])
    const amounts=asObject(data.amountFormats)
    if (amounts.A6==='#,##0' && amounts.E6==='#,##0') checks.push(['概览金额按整数显示，保留计算精度','Overview amounts display as integers with full precision retained.'])
    else warnings.push(['请检查 A6、E6 的金额显示和页脚说明。','Check the amounts in A6 and E6 and the footer note.'])
    const formulas=asObject(data.checkedFormulas)
    if (formulas.board===72 && formulas.helper===131 && data.valuesAndFormulasPreserved===true)
      checks.push(['看板和计算表共 203 个公式，美化前后一致','All 203 formulas on the dashboard and calculation sheets match after formatting.'])
    else warnings.push(['公式数量或美化前后的数值仍需核对。','Verify the formula count and compare values before and after formatting.'])
    if(contrast.verified!==true || !Array.isArray(contrast.samples) || !contrast.samples.length) {
      if(!seen('对比度')) warnings.push(['尚未完成配色对比度核验。','Color contrast checks are incomplete.'])
    }
    const balances=asObject(data.balances)
    if(['N26','N27','N28','N29'].every(k=>balances[k]===0)) checks.push(['四项核对差额均为 0','All four differences are zero.'])
    else if (!seen('差额')) warnings.push(['请核对 N26:N29 的差额。','Check the differences in N26:N29.'])
  }
  if(data.valuesAndFormulasPreserved===false) warnings.push(['请检查美化前后的值和公式。','Compare values and formulas before and after formatting.'])
  if (data.status!=='complete' && !notes.length && !warnings.length) warnings.push(['未收到完整验收结果。','Verification results are incomplete.'])
  return {sheet:text(data.sheet),workbook:text(data.workbook),ok:data.ok,
    get checks(){return checks.map(pair=>tr(...pair))},
    get warnings(){return [...new Set([...notes.map(systemText),...warnings.map(pair=>tr(...pair))])]}}
}
