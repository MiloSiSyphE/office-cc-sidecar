import { tr, systemText } from '../i18n'
import { useState } from 'react'
import { invoke } from '@tauri-apps/api/core'
import { validColor, type ExcelPreferences } from '../preferences'

const fields = [
  ['headerColor','表头底色','Header fill'],['headerTextColor','表头字色','Header text'],['headerFont','表头字体','Header font'],
  ['headerSize','表头字号','Header size'],['headerBold','表头加粗','Bold headers'],['bodyFont','正文字体','Body font'],['bodySize','正文字号','Body size'],
  ['primaryColor','主指标','Main metric'],['refundColor','退款','Refunds'],['netColor','净成交额','Net sales'],
  ['amountDecimals','金额精度','Amounts'],['percentDecimals','百分比精度','Percentages'],['dateFormat','日期格式','Date format'],
] as const
type Field = typeof fields[number][0]
interface Sample {
  ok:true
  kind:'range'|'chart'
  rows:number
  cols:number
  sampled:number
  suggested:Partial<ExcelPreferences>
  warnings:string[]
}

function display(key:Field,value:string|number|boolean) {
  if (typeof value==='boolean') return value ? tr('是','Yes') : tr('否','No')
  if (key.endsWith('Decimals')) return value+tr(' 位小数',value===1?' decimal place':' decimal places')
  if (key.endsWith('Size')) return value+tr(' 磅',' pt')
  return value==='preserve' || value==='' ? tr('沿用现有','Keep current') : value
}

export function StyleSampler({bindingId,apply,running,loading,setLoading,close}:{
  bindingId?:string
  close:()=>void
  apply:(style:Partial<ExcelPreferences>)=>void
  running:boolean
  loading:boolean
  setLoading:(value:boolean)=>void
}) {
  const [sample,setSample] = useState<Sample|null>(null)
  const [chosen,setChosen] = useState<Field[]>([])
  const [error,setError] = useState('')
  async function extract() {
    if (running || loading || !bindingId) return
    setLoading(true)
    setSample(null)
    setError('')
    try {
      const result = await invoke<Sample>('sample_excel_style',{bindingId})
      setSample(result)
      setChosen(fields.filter(([key])=>result.suggested[key]!=null).map(([key])=>key))
    } catch (e) {
      setError(String(e))
    } finally {
      setLoading(false)
    }
  }
  function useChosen() {
    if(!sample || !chosen.length) return
    const selected = Object.fromEntries(chosen.map(key=>[key,sample.suggested[key]]))
    apply(selected)
  }
  return <>
  <div role="group" aria-label={tr('提取样式偏好','Style sampling')} className="pref-page pref-sample">
    <h3>{tr('从选区学习样式','Sample the selected style')}</h3>
    <p>{tr('请先在 Excel 选含表头的区域或普通图表。单个单元格会尝试所在区域。仅读取样式所需信息，不导入数据或修改工作簿。','In Excel, select a range with headers or a standard chart. For a single cell, Sidecar checks the surrounding region. It reads only style information and leaves the workbook unchanged.')}</p>
    <button className="extract-style" disabled={running || loading || !bindingId} onClick={extract}>
      {loading?tr('正在读取样式…','Reading styles…'):tr('从当前工作簿提取样式','Sample style from workbook')}
    </button>
    {!bindingId && <p>{tr('请先连接或导入工作簿。','Connect or import a workbook first.')}</p>}
    {running && <p>{tr('请等本轮对话结束后再提取。','Wait for the current turn to finish, then try again.')}</p>}
    {error && <p role="alert">{systemText(error)}</p>}
    {sample && <>
      <h3>{tr('样式预览','Style preview')}</h3>
      <p>{sample.kind==='chart' ? tr('图表 · 已检查 '+sample.sampled+' 个系列','Chart · '+sample.sampled+' series checked') :
        tr(sample.rows+' 行 × '+sample.cols+' 列 · 已检查 '+sample.sampled+' 个单元格',
          sample.rows+' × '+sample.cols+' · '+sample.sampled+(sample.sampled===1?' cell checked':' cells checked'))}</p>
      {sample.warnings.map((warning,i)=><p className="pref-warning" key={i}>{systemText(warning)}</p>)}
      {fields.some(([key])=>sample.suggested[key]!=null) ? <>
        <div className="pref-options">
          {fields.map(([key,zh,en])=>{
            const title=tr(zh,en)
            const value = sample.suggested[key]
            if (value==null) return null
            return <label key={key}>
              <input type="checkbox" aria-label={tr('采用','Use ')+title} checked={chosen.includes(key)} onChange={e=>{
                setChosen(e.target.checked?[...chosen,key]:chosen.filter(k=>k!==key))
              }}/>
              <span>{title}</span>
              <b>{typeof value==='string' && key.endsWith('Color') && validColor(value) && <i style={{background:value}}/>}{display(key,value)}</b>
            </label>
          })}
        </div>
      </> : <p>{tr('未找到可采用的样式。请换一个区域或图表重试。','No usable styles found. Try another range or chart.')}</p>}
    </>}
  </div>
  <div className="pref-end pref-sample-end">
    <p>{tr('仅勾选精度或日期时保留样式方案。采纳配色或字体后转为自定义。点「保存」才生效。','Numbers and dates keep your current style. Picking colors or fonts switches to Custom. Click Save to confirm.')}</p>
    <div className="approval-actions">
      <button onClick={close}>{tr('取消','Cancel')}</button>
      {sample && <button className="primary" disabled={!chosen.length || running} onClick={useChosen}>{tr('应用到草稿','Apply to draft')}</button>}
    </div>
  </div>
  </>
}
