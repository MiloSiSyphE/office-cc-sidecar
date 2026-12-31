import { tr, systemText } from '../i18n'
import { LanguageToggle } from './LanguageToggle'
import { useEffect, useState } from 'react'
import { invoke } from '@tauri-apps/api/core'
import type { CopyPermission } from './BindingControls'
import { PermissionSettings } from './PermissionSettings'
import type { PolicyState } from '../use-permission-policy'
import { StyleSampler } from './StyleSampler'
import { Sheet } from './ChatPanels'
import { AppCredit } from './AppCredit'
import { applySample, defaultPreferences, slate, validColor, type ExcelPreferences, type ExcelProfile } from '../preferences'
import './preferences.css'

const pages = ['操作','格式','提取样式','Markdown','权限'] as const
const pageLabels:Record<typeof pages[number],string> = {'操作':'Editing','格式':'Format','提取样式':'Sample style',Markdown:'Markdown','权限':'Permissions'}
const colors = [
  ['headerColor','表头底色','Header fill'],['headerTextColor','表头字色','Header text'],['primaryColor','主指标','Main metric'],['refundColor','退款','Refunds'],['netColor','净成交额','Net sales'],
] as const

interface Props {
  access:CopyPermission
  permissions:PolicyState
  initialTab:'操作'|'权限'
  profile:ExcelProfile|null
  loadError:string
  running:boolean
  retry:()=>void
  close:()=>void
  saved:(profile:ExcelProfile)=>void
}
export function Preferences({access,profile,loadError,running,retry,close,saved,permissions,initialTab}:Props) {
  const [sampling,setSampling] = useState(false)
  const [saving,setSaving] = useState(false)
  const [error,setError] = useState('')
  const [tab,setTab] = useState<typeof pages[number]>(initialTab)
  const [draft,setDraft] = useState<ExcelPreferences|null>(null)
  const loaded = draft ?? profile?.preferences
  const p = loaded?.references==='follow' ? {...loaded,references:'confirmed' as const} : loaded
  const count = Array.from(p?.notes ?? '').length
  const invalidFont = [p?.headerFont,p?.bodyFont].some(font=>font && (Array.from(font).length>64 || /[\x00-\x1f\x7f<>"`|]/.test(font)))
  const invalid = invalidFont ? tr('请检查「格式」中的字体名，仅允许 64 字以内的普通文本。','In Format, use plain text for font names, up to 64 characters.') : count>2000 ? tr('请将「操作」中的补充偏好缩短到 2,000 字以内。','Limit your notes in Editing to 2,000 characters.') :
    p?.style==='custom' && colors.some(([k])=>!validColor(p[k])) ? tr('请在「格式」中填写完整的颜色代码，如 #365ACB。','Enter a six-digit color in Format, such as #365ACB.') : ''
  const blocked = !p || saving || sampling || running || tab==='提取样式' || !!invalid
  function edit(change:Partial<ExcelPreferences>) {
    if (!p) return
    setDraft({...p,...change})
    setError('')
  }
  function changeStyle(style:ExcelPreferences['style']) {
    if (!p) return
    const repaired:Partial<ExcelPreferences> = {style}
    for (const [key] of colors) if (!validColor(p[key])) repaired[key] = slate[key]
    if (invalidFont) {
      repaired.headerFont=profile?.preferences.headerFont ?? ''
      repaired.bodyFont=profile?.preferences.bodyFont ?? ''
    }
    edit(repaired)
  }
  async function save() {
    if (blocked) return
    setError('')
    setSaving(true)
    try {
      saved(await invoke<ExcelProfile>('save_excel_preferences',{preferences:p}))
    } catch (e) {
      setError(String(e))
      setSaving(false)
    }
  }
  return <Sheet title={tr('Excel 操作偏好','Excel preferences')} action={<LanguageToggle/>} close={close} busy={saving}>
    <div className="pref-root">
        <nav aria-label={tr('偏好分类','Preference categories')}>
          {pages.map(name=><button key={name} disabled={sampling || saving} aria-pressed={tab===name} onClick={()=>setTab(name)}>{tr(name,pageLabels[name])}</button>)}
        </nav>
      {tab==='权限' ? <PermissionSettings access={{...access,blocked:access.blocked || saving}} permissions={permissions} running={running} saving={saving} setSaving={setSaving} close={close}/> : loadError ? <div className="pref-load">
        <p role="alert">{tr('读取偏好失败，已禁用保存。','Saving is disabled because preferences could not be loaded. ')}{systemText(loadError)}</p>
        <div className="approval-actions"><button onClick={close}>{tr('取消','Cancel')}</button><button className="primary" onClick={retry}>{tr('重试','Retry')}</button></div>
      </div> : (!profile || !p) ? <p role="status">{tr('正在读取偏好…','Loading preferences…')}</p> : <>
        {tab==='提取样式' ?
          <StyleSampler bindingId={access.binding?.valid ? access.binding.bindingId : undefined} running={running} loading={sampling} setLoading={setSampling} close={close} apply={style=>{edit(applySample(p,style));setTab('格式')}}/> : <>
        <div role="group" className="pref-page" key={tab} inert={saving} aria-label={tr(tab+'偏好',pageLabels[tab]+' preferences')}>
          {tab==='操作' ? <>
            <label>{tr('结果位置','Output location')}
              <select value={p.placement} onChange={e=>edit({placement:e.target.value as ExcelPreferences['placement']})}>
                <option value="smart">{tr('智能选择','Automatic')}</option><option value="new_sheet">{tr('优先新工作表','Prefer a new sheet')}</option><option value="in_place">{tr('优先原位','Prefer in place')}</option>
              </select>
            </label>
            <p>{{smart:tr('报表与分析结果放在新表，局部编辑留在原处。','Place reports and analyses on new sheets. Make local edits in place.'),new_sheet:tr('优先在新表输出，尽量保留原表。','Use a new sheet where possible and keep the original intact.'),in_place:tr('优先在当前表处理，先检查目标位置是否可用。','Check the destination first, then work on the current sheet.')}[p.placement]}</p>
            <label>{tr('计算方式','Calculations')}
              <select value={p.formulas} onChange={e=>edit({formulas:e.target.value as ExcelPreferences['formulas']})}>
                <option value="dynamic">{tr('优先用公式','Prefer formulas')}</option><option value="ask">{tr('计算前询问','Ask first')}</option><option value="values">{tr('静态结果','Values only')}</option>
              </select>
            </label>
            <p>{{dynamic:tr('源数据变化时，计算结果可以随之更新。','Results update when the source data changes.'),ask:tr('先询问要保留公式还是写入数值。','Ask whether to keep formulas or write values.'),values:tr('写入当前数值，源数据变化后需重新计算。','Write current values. Recalculate after the source data changes.')}[p.formulas]}</p>
            <label>{tr('引用规则','References')}
              <select value={p.references} onChange={e=>edit({references:e.target.value as ExcelPreferences['references']})}>
                <option value="confirmed">{tr('优先固定引用','Prefer pinned references')}</option><option value="ask">{tr('不明确时询问','Ask if unclear')}</option>
              </select>
            </label>
            <p>{p.references==='ask'?tr('目标不明确时先询问。','Ask before editing if the target is unclear. '):tr('优先使用主动添加的引用。','Use the references you pin first. ')}{tr('切换窗口或单元格不会自动添加引用。','Switching windows or selecting another cell does not add references.')}</p>
            <label className="pref-notes">{tr('补充偏好','Additional preferences')}<span aria-hidden="true">{count} / 2000</span>
              <textarea aria-label={tr('补充偏好','Additional preferences')} rows={4} placeholder={tr('支持 Markdown，例如每张周报请标注统计周期和币种。','Markdown supported. For example, include the date range and currency on every weekly report.')} value={p.notes} onChange={e=>edit({notes:e.target.value})}/>
            </label>
            <p>{tr('偏好会随请求提交给本机 Claude Code，请勿填写凭证或敏感数据。','Your preferences go to the local Claude Code client with each request. Leave out credentials and sensitive data.')}</p>
          </> : tab==='格式' ? <>
            <label>{tr('样式方案','Style')}
              <select value={p.style} onChange={e=>changeStyle(e.target.value as ExcelPreferences['style'])}>
                <option value="slate">{tr('默认蓝灰','Blue-gray default')}</option><option value="preserve">{tr('沿用现有样式','Keep current style')}</option><option value="custom">{tr('自定义样式','Custom')}</option>
              </select>
            </label>
            {p.style==='preserve' ? <p>{tr('沿用现有表格、字体和图表配色。','Keep the existing table styles, fonts and chart colors.')}</p> : <div className="pref-colors">
              {colors.map(([k,zh,en])=>{
                const title=tr(zh,en)
                const color = p.style==='slate' ? slate[k] : p[k]
                return <div key={k}><span>{title}</span><div>
                  {p.style==='custom' ? <>
                    <input type="color" aria-label={tr(title+'取色','Pick '+title.toLowerCase()+' color')} value={validColor(color)?color:slate[k]} onChange={e=>edit({[k]:e.target.value.toUpperCase()})}/>
                    <input type="text" aria-label={tr(title.endsWith('色')?title:title+'颜色',title+' hex color')} maxLength={7} value={color} spellCheck={false} aria-invalid={!validColor(color)} onChange={e=>edit({[k]:e.target.value.toUpperCase()})}/>
                  </> : <><i style={{background:color}}/>{color}</>}
                </div></div>
              })}
            </div>}
            {p.style==='slate' && <p>{tr('沿用现有字体，表头 11 磅加粗，正文 10 磅。选择「自定义样式」可编辑。','Keep current fonts. Use 11 pt bold headers and 10 pt body text. Select Custom to edit these settings.')}</p>}
            {p.style==='custom' && <>
            {(['header','body'] as const).map(part=>{
              const fontKey = (part+'Font') as 'headerFont'|'bodyFont'
              const sizeKey = (part+'Size') as 'headerSize'|'bodySize'
              const name = part==='header'?tr('表头','Header'):tr('正文','Body')
              return <div className="pref-font" key={part}>
                <label>{name}{tr('字体',' font')}<input type="text" value={p[fontKey]} placeholder={tr('沿用现有','Keep current')} onChange={e=>edit({[fontKey]:e.target.value})}/></label>
                <label>{name}{tr('字号',' size')}<select value={p[sizeKey]} onChange={e=>edit({[sizeKey]:Number(e.target.value)})}>
                  {Array.from({length:43},(_,i)=><option key={i} value={i+6}>{i+6} {tr('磅','pt')}</option>)}
                </select></label>
              </div>
            })}
            <label className="pref-check"><input type="checkbox" checked={p.headerBold} onChange={e=>edit({headerBold:e.target.checked})}/>{tr('表头加粗','Bold headers')}</label></>}
            {(['amountDecimals','percentDecimals'] as const).map(key=><label key={key}>
              {key==='amountDecimals'?tr('金额精度','Amounts'):tr('百分比精度','Percentages')}
              <select value={p[key]} onChange={e=>edit({[key]:Number(e.target.value)})}>
                {[0,1,2,3,4].map(d=><option key={d} value={d}>{d} {tr('位小数',d===1?'decimal place':'decimal places')}</option>)}
              </select>
            </label>)}
            <label>{tr('日期格式','Date format')}
              <select value={p.dateFormat} onChange={e=>edit({dateFormat:e.target.value as ExcelPreferences['dateFormat']})}>
                <option>yyyy-mm-dd</option><option>yyyy/mm/dd</option><option>yyyy-mm</option><option value="preserve">{tr('沿用现有格式','Keep current format')}</option>
              </select>
            </label>
            <div className="pref-example">
              <span>{tr('显示示例','Preview')}</span>
              <b>{(12345.6789).toLocaleString('en-US',{minimumFractionDigits:p.amountDecimals,maximumFractionDigits:p.amountDecimals})}</b>
              <b>{(12.3456).toFixed(p.percentDecimals)}%</b>
              <b>{{'yyyy-mm-dd':'2026-03-18','yyyy/mm/dd':'2026/03/18','yyyy-mm':'2026-03',preserve:tr('原日期格式','Existing date format')}[p.dateFormat]}</b>
            </div>
            <label className="pref-check"><input type="checkbox" checked={p.autofit} onChange={e=>edit({autofit:e.target.checked})}/>{tr('自动调整列宽和行高','AutoFit rows and columns')}</label>
            <p>{tr('调整会影响整行或整列。请留意相邻内容与图表位置。','AutoFit affects entire rows and columns. Check nearby content and chart positions.')}</p>
          </> : <>
            <h3>{draft?tr('当前草稿','Current draft'):tr('当前偏好','Saved preferences')}</h3>
            <p>{tr('此 Markdown 文件由设置生成。保存时更新偏好文件，原工作流保持不变。请在「操作」中编辑补充偏好。','Saving updates this Markdown file and keeps the original workflow intact. Edit your notes under Editing.')}</p>
            <code className="pref-path">{profile.path}</code>
            {!invalid && (draft ? <Preview draft={draft}/> : <pre>{profile.markdown}</pre>)}
          </>}
        </div>
        <div className="pref-end">
          {invalid || error ? <p role="alert">{invalid || tr('未能保存。','Could not save. ')+systemText(error)}</p> :
            <p>{running ? tr('请等本轮对话结束后再保存。','Wait for the current turn to finish before saving.') : tr('保存后，Chat 下次发送时生效。','Saved preferences apply to your next message.')}</p>}
          <div className="approval-actions">
            <button disabled={saving || sampling} onClick={()=>{setDraft(defaultPreferences);setError('')}}>{tr('恢复默认','Reset defaults')}</button>
            <button disabled={saving} onClick={close}>{tr('取消','Cancel')}</button>
            <button disabled={blocked} className="primary" onClick={save}>{saving?tr('保存中…','Saving…'):tr('保存','Save')}</button>
          </div>
        </div>
        </>}
      </>}
      <AppCredit/>
    </div>
  </Sheet>
}

function Preview({draft}:{draft:ExcelPreferences}) {
  const [value,setValue] = useState('')
  const [error,setError] = useState('')
  useEffect(()=>{
    let active = true
    setValue('')
    setError('')
    void invoke<ExcelProfile>('preview_excel_preferences',{preferences:draft})
      .then(result=>{if(active) setValue(result.markdown)})
      .catch(e=>{if(active) setError(String(e))})
    return ()=>{active=false}
  },[draft])
  if (error) return <p role="alert">{tr('无法预览。','Preview unavailable. ')}{systemText(error)}</p>
  return value ? <pre>{value}</pre> : <p role="status">{tr('正在生成预览…','Generating preview…')}</p>
}
