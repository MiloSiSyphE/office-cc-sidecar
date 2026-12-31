import { tr, systemText } from '../i18n'
import { useEffect, useState } from 'react'
import { invoke } from '@tauri-apps/api/core'
import { ChevronDown, FileSpreadsheet, LoaderCircle, LockKeyhole, RefreshCw } from 'lucide-react'
import type { Binding, Candidate } from '../selection'
import { Sheet } from './ChatPanels'
import './binding.css'

export type CopyPermission={
  binding:Binding|null
  enabled:boolean
  blocked:boolean
  pending:boolean
  issue:string
  change:(enabled:boolean)=>void
}
export function CopyAccess({access}:{access:CopyPermission}) {
  const {binding,enabled,blocked,pending,issue,change}=access
  const available=binding?.valid && binding.kind==='copy'
  return <section className="copy-access">
    <label>
      <input type="checkbox" checked={enabled} disabled={!available || blocked || pending}
        onChange={e=>change(e.target.checked)}/>
      {tr('本次会话放行此副本的 Excel 操作','Allow Excel edits on this copy for this chat')}
    </label>
    {available ? <>
      <p>{tr('仅限当前固定副本。允许看板、批量编辑、覆盖已确认目标、恢复筛选、图表与美化。宏、脚本和系统命令单独确认。','Applies to the pinned copy only. Allows dashboards, batch edits, overwriting confirmed targets, restoring filters, charts and formatting. Macros, scripts and system commands require separate approval.')}</p>
      <p>{tr('取消勾选即可撤销。新对话、换文件或绑定失效后自动关闭。保留日志和回退入口。','Uncheck to revoke access. This resets when you start a new chat, change files or lose the connection. Logs and rewind stay available.')}</p>
      {blocked && <p>{tr('请等当前操作结束后再更改。','Wait for the current action to finish.')}</p>}
    </> : <p>{tr('仅可对通过「＋」或拖放导入的工作副本启用。直接连接的原件不适用。','Available only for working copies imported with + or drag and drop. Direct connections edit the original.')}</p>}
    {pending && <p role="status">{tr('正在更新副本权限…','Updating permissions…')}</p>}
    {issue && <p role="alert">{systemText(issue)}</p>}
  </section>
}

export function BindingStrip({access}:{access:CopyPermission}) {
  const [details,setDetails]=useState(false)
  const {binding:b,enabled}=access
  if (!b) return null
  return <div className="binding-strip" data-paused={!b.valid}>
    <button className="binding-summary" aria-label={tr('查看固定工作簿','View pinned workbook')} aria-haspopup="dialog" onClick={()=>setDetails(true)}
      title={b.path}>
      <LockKeyhole size={13}/>
      <b>{b.valid?tr('已固定','Pinned'):tr('已暂停','Paused')}</b>
      <strong className="truncate">{b.name}</strong>
      <span className="book-type" data-copy={b.kind==='copy'}>{b.kind==='copy' ? tr('副本','Copy') : tr('原件','Original')}</span>
      <ChevronDown size={13}/>
    </button>
    {b.kind==='copy' && b.valid && <button className="quick-access" aria-label={tr('管理副本权限','Manage copy permissions')}
      data-active={enabled} onClick={()=>setDetails(true)}>{enabled?tr('本次已放行','Allowed for chat'):tr('副本权限','Permissions')}</button>}
    {details && <Sheet title={tr('固定工作簿','Pinned workbook')} busy={access.pending} close={()=>setDetails(false)}>
      <div className="binding-details">
        <strong>{b.name}</strong>
        <p>{b.path || tr('该工作簿尚未保存。','This workbook has not been saved.')}</p>
        <p>{tr('Excel 进程 ','Excel PID ')}{b.excelPid}{tr(' · 窗口 ',' · Window ')}{b.targetHwnd}</p>
        <p>{tr('绑定 ID　','Binding ID ')}{b.bindingId}</p>
      </div>
      <p>{tr('切换 Excel 窗口或调整贴合布局不会更改目标。要更换工作簿，请用「＋」导入副本或点「连接」选择原件。','Switching windows or changing the layout keeps this workbook pinned. Use + to import a copy or Connect to choose an original.')}</p>
      <CopyAccess access={access}/>
      <div className="approval-actions"><button className="primary" disabled={access.pending} onClick={()=>setDetails(false)}>{tr('完成','Done')}</button></div>
    </Sheet>}
  </div>
}

type PickerProps={
  close:()=>void
  connect:(candidate:Candidate)=>Promise<void>
  binding:Binding|null
}
export function WorkbookPicker({close,connect,binding}:PickerProps) {
  const [items,setItems]=useState<Candidate[]>([])
  const [selection,setSelection]=useState<Candidate|null>(null)
  const [loading,setLoading]=useState(true)
  const [connecting,setConnecting]=useState(false)
  const [issue,setIssue]=useState('')
  const [refresh,setRefresh]=useState(0)
  useEffect(()=>{
    let active=true
    setLoading(true)
    setIssue('')
    setSelection(null)
    setItems([])
    void invoke<Candidate[]>('list_workbooks').then(list=>{
      if (active) setItems(list)
    }).catch(e=>{if (active) setIssue(String(e))}).finally(()=>{if (active) setLoading(false)})
    return ()=>{active=false}
  },[refresh])
  async function choose() {
    if (!selection || connecting) return
    setConnecting(true)
    setIssue('')
    try { await connect(selection);close() }
    catch(error) { setIssue(String(error));setSelection(null);setConnecting(false) }
  }
  return <Sheet title={tr('连接已打开的工作簿','Connect to an open workbook')} close={close} busy={connecting}>
    <p>{tr('将直接读取和编辑所选原件。需要保留原文件时，请用「＋」导入工作副本。','You will read and edit the selected original. To keep it unchanged, use + to import a working copy.')}</p>
    {binding && <p className="switch-notice">{tr('连接成功后将新建对话，清空草稿、引用和本次授权。取消或连接失败时保留当前会话。','Connecting starts a new chat and clears your draft, references and session permissions. If you cancel or the connection fails, this chat stays open.')}</p>}
    {loading ? <p className="book-loading" role="status"><LoaderCircle size={14} className="animate-spin"/>{tr('正在查找 Excel 工作簿…','Looking for Excel workbooks…')}</p> :
      items.length ? <div role="radiogroup" className="workbook-list" aria-label={tr('选择工作簿','Choose a workbook')}>
        {items.map(book=><label key={book.excelPid+'-'+book.targetHwnd} data-selected={selection===book}>
          <input name="workbook" type="radio" checked={selection===book} disabled={connecting} onChange={()=>setSelection(book)}/>
          <span>
            <b><FileSpreadsheet size={15}/>{book.name}</b>
            <small>{book.path || tr('尚未保存','Unsaved')}</small>
            <small>{tr('Excel 进程 ','Excel PID ')}{book.excelPid}{tr(' · 窗口 ',' · Window ')}{book.targetHwnd}</small>
          </span>
        </label>)}
      </div> :
      !issue && <p className="book-loading" role="status">{tr('没有找到可连接的工作簿。请先在桌面 Excel 中打开文件，再点刷新。','No workbooks found. Open a file in desktop Excel, then select Refresh.')}</p>}
    {issue && <p className="book-problem" role="alert">{systemText(issue)}</p>}
    <div className="approval-actions book-actions">
      <button disabled={connecting||loading} onClick={()=>setRefresh(n=>n+1)}><RefreshCw size={13}/>{tr('刷新','Refresh')}</button>
      <button disabled={connecting} onClick={close}>{tr('取消','Cancel')}</button>
      <button className="primary" disabled={connecting||loading||!selection} onClick={choose}>{connecting?tr('正在连接…','Connecting…'):tr('连接原件','Connect original')}</button>
    </div>
  </Sheet>
}
