import { tr, systemText } from '../i18n'
import { useEffect, useMemo, useRef, useState } from 'react'
import { operationHistory, toolLabel, type Operation, type RewindPreview, type RewindResult, type Turn } from '../chat'
import { Sheet } from './ChatPanels'

interface Props {
  turn:Turn
  hasDraft:boolean
  preview:()=>Promise<RewindPreview>
  apply:(turnId:number|null)=>Promise<RewindResult>
  done:(result:RewindResult)=>void
  close:()=>void
}
function Operations({events}:{events:Operation[]}) {
  const phase = {started:tr('结果待核对','Unverified'),succeeded:tr('完成','Done'),failed:tr('失败','Failed')}
  const calls = useMemo(()=>operationHistory(events),[events])
  const writes = calls.filter(item=>item.mutating || item.risk==='external')
  const [writesOnly,setWritesOnly] = useState(calls.length>5 && writes.length>0 && writes.length<calls.length)
  if (!calls.length) return <p>{tr('本轮没有记录到 Excel 操作。','No Excel activity was recorded for this turn.')}</p>
  return <>
    <div className="rewind-summary">
      <strong>{tr('Excel 操作 '+calls.length+' 次','Excel actions · '+calls.length)}</strong>
      {writes.length>0 && writes.length<calls.length && <label>
        <input type="checkbox" checked={writesOnly} onChange={e=>setWritesOnly(e.target.checked)}/>
        {tr('仅看写入（'+writes.length+'）','Writes only ('+writes.length+')')}
      </label>}
    </div>
    <ol className="rewind-ops" aria-label={tr('上轮操作记录','Previous turn activity')} tabIndex={0}>
      {(writesOnly ? writes : calls).map(op=>{
        const scope = [op.sheet,op.range].filter(Boolean).join('!')
        return <li key={op.seq} data-write={op.mutating || op.risk==='external'}>
          <small>{op.risk==='external' ? tr('导出','Export') : op.mutating ? tr('写入','Write') : tr('读取','Read')}</small>
          <div>{toolLabel(op.tool)}
            {(scope || op.action) && <p>{[scope,op.action].filter(Boolean).join(' · ')}</p>}
          </div>
          <span data-failed={op.phase==='failed'}>{phase[op.phase]}</span>
        </li>
      })}
    </ol>
  </>
}

export function RewindDialog({turn,hasDraft,preview,apply,done,close}:Props) {
  const [data,setData] = useState<RewindPreview|null>(null)
  const [error,setError] = useState('')
  const [busy,setBusy] = useState(false)
  const submitting = useRef(false)
  useEffect(()=>{
    // The hook removes a turn before this dialog closes. Never preview the
    // preceding turn as a side effect of that state update.
    if (submitting.current) return
    let current=true
    void preview().then(result=>{if (current) setData(result)})
      .catch(err=>{if (current) setError(String(err))})
    return ()=>{current=false}
  },[preview])
  async function confirm() {
    if (!data || submitting.current) return
    submitting.current=true
    setBusy(true)
    setError('')
    try { done(await apply(data.turnId)) }
    catch(err) {
      submitting.current=false
      setBusy(false)
      setError(String(err))
    }
  }
  return <Sheet title={tr('回退上轮','Rewind last turn')} close={close} busy={busy}>
    <div className="rewind-content">
      <div className="rewind-prompt">{turn.prompt}</div>
      {data && <>
        {data.workbook && <strong>{data.workbook}</strong>}
        {turn.unsent ? <p>{tr('这条消息未发送。只移除本地失败记录，工作簿不变。','This message was never sent. Only the failed message will be removed. The workbook stays unchanged.')}</p> : <>
          <Operations events={data.operations}/>
          {data.hasSnapshot ? <>
            <p>{tr('将从上轮首次写入前的快照打开新副本，保留当前版本和自动备份。新副本不包含快照之后的手动更改。','Open a copy from the snapshot taken before the first write in the previous turn. The current version and automatic backup are kept. The copy will exclude manual edits made after that snapshot.')}</p>
            <p className="rewind-warning">{tr('已导出的文件、宏对其他文件或系统的影响无法撤销。','Rewinding cannot undo exports or macro changes to other files or systems.')}</p>
          </> : <p>{data.operations.some(op=>op.mutating || op.risk==='external') ?
            tr('本轮没有可用快照。仅回退对话，工作簿和外部文件保持不变。','No snapshot is available. Only the chat will rewind. Your workbook and external files will stay unchanged.') :
            tr('仅回退最近一轮对话，工作簿保持不变。','Rewind the last chat turn only. The workbook will stay unchanged.')}</p>}
        </>}
        {data.warning && <p className="rewind-warning">{systemText(data.warning)}</p>}
        <p>{hasDraft ? tr('上轮问题将替换当前草稿和引文。','The last prompt will replace your draft and quote. ') : tr('上轮问题将放回输入框，供你修改。','The last prompt will return to the input box for editing. ')}{data.hasSnapshot?tr('确认后自动固定恢复副本，保留之前的对话，清空旧引用和会话授权。','The restored copy will be pinned automatically. Earlier chat turns stay. Previous references and session permissions are cleared.'):tr('引用保留。','Your references will be kept.')}</p>
      </>}
      {!data && !error && <p role="status">{tr('正在读取上轮操作…','Loading previous activity…')}</p>}
      {error && <div className="turn-error" role="alert">{systemText(error.replace(/^Error: /,''))}</div>}
    </div>
    <div className="approval-actions">
      <button disabled={busy} onClick={close}>{tr('取消','Cancel')}</button>
      <button className="primary" disabled={!data || busy} onClick={confirm}>
        {busy ? tr('正在回退…','Rewinding…') : data?.hasSnapshot ? tr('回退并固定副本','Rewind and pin copy') : tr('确认回退','Confirm rewind')}
      </button>
    </div>
  </Sheet>
}
