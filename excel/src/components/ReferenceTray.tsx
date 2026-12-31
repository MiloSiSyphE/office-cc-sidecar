import { tr } from '../i18n'
import { useLayoutEffect, useRef, useState } from 'react'
import { ArrowDown, ArrowUp, AtSign, LocateFixed, RefreshCw, ScanLine, TriangleAlert, X } from 'lucide-react'
import { aliasError, keyOf, moveReference, referenceTitle, roleNames, type Pinned, type Role, type TaskMode } from '../references'
import { citation, type ExcelSelection } from '../selection'
import { displayTime } from '../reference-preview'
import type { References } from '../use-references'
import { Sheet } from './ChatPanels'
import { ObjectPreview, objectIcon } from './ObjectPreview'
import { Preview } from './SelectionCapsule'
import './references.css'

export function TaskModeControl({mode,change,disabled}:{mode:TaskMode;change:(mode:TaskMode)=>void;disabled:boolean}) {
  const choices:Record<TaskMode,[string,string]> = {
    auto:[tr('自动','Auto'),tr('由模型选择执行方式','Model decides')],
    standard:[tr('标准','Standard'),tr('用专用工具直接处理','Direct Excel tools')],
    advanced:[tr('高级','Advanced'),tr('梳理依赖，分批执行与核验','Plan and verify batches')],
  }
  return <div className="task-choice">
    <div role="group" aria-label={tr('任务模式','Task mode')}>
      {(Object.keys(choices) as TaskMode[]).map(k=><button type="button" key={k} disabled={disabled}
        aria-pressed={k===mode} title={choices[k][1]+tr('。不改变系统权限。','. System permissions stay the same.')} onClick={()=>change(k)}>{choices[k][0]}</button>)}
    </div>
    <span className="truncate" title={choices[mode][1]+tr('。任务模式与 Claude Code 的权限模式相互独立。','. The task mode is independent of Claude Code permissions.')}>{choices[mode][1]}</span>
  </div>
}

function RoleChoice({row,change,disabled}:{row:Pinned;change:(role:Role)=>void;disabled:boolean}) {
  return <select className="reference-role" aria-label={referenceTitle(row)+tr(' 用途',' role')}
    value={row.role} data-role={row.role} disabled={disabled} onChange={e=>change(e.target.value as Role)}>
    {(Object.keys(roleNames) as Role[]).map(role=><option key={role} value={role}>{roleNames[role]}</option>)}
  </select>
}

type Props={
  refs:References
  selection:ExcelSelection|null
  disabled:boolean
  insert:(row:Pinned)=>void
}
function ReferenceEditor({refs,index,close,selection,disabled,insert}:Props & {index:number;close:()=>void}) {
  const row=refs.rows[index]!, s=row.selection
  const [alias,setAlias]=useState(row.alias)
  const [role,setRole]=useState<Role>(row.role)
  const [binding,setBinding]=useState(false)
  const [bindError,setBindError]=useState(false)
  const problem=aliasError(refs.rows,index,alias.trim())
  const status=refs.statuses[index]!
  const info=refs.info[index],live=info?.live
  const preview=live?.selection ?? s
  function save(mention:boolean) {
    if (disabled || problem) return
    const next={...row,alias:alias.trim(),role}
    refs.setRows(refs.rows.map((r,i)=>index===i ? next : r))
    close()
    if (mention) insert(next)
  }
  return <Sheet title={tr('引用 ','Reference ')+(index+1)+tr(' · 预览与设置',' · Details')} close={close} busy={disabled}>
    <div className="reference-editor">
      <div className="pin-book">{s.workbook}</div>
      <strong>{citation(s)}</strong>
      {status.state!=='valid' && <div className="pin-warning">{status.reason}</div>}
      <div>
        {preview.object ? <ObjectPreview object={preview.object} selection={preview} id="fixed-object"/> :
          <Preview selection={preview} id="fixed-range"/>}
        <p className="snapshot-times">
          {info && tr('添加于 ','Added ')+displayTime(info.addedAt)}
          {live && ' · '+(status.state==='valid'?tr('已刷新 ','Updated '):tr('上次刷新 ','Last updated '))+displayTime(live.checkedAt)}
          <button disabled={disabled} onClick={()=>void refs.verify()}>{tr('刷新预览','Refresh')}</button>
        </p>
        {live?.changes.length ? <div className="snapshot-diff">
          <b>{tr('与添加时相比，预览已变化','Changes since pinning')}</b>
          {live.changes.map((diff,i)=><p key={i}>{diff}</p>)}
        </div> : <p>{live ? tr('预览与添加时一致。','Preview unchanged. ') : tr('当前显示添加时的快照。','Showing the original preview. ')}{tr('发送前会再次核对引用。','Sidecar rechecks references before sending.')}</p>}
        {live && !!live.changes.length && <details className="prior-preview">
          <summary>{tr('查看添加时的预览','Show original preview')}</summary>
          {s.object ? <ObjectPreview object={s.object} selection={s} id="original-object"/> :
            <Preview selection={s} id="original-range"/>}
        </details>}
      </div>
      <label>{tr('别名','Alias')}
        <input placeholder={tr('可选，例如 原始数据','Optional, e.g. RawData')} type="text" maxLength={40} value={alias}
          onChange={e=>setAlias(e.target.value)} onKeyDown={e=>{
            if(e.key==='Enter' && !e.nativeEvent.isComposing) save(false)
          }}/>
      </label>
      {problem && <p className="pin-warning" role="alert">{problem}</p>}
      <label>{tr('用途','Role')}<RoleChoice row={{...row,role}} disabled={disabled} change={setRole}/></label>
      <p>{role==='auto' ? tr('模型结合指令判断用途，目标不明确时会提问。','The model infers the role from your message and asks if the target is unclear.') :
        role==='target' ? tr('允许模型在你指定的范围内修改，授权规则仍然有效。','Allow edits within this target. Your permission rules still apply.') :
          role==='source' ? tr('仅读取这处数据，不修改源内容。','Use this data as a read-only source.') : tr('只参考这里的样式，不修改原件。','Use this style as a guide. Leave the original intact.')}</p>
      <div className="pin-rebind">
        <button type="button" disabled={disabled} onClick={()=>setBinding(b=>!b)}>
          <RefreshCw size={13}/>{tr('重新绑定','Replace')}
        </button>
        {binding && <div>
          <p>{tr('先在 Excel 中选新位置，确认后替换这一项。保留原来的别名和用途。','Select a new location in Excel, then confirm to replace this reference. Its alias and role stay the same.')}</p>
          <strong>{selection ? selection.workbook+' · '+citation(selection) : tr('请在 Excel 中选择新位置。','Select a new location in Excel.')}</strong>
          <button type="button" disabled={disabled||!selection || (selection.areas?.length ?? 0)>1} onClick={async()=>{
            if (!selection) return
            setBindError(false)
            if(await refs.attach(selection,index)) close()
            else setBindError(true)
          }}>{tr('确认绑定当前选区','Use current selection')}</button>
          {bindError && <p className="pin-warning" role="alert">{tr('未能绑定。请确认新位置没有重复，退出编辑并重试。','Check for a duplicate location, finish editing in Excel and try again.')}</p>}
          {(selection?.areas?.length ?? 0)>1 && <p>{tr('请只选择一个区域。','Select a single range.')}</p>}
        </div>}
      </div>
    </div>
    <div className="approval-actions">
      <button disabled={!!problem||disabled} onClick={()=>save(true)}>{tr('在正文中 @','Mention with @')}</button>
      <button disabled={!!problem||disabled} className="primary" onClick={()=>save(false)}>{tr('保存引用','Save reference')}</button>
    </div>
  </Sheet>
}

export function ReferenceTray({refs,selection,disabled,insert}:Props) {
  const {rows,statuses,focus,blocked}=refs
  const list=useRef<HTMLOListElement>(null)
  const [editor,setEditor]=useState(-1)
  const [sorting,setSorting]=useState(false)
  const [collapsed,setCollapsed]=useState(false)
  useLayoutEffect(()=>{
    if (!focus || !rows.length) return
    setCollapsed(false)
    const i=rows.findIndex(item=>keyOf(item.selection)===focus.key)
    const frame=requestAnimationFrame(()=>{
      const item=list.current?.children[i]
      item?.scrollIntoView({block:'nearest'})
      if (!window.matchMedia('(prefers-reduced-motion:reduce)').matches)
        item?.animate([{background:'#cfdbff'},{background:'transparent'}],{duration:750})
    })
    return ()=>cancelAnimationFrame(frame)
    // Only scroll on an explicit attach, including a repeated attach.
  },[focus])
  if (!rows.length) return null
  const changes=refs.info.filter((info,i)=>statuses[i]?.state==='valid' && info?.live?.changes.length)
  const compact=collapsed && !blocked
  return <div className="ref-area">
    <div className="ref-toolbar">
      <button onClick={()=>setCollapsed(!compact)} aria-expanded={!compact} disabled={!!blocked}>
        {rows.length} {tr('处引用',rows.length===1?'reference':'references')} · {compact ? tr('展开','Show') : tr('收起','Hide')}
      </button>
      <span>{changes.length ? changes.length+tr(' 处预览已变化',' changed') : tr('输入 @ 指定','Type @ to mention')}</span>
      <button disabled={disabled} title={tr('刷新全部引用预览','Refresh all references')} aria-label={tr('刷新全部引用预览','Refresh all references')} onClick={()=>void refs.verify()}><RefreshCw size={12}/></button>
      {rows.length>1 && <button disabled={disabled} aria-pressed={sorting} onClick={()=>{setSorting(!sorting);setCollapsed(false)}}>{sorting?tr('完成','Done'):tr('排序','Sort')}</button>}
      <button disabled={disabled} onClick={()=>refs.setRows([])}>{tr('清空','Clear')}</button>
    </div>
    {!compact && <ol className="reference-list" aria-label={tr('已固定引用','Pinned references')} ref={list}>
      {rows.map((row,i)=>{
        const snapshot=row.selection
        const icon=snapshot.object ? objectIcon[snapshot.object.kind] : ScanLine
        const Icon=icon || ScanLine
        const state=statuses[i]!
        const label=referenceTitle(row)
        const diff=state.state==='valid' && refs.info[i]?.live?.changes.join(' · ')
        return <li key={keyOf(snapshot)} className="draft-reference" data-validity={state.state}
          title={snapshot.workbook+' · '+label+(state.reason ? ' · '+state.reason : '')}>
          {sorting && rows.length>1 ? <div className="pin-order">
            {[-1,1].map(d=><button key={d} disabled={disabled||!rows[i+d]} aria-label={(d<0?tr('上移','Move up '):tr('下移','Move down '))+label} onClick={()=>{
              refs.setRows(moveReference(rows,i,d))
              requestAnimationFrame(()=>list.current?.children[i+d]?.scrollIntoView({block:'nearest'}))
            }}>{d<0?<ArrowUp size={14}/>:<ArrowDown size={14}/>}</button>)}
          </div> :
            <button disabled={disabled || state.state!=='valid'} aria-label={tr('定位','Locate ')+label} title={tr('在 Excel 中定位','Locate in Excel')}
              onClick={()=>void refs.locate(snapshot)}>{state.state==='valid'?<LocateFixed size={14}/>:<TriangleAlert size={14}/>}</button>}
          <button disabled={disabled} className="ref-label" aria-label={tr('预览与设置','Preview and edit ')+label}
            title={diff ? label+' · '+diff : tr('预览、别名与重新绑定 · ','Preview, rename or replace · ')+label} onClick={()=>setEditor(i)}>
            {diff ? <small className="diff-flag">{tr('已变化','Changed')}</small> : <Icon size={13}/>}
            <span className="truncate">{row.alias && <b>{row.alias} · </b>}{citation(snapshot)}</span>
          </button>
          <RoleChoice row={row} disabled={disabled} change={role=>refs.setRows(rows.map((r,j)=>j===i ? {...r,role} : r))}/>
          <button disabled={disabled} title={tr('插入正文','Insert in message')} aria-label={tr('插入正文','Insert ')+label} onClick={()=>insert(row)}><AtSign size={14}/></button>
          <button disabled={disabled} title={tr('移除固定引用','Remove reference')} aria-label={rows.length>1 ? tr('移除','Remove ')+label : tr('移除固定引用','Remove reference')}
            onClick={()=>refs.setRows(rows.filter((_,j)=>j!==i))}><X size={14}/></button>
        </li>
      })}
    </ol>}
    {blocked && <div className="pin-warning" role="status">
      <span>{blocked.reason || tr('请检查标记的引用。','Check the flagged references.')}</span>
      <button disabled={disabled} onClick={refs.retry}>{tr('复查','Recheck')}</button>
      {blocked.state==='invalid' && <button disabled={disabled} onClick={()=>setEditor(statuses.indexOf(blocked))}>{tr('重新绑定','Replace')}</button>}
    </div>}
    {rows[editor] && <ReferenceEditor refs={refs} index={editor} close={()=>setEditor(-1)}
      selection={selection} disabled={disabled} insert={insert}/>}
  </div>
}
