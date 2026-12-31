import { tr, systemText } from '../i18n'
import { useState } from 'react'
import { CopyAccess, type CopyPermission } from './BindingControls'
import { ShieldCheck } from 'lucide-react'
import { toolLabel } from '../chat'
import { describeMode, type PermissionChanges } from '../permission-policy'
import type { PolicyState } from '../use-permission-policy'

interface Props {
  access:CopyPermission
  permissions:PolicyState
  running:boolean
  saving:boolean
  setSaving:(value:boolean)=>void
  close:()=>void
}
export function PermissionSettings({access,permissions,running,saving,setSaving,close}:Props) {
  const {policy,error,refresh,save} = permissions
  const [problem,setProblem] = useState('')
  const [saved,setSaved] = useState(false)
  if (error || !policy) return <div className="pref-load">
    {error ? <p role="alert">{tr('无法读取权限设置。','Could not load permissions. ')}{systemText(error)}</p> : <p role="status">{tr('正在读取权限设置…','Loading permissions…')}</p>}
    <div className="approval-actions"><button onClick={close}>{tr('关闭设置','Close settings')}</button><button className="primary" onClick={refresh}>{tr('重试','Retry')}</button></div>
  </div>
  const {autoMode,regularExcel,always,session,model,cliVersion,reason} = policy
  const disabled = saving || running
  async function change(fields:Partial<PermissionChanges>) {
    if (disabled) return
    setSaving(true)
    setSaved(false)
    setProblem('')
    try {
      await save({autoMode,regularExcel,always,session,...fields})
      setSaved(true)
    } catch (e) {
      setProblem(String(e))
    } finally { setSaving(false) }
  }
  return <>
    <div role="group" className="pref-page" aria-label={tr('权限偏好','Permissions')}>
      <section className="policy-status" aria-label={tr('Chat 启动诊断','Chat startup diagnostics')}>
        <h3><ShieldCheck size={15}/>{tr('实际模式 · ','Active mode · ')}{describeMode(policy).detail}</h3>
        <p>Claude Code {cliVersion || tr('版本待检测','version pending')} · {model || tr('模型待确认','model pending')}</p>
        {reason && <p className="policy-note">{systemText(reason)}</p>}
      </section>
      <CopyAccess access={access}/>
      <label className="pref-check">
        <input disabled={disabled} type="checkbox" checked={autoMode} onChange={e=>change({autoMode:e.target.checked})}/>
        {tr('启动时请求 Auto Mode','Request Auto Mode at startup')}
      </label>
      <p>{tr('由 Claude Code 根据版本、模型和账户策略决定是否启用。实际模式见上方。输入框的「自动 / 标准 / 高级」只决定任务如何执行。','Claude Code checks the version, model and account policy. See the active mode above. Auto, Standard and Advanced in Chat affect task execution only.')}</p>
      <label className="pref-check">
        <input disabled={disabled} type="checkbox" checked={regularExcel} onChange={e=>change({regularExcel:e.target.checked})}/>
        {tr('自动允许常规 Excel 操作','Allow routine Excel actions automatically')}
      </label>
      <p>{tr('Chat 启动时应用，例如读取选区、在空白区域写入周报、设置格式和创建图表。高风险操作不能记住授权。','Applies when Chat starts. Covers reading selections, writing weekly reports in blank areas, formatting and creating charts. High-risk actions require separate approval each time.')}</p>
      {!regularExcel && <p>{tr('关闭后不再预先放行常规操作。Auto Mode、已记住的授权和本机规则仍可生效。','When off, Sidecar stops preapproving routine actions. Auto Mode, remembered grants and local rules can still apply.')}</p>}
      <details className="policy-coverage">
        <summary>{tr('查看常规操作范围','What routine actions include')}</summary>
        <ul>
          <li>{tr('读取选区与工作簿结构、检查数据和对象、核对报表、检查配色与打印。','Read selections and workbook structure. Check data, objects, reports, colors and print settings.')}</li>
          <li>{tr('管理工作表、批量写入空白区域、调整格式、筛选、视图与页面布局。','Manage sheets, fill blank ranges in batches and adjust formatting, filters, views and page layout.')}</li>
          <li>{tr('创建图表、透视表、数据表与切片器，编辑图表，筛选切片器。','Create charts, PivotTables, tables and slicers. Edit charts and filter slicers.')}</li>
        </ul>
        <p>{tr('VBA、直接覆盖单元格、清除内容和底层 Excel 对象操作均不在此范围内。','This excludes VBA, overwriting cells, clearing content and low-level Excel object operations.')}</p>
        <p>{tr('未开启副本放行时，高级批次和整页看板逐批确认，仅能调用受支持的 Excel 操作。批准一个批次不会开放系统脚本权限。','Unless you allow edits for this copy, advanced batches and full dashboards need approval per batch. Approval covers supported Excel actions only. System scripts remain separate.')}</p>
      </details>
      <h3>{tr('已记住的授权','Remembered permissions')}</h3>
      <p>{tr('「始终」按工具记住，会影响其他工作簿。「本次」仅用于当前会话。撤销单独授权后，自动允许规则仍可能放行。','Always applies to a tool across workbooks. Session grants expire with this chat. Automatic rules may still allow a tool after you revoke its grant.')}</p>
      {!!session.length || !!always.length ? (['session','always'] as const).map(scope=>policy[scope].map(name=>
        <div key={scope+name} className="policy-grant">
          <span title={name}>{toolLabel(name)} · {scope==='always'?tr('始终','Always'):tr('本次会话','This session')}</span>
          <button disabled={disabled} onClick={()=>change({[scope]:policy[scope].filter(n=>n!==name)})}
            aria-label={tr('撤销'+(scope==='always'?'始终':'本次会话')+'允许'+toolLabel(name),
              'Revoke '+(scope==='always'?'saved':'session')+' access for '+toolLabel(name))}>{tr('撤销','Revoke')}</button>
        </div>)) : <p className="policy-empty">{tr('暂无单独授权','No individual grants')}</p>}
    </div>
    <div className="pref-end">
      {problem ? <p role="alert">{tr('权限设置未能保存。','Could not save permissions. ')}{systemText(problem)}</p> : <p role="status">{running ? tr('本轮结束后可更改权限。','You can change permissions after this turn.') :
        saving ? tr('正在保存…','Saving…') : (saved?tr('权限已保存。','Permissions saved. '):tr('权限更改自动保存。','Permissions save automatically. '))+tr('更改开关或撤销授权后，请新建对话使更改生效。','Start a new chat to apply changes to switches or revoked grants.')}</p>}
      <div className="approval-actions">
        <button disabled={disabled} onClick={()=>change({autoMode:true,regularExcel:true,always:[],session:[]})}
          title={tr('启用两个开关并清空单独授权','Enable both switches and clear saved grants')}>{tr('恢复默认权限','Reset permissions')}</button>
        <button disabled={saving} className="primary" onClick={close}>{tr('关闭设置','Close settings')}</button>
      </div>
    </div>
  </>
}
