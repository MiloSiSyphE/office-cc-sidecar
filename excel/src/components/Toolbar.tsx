import { tr } from '../i18n'
import { LanguageToggle } from './LanguageToggle'
import { ClipboardCheck, Columns2, FileSpreadsheet, Link2, PanelRight, Pause, Pin, Plus, RefreshCw, Settings, TriangleAlert } from 'lucide-react'
import { type Status } from '../selection'

export type Action = 'set_pinned' | 'set_docked' | 'snap_layout' | 'restart_watch'

interface Props {
  status: Status
  connect:()=>void
  busy: boolean
  layoutBlocked: string
  preferences: ()=>void
  preferencesError: boolean
  pick?: ()=>void
  report?: ()=>void
  act: (name: Action, enabled?: boolean) => void
}

export function Toolbar({ status, connect, busy, layoutBlocked, act, pick,report,preferences,preferencesError }: Props) {
  const { excel, docked, pinned, watch, watchError, binding } = status
  const importHint = layoutBlocked || tr('在独立的 Excel 窗口中打开工作簿副本','Open a working copy in a separate Excel window')
  const dockLabel = docked ? tr('暂停贴合','Undock') : tr('贴合','Dock')
  const blocked = busy || !!layoutBlocked

  return (
    <header className="toolbar flex items-center gap-2 px-3">
      <span className="relative flex shrink-0" aria-hidden="true">
        <FileSpreadsheet size={20} color="#365acb" strokeWidth={1.9} />
        <i className={'connection-dot ' + (watch && excel && !watchError ? 'online' : '')} />
      </span>
      <button className="connect-book" disabled={blocked} onClick={connect} title={layoutBlocked||tr('连接已打开的工作簿','Connect to an open workbook')}
        aria-label={tr('连接工作簿','Connect workbook')}><Link2 size={14}/>{tr('连接','Connect')}</button>
      <div className="tool-set flex shrink-0 items-center gap-1" role="group" aria-label={tr('窗口布局','Window layout')}>
        <span className="flex" title={importHint}>
          <button className="tool import-button" disabled={!pick || blocked} onClick={pick} title={importHint} aria-label={tr('导入工作簿','Import workbook')}><Plus size={18}/></button>
        </span>
        {report && <button className="tool" onClick={report} title={tr('上次导入诊断','Last import check')} aria-label={tr('查看导入诊断','View import checks')}><ClipboardCheck size={16}/></button>}
        {binding?.valid && !watch && !watchError && (
          <button className="tool" disabled={busy} onClick={() => act('restart_watch')}
            title={tr('重新连接 Excel','Reconnect Excel')} aria-label={tr('重新连接 Excel','Reconnect Excel')}><RefreshCw size={15} /></button>
        )}
        <button className="tool" disabled={busy} onClick={() => act('set_pinned', !pinned)}
          title={pinned ? tr('取消置顶','Turn off always on top') : tr('窗口置顶','Always on top')} aria-label={tr('窗口置顶','Always on top')} aria-pressed={pinned}>
          <Pin size={16} />
        </button>
        {binding?.valid && <button className="tool split dock-toggle" disabled={blocked} onClick={() => act('set_docked', !docked)}
          title={layoutBlocked || (docked ? tr('暂停贴合，自由移动两个窗口','Undock to move the windows independently') : tr('贴合到 Excel 右侧，跟随窗口移动','Dock to the right of Excel and follow the window'))}
          aria-label={dockLabel} aria-pressed={docked}>
          {docked ? <Pause size={15} /> : <PanelRight size={15} />}<span>{dockLabel}</span>
        </button>}
        {binding?.valid && excel && <button className="tool split" disabled={blocked} onClick={() => act('snap_layout')}
          title={layoutBlocked || tr('重新贴合，恢复左侧 Excel 和右侧 Chat 的布局','Restore Excel on the left and Chat on the right')} aria-label={tr('重新贴合','Realign')}>
          <Columns2 size={15} /><span>{tr('重新贴合','Realign')}</span>
        </button>}
        <LanguageToggle/>
        <button className="tool preferences-open" disabled={busy} onClick={preferences}
          title={preferencesError?tr('读取 Excel 操作偏好失败，点击重试','Could not load Excel preferences. Click to retry.'):tr('Excel 操作偏好','Excel preferences')} aria-label={tr('Excel 操作偏好','Excel preferences')} aria-haspopup="dialog">
          <Settings size={16}/>{preferencesError && <TriangleAlert size={11}/>}
        </button>
      </div>
    </header>
  )
}
