import { tr } from './i18n'
import type { Turn } from './chat'
import type { ExcelSelection } from './selection'

export function workbookKey(s:ExcelSelection|null) {
  return s?.targetHwnd && s.workbookId && s.workbook ? JSON.stringify([s.bindingId,s.targetHwnd,s.workbookId,s.workbook]) : undefined
}
export type DashboardPhase='waiting'|'working'|'ready'|'review'
export function dashboardStatus(turn:Turn,selection:ExcelSelection|null,editing:boolean,pending:boolean,stopping:boolean):{phase:DashboardPhase;message:string}|null {
  const boards=turn.tools.filter(t=>t.kind==='build_live_dashboard'||t.kind==='polish_dashboard')
  if (!boards.length) return null
  const build=boards.filter(t=>t.kind==='build_live_dashboard').at(-1)
  if(turn.state==='running') {
    if (stopping) return {phase:'waiting',message:tr('正在停止，请先不要操作看板。','Stopping. Please leave the dashboard unchanged.')}
    if (pending) return {phase:'waiting',message:tr('等待你的选择，请先不要切换筛选。','Waiting for your choice. Keep filters unchanged.')}
    if (editing) return {phase:'waiting',message:tr('Excel 正在编辑或忙碌。请退出编辑，等待本轮收尾。','Excel is busy. Finish editing and wait for this turn to end.')}
    if (boards.some(t=>t.state==='running')) return {phase:'working',message:tr('正在处理看板，请暂时不要筛选或编辑。','Updating dashboard. Wait before editing or filtering.')}
    return {phase:'working',message:tr('正在收尾，请等待本轮结束后再筛选。','Finishing up. Wait for this turn to end before filtering.')}
  }
  if (turn.state!=='done' || turn.tools.some(t=>t.state!=='done') ||
    boards.some(t=> !t.dashboard?.ok || t.dashboard.warnings.length)) {
    return {phase:'review',message:turn.state==='done'?tr('本轮写入已结束，仍有待核对项。','Writes finished. Some items still need review.'):tr('本轮已中断，请核对实际写入结果。','Turn interrupted. Check the changes in Excel.')}
  }
  if (!build) return null
  if (editing) return {phase:'waiting',message:tr('本轮已结束，请先退出 Excel 编辑状态。','Turn finished. Exit Excel edit mode first.')}
  if (!selection || !turn.workbookKey || turn.workbookKey!==workbookKey(selection) || build.dashboard?.workbook!==selection.workbook)
    return {phase:'waiting',message:tr('本轮已结束，请先核对目标工作簿。','Turn finished. Check the target workbook first.')}
  return {phase:'ready',message:tr('可以开始筛选 · ','Ready to filter · ')+build.dashboard.sheet}
}
