import { tr } from './i18n'

export interface PermissionPolicy {
  autoMode:boolean
  regularExcel:boolean
  always:string[]
  session:string[]
  effectiveMode:string
  model:string
  cliVersion:string
  reason:string
}
export type PermissionChanges = Pick<PermissionPolicy,'autoMode'|'regularExcel'|'always'|'session'>
export type ApprovalScope = 'once'|'session'|'always'

// A CLI flag is a request. Only report Auto as active when the host has
// confirmed the runtime mode. A model name alone cannot establish eligibility.
export function describeMode(policy:PermissionPolicy|null) {
  const mode = policy?.effectiveMode
  if (!mode || mode==='unknown') return {label:tr('模式待确认','Pending'),detail:tr('等待 Claude Code 返回实际权限模式。','Waiting for Claude Code to confirm the permission mode.')}
  switch (mode) {
    case 'auto': return {label:'Auto',detail:tr('Auto Mode 已生效','Auto Mode is active')}
    case 'default': return {label:tr('默认模式','Default'),detail:tr('默认权限模式（default）','Default permissions (default)')}
    case 'acceptEdits': return {label:tr('接受编辑','Accept edits'),detail:tr('接受编辑（acceptEdits）','Accept edits (acceptEdits)')}
    case 'plan': return {label:tr('计划模式','Plan'),detail:tr('计划模式（plan）','Plan mode (plan)')}
    case 'dontAsk': return {label:tr('拒绝未授权','Deny unapproved'),detail:tr('拒绝未授权操作（dontAsk）','Deny unapproved actions (dontAsk)')}
    case 'bypassPermissions': return {label:tr('权限已跳过','Bypassed'),detail:tr('Claude Code 跳过权限检查（bypassPermissions）','Claude Code skips permission checks (bypassPermissions)')}
    default: return {label:tr('其他模式','Other'),detail:mode}
  }
}
