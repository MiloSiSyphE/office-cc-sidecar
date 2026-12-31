import { tr } from '../i18n'
import { author, version } from '../../package.json'

export function AppCredit() {
  return <small className="app-credit">
    <span className="app-version"><span>Excel CC Sidecar </span>v{version}</span>
    <span className="app-author">{tr('作者','By')} <strong translate="no">{author}</strong></span>
  </small>
}
