import { tr } from '../i18n'
import { author, version } from '../../package.json'

export function AppCredit() {
  return <small className="app-credit">
    <span>Excel Live Sidecar v{version}</span>
    <span>{tr('作者','Author')} {author}</span>
  </small>
}
