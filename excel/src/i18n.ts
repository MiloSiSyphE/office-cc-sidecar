import { useSyncExternalStore } from 'react'
import { englishSystemMessage } from './system-messages'

export type Locale = 'zh-CN' | 'en'
export const languageKey = 'excel-live-sidecar.language'
export function readLocale():Locale {
  // The initial language is independent of the OS, region and Excel locale.
  try { return localStorage.getItem(languageKey) === 'en' ? 'en' : 'zh-CN' }
  catch { return 'zh-CN' }
}

let current:Locale = readLocale()
const listeners = new Set<()=>void>()
function subscribe(callback:()=>void) {
  listeners.add(callback)
  return () => { listeners.delete(callback) }
}
export function locale():Locale { return current }
export function useLocale():Locale { return useSyncExternalStore(subscribe,locale,locale) }
export function setLocale(value:Locale) {
  current = value === 'en' ? 'en' : 'zh-CN'
  if (typeof document !== 'undefined') document.documentElement.lang=current
  try { localStorage.setItem(languageKey,current) } catch { /* keep the in-memory choice */ }
  listeners.forEach(notify=>notify())
}
if (typeof document !== 'undefined') document.documentElement.lang=current

export function tr(zh:string,en:string):string { return current==='en' ? en : zh }
// Only app-owned notices go here. Never pass a worksheet name, cell,
// chat message, user preference, or a model answer through this function.
export function systemText(value:string):string {
  return current==='en' && value ? englishSystemMessage(value) : value
}
