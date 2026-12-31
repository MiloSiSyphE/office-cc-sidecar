import { setLocale, useLocale } from '../i18n'

export function LanguageToggle() {
  const chinese=useLocale()==='zh-CN'
  const label=chinese ? 'Switch to English' : '切换为中文'
  return <button type="button" className="language-toggle" title={label} aria-label={label}
    lang={chinese ? 'en' : 'zh-CN'} onClick={()=>setLocale(chinese ? 'en' : 'zh-CN')}>
    {chinese ? 'EN' : '中文'}
  </button>
}
