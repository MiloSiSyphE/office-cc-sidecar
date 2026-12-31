import { afterEach, describe, expect, it, vi } from 'vitest'
import { languageKey, locale, readLocale, setLocale, systemText, tr } from './i18n'

afterEach(() => { vi.unstubAllGlobals();setLocale('zh-CN') })
describe('interface language',()=>{
  it('starts in Chinese, even with an English OS or invalid preferences',()=>{
    vi.stubGlobal('navigator',{language:'en-US'})
    for(const saved of [null,'','natural','ja-JP','zh-CN']){
      vi.stubGlobal('localStorage',{getItem:()=>saved})
      expect(readLocale()).toBe('zh-CN')
    }
  })
  it('remembers both choices and sets the document language immediately',()=>{
    const data=new Map<string,string>()
    vi.stubGlobal('localStorage',{getItem:(k:string)=>data.get(k),setItem:(k:string,v:string)=>data.set(k,v)})
    vi.stubGlobal('document',{documentElement:{lang:''}})
    for (const lang of ['en','zh-CN'] as const) {
      setLocale(lang)
      expect(document.documentElement.lang).toBe(lang)
      expect(readLocale()).toBe(lang)
      expect(data.get(languageKey)).toBe(lang)
      expect(tr('导出日志','Export log')).toBe(lang==='en'?'Export log':'导出日志')
    }
  })
  it('stays usable without WebView storage',()=>{
    vi.stubGlobal('localStorage',{getItem(){throw Error()},setItem(){throw Error()}})
    expect(readLocale()).toBe('zh-CN')
    setLocale('en')
    expect(locale()).toBe('en')
  })
  it('keeps error codes and literal workbook and sheet text',()=>{
    const message='Excel 已打开，但固定失败。注册工作簿身份失败（register · 0x80070057）。'
    expect(systemText(message)).toBe(message)
    setLocale('en')
    expect(systemText(message)).toContain('Workbook registration failed (register · 0x80070057)')
    expect(systemText('正在检查 销售数据')).toBe('Checking 销售数据')
    for(const raw of ['💬','工作簿.xlsx','toString','__proto__','来自 Excel 0x800A03EC']) expect(systemText(raw)).toBe(raw)
  })
})
