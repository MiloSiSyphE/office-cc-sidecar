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
  it('translates rewind errors while retaining recovery and backup locations',()=>{
    setLocale('en')
    const paths=' Restored copy: C:/恢复/表.xlsx · Safety copy: D:/备份/current.xlsx'
    expect(systemText('未能验证恢复副本的独立身份。 未切换固定目标。恢复副本位于 C:/恢复/表.xlsx，当前版本备份位于 D:/备份/current.xlsx'))
      .toBe('Could not verify that the restored copy is a separate workbook. The pin was not changed.'+paths)
    expect(systemText('工作簿窗口已关闭。请重新选择。 恢复副本位于 C:/恢复/表.xlsx 当前版本另有备份，位于 D:/备份/current.xlsx'))
      .toBe('The workbook window was closed. Select a workbook again.'+paths)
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
