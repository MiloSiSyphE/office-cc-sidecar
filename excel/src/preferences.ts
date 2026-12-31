import { tr } from './i18n'

export interface ExcelPreferences {
  placement: 'smart'|'new_sheet'|'in_place'
  formulas: 'dynamic'|'ask'|'values'
  references: 'confirmed'|'follow'|'ask'
  style: 'slate'|'preserve'|'custom'
  headerColor:string
  headerTextColor:string
  headerFont:string
  headerSize:number
  headerBold:boolean
  bodyFont:string
  bodySize:number
  primaryColor:string
  refundColor:string
  netColor:string
  amountDecimals:number
  percentDecimals:number
  dateFormat:'yyyy-mm-dd'|'yyyy/mm/dd'|'yyyy-mm'|'preserve'
  autofit:boolean
  notes:string
}

export interface ExcelProfile {
  preferences:ExcelPreferences
  markdown:string
  path:string
}

export const slate = {headerTextColor:'#FFFFFF',headerColor:'#22324B',primaryColor:'#365ACB',refundColor:'#D97936',netColor:'#293550'}
export const defaultPreferences:ExcelPreferences = {
  placement:'smart',formulas:'dynamic',references:'confirmed',style:'slate', ...slate,
  headerFont:'',headerSize:11,headerBold:true,bodyFont:'',bodySize:10,
  amountDecimals:2,percentDecimals:2,dateFormat:'yyyy-mm-dd',autofit:false,notes:'',
}
export const validColor = (value:string) => /^#[0-9a-f]{6}$/i.test(value)
export const numberPattern = (amount:number,percent:number) => {
  const suffix = (decimals:number) => decimals ? '.' + '0'.repeat(decimals) : ''
  return tr('金额用 #,##0'+suffix(amount)+'，计数用 #,##0，按小数存储的比例用 0'+suffix(percent)+'%。',
    'Use #,##0'+suffix(amount)+' for amounts, #,##0 for counts, and 0'+suffix(percent)+'% for ratios stored as decimals.')
}

// Numeric and date suggestions are independent of the palette. When a sample
// enables custom styling, start from the effective defaults, never stale edits.
export function applySample(current:ExcelPreferences,sample:Partial<ExcelPreferences>):ExcelPreferences {
  const result={...current}
  const visualFields = ['headerColor','headerTextColor','headerFont','headerSize','headerBold','bodyFont','bodySize',
    'primaryColor','refundColor','netColor'] as const
  if (visualFields.some(key=>sample[key]!=null)){
    const source = current.style==='custom' ? current : defaultPreferences
    for(const key of visualFields) Object.assign(result,{[key]:sample[key] ?? source[key]})
    result.style='custom'
  }
  return {...result, amountDecimals:sample.amountDecimals ?? current.amountDecimals,
    percentDecimals:sample.percentDecimals ?? current.percentDecimals,dateFormat:sample.dateFormat ?? current.dateFormat}
}
