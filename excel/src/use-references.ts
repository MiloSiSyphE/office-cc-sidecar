import { tr, systemText, locale } from './i18n'
import { useCallback, useEffect, useLayoutEffect, useRef, useState, type RefObject } from 'react'
import { invoke } from '@tauri-apps/api/core'
import { appendReferences, busy, changed, keyOf, replaceReference, valid, type Pinned, type RefStatus } from './references'
import { excelBusy, type Binding, type ExcelSelection } from './selection'
import { belongsTo } from './binding'
import { previewChanges, type CheckedReference, type LivePreview } from './reference-preview'

type Options = {
  id:RefObject<number|null>
  binding:Binding
  editing:boolean
  selection:ExcelSelection|null
  pause:boolean
  authenticate:(selection:ExcelSelection)=>Promise<boolean>
  notify:(message:string)=>void
}
type PinInfo={addedAt:number;status:RefStatus;live?:LivePreview}
type Probe={session:number;token:number;result:Promise<Pinned[]|null>}

export function useReferences({id,binding,editing,selection,pause,authenticate,notify}:Options) {
  const [rows,writeRows]=useState<Pinned[]>([])
  const [details,setDetails]=useState<Map<string,PinInfo>>(new Map())
  const [focus,setFocus]=useState<{key:string}|null>(null)
  const [tick,refresh]=useState(0)
  const sequence=useRef(0)
  const probing=useRef<Probe|null>(null)
  const changing=useRef(false)
  const cursor=selection ? JSON.stringify([keyOf(selection),selection.preview]) : ''
  const setRows=useCallback((next:Pinned[])=>{
    ++sequence.current
    writeRows(next)
    const now=Date.now()
    setDetails(prev=>new Map(next.map(row=>{
      const key=keyOf(row.selection)
      return [key,prev.get(key) ?? {addedAt:now,status:valid}]
    })))
  },[])
  useLayoutEffect(()=>{
    // Invalidate late probe responses on replacement, busy or disconnect.
    ++sequence.current
    return ()=>{++sequence.current}
  },[rows,binding.bindingId,binding.valid,editing])
  const info=rows.map(({selection:s})=>details.get(keyOf(s)))
  const statuses=rows.map(({selection:s},i)=>{
    const status=!belongsTo(s,binding) ? changed : editing ? busy : info[i]?.status ?? valid
    return status.reason ? {...status,reason:systemText(status.reason)} : status
  })
  const blocked=statuses.find(s=>s.state!=='valid')
  const verify=useCallback(async(preflight=false):Promise<Pinned[]|null>=>{
    if (id.current===null || !binding.valid || editing) return null
    if (!rows.length) return []
    const session=id.current,token=sequence.current
    const selected=rows.map(r=>r.selection)
    if (!selected.every(s=>belongsTo(s,binding))) return null
    // Do not overlap COM probes. On Send, always take a new reading, even
    // when an earlier background refresh is still completing.
    while (probing.current) {
      const active=probing.current
      if (!preflight && active.session===session && active.token===token) return active.result
      await active.result
      if (session!==id.current || token!==sequence.current) return null
    }
    const result=(async()=>{
      const updates=new Map<string,Omit<PinInfo,'addedAt'>>()
      const refreshed:Pinned[]=[]
      try {
        const status=await invoke<CheckedReference[]>('check_references',{id:session,selections:selected})
        if (!Array.isArray(status) || status.length!==selected.length) throw Error(tr('未收到完整的引用检查结果。','The reference check returned incomplete results.'))
        const checkedAt=Date.now()
        selected.forEach((s,i)=>{
          const key=keyOf(s), item=status[i], current=item?.selection
          if (item?.state!=='valid') {
            updates.set(key,{status:item?.state==='invalid' ? item : busy})
          } else if (!current || !belongsTo(current,binding) || key!==keyOf(current) || !Array.isArray(current.preview)) {
            updates.set(key,{status:{state:'invalid',get reason(){return tr('刷新结果与固定引用不一致，已停止发送。请复查或重新绑定。','Sending paused. The refreshed data does not match the pinned reference. Check it or choose a new location.')}}})
          } else {
            // A locale change refreshes labels without re-reading Excel or touching the cell values.
            let lang=locale(), changes=previewChanges(s,current)
            updates.set(key,{status:valid,live:{selection:current,checkedAt,get changes(){
              if (lang!==locale()) {changes=previewChanges(s,current);lang=locale()}
              return changes
            }}})
            refreshed.push({...rows[i]!,selection:current})
          }
        })
      } catch(e) {
        refreshed.length=0
        const message=String(e)
        for(const s of selected) updates.set(keyOf(s),{status:excelBusy(message) ? busy :
          {state:message.includes('引用不在本次会话') ? 'invalid':'busy',reason:message}})
      }
      if (session!==id.current || token!==sequence.current) return null
      setDetails(prev=>new Map(Array.from(prev,([key,entry])=>[key,{...entry,...updates.get(key)}])))
      return refreshed.length===rows.length ? refreshed : null
    })()
    probing.current={session,token,result}
    try {return await result}
    finally {if (probing.current?.result===result) probing.current=null}
  },[rows,binding.bindingId,binding.valid,editing,id])
  // No background scans during a turn. A busy response gets a slow retry
  // against the same binding and never triggers an implicit message send.
  useEffect(()=>{
    if (pause || editing || !binding.valid || !rows.length) return
    const timer=window.setTimeout(()=>{void verify()},380)
    return ()=>window.clearTimeout(timer)
  },[verify,pause,binding.valid,editing,rows.length,cursor,tick])
  useEffect(()=>{
    if (pause || editing || !binding.valid || !Array.from(details.values()).some(s=>s.status.state==='busy')) return
    const timer=window.setTimeout(()=>refresh(n=>n+1),1450)
    return ()=>window.clearTimeout(timer)
  },[pause,editing,binding.valid,details])

  async function attach(snapshot:ExcelSelection,replace?:number) {
    if (pause || changing.current || !belongsTo(snapshot,binding)) return false
    changing.current=true
    try {
      const next=replace===undefined ? appendReferences(rows,snapshot)
        : {rows:replaceReference(rows,replace,snapshot),added:1,focus:keyOf(snapshot)}
      if (next.added) {
        const token=sequence.current
        if (!await authenticate(snapshot) || token!==sequence.current) return false
        setRows(next.rows)
      }
      setFocus({key:next.focus})
      return true
    } catch(error) {notify(systemText(String(error))); return false}
    finally {changing.current=false}
  }
  async function locate(snapshot:ExcelSelection) {
    if (id.current===null || pause || !belongsTo(snapshot,binding)) return
    const stamp=sequence.current, session=id.current
    await probing.current?.result
    if (session!==id.current || stamp!==sequence.current) return
    try {await invoke('locate_reference',{id:id.current,selection:snapshot})}
    catch(e){notify(systemText(String(e)));refresh(n=>n+1)}
  }
  return {rows,statuses,info,blocked,focus,setRows,attach,locate,verify,retry:()=>refresh(n=>n+1)}
}
export type References=ReturnType<typeof useReferences>
