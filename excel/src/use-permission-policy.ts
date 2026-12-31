import { useCallback, useEffect, useRef, useState } from 'react'
import { isTauri, invoke } from '@tauri-apps/api/core'
import { listen } from '@tauri-apps/api/event'
import type { PermissionPolicy, PermissionChanges } from './permission-policy'

export function usePermissionPolicy() {
  const [policy,setPolicy] = useState<PermissionPolicy|null>(null)
  const [error,setError] = useState('')
  const revision = useRef(0)
  const refresh = useCallback(async()=>{
    const seq = ++revision.current
    setError('')
    try {
      const data = await invoke<PermissionPolicy>('get_permission_policy')
      if (seq===revision.current) setPolicy(data)
    } catch (e) {
      if (seq===revision.current) setError(String(e))
    }
  },[])
  useEffect(()=>{
    if (!isTauri()) return
    let active = true
    const listener = listen<PermissionPolicy>('permission_status',({payload})=>{
      if (!active) return
      revision.current++
      setError('')
      setPolicy(payload)
    })
    void listener.then(()=>{ if (active) void refresh() }).catch(e=>{ if (active) setError(String(e)) })
    return ()=>{
      active=false
      revision.current++
      void listener.then(off=>off()).catch(()=>{})
    }
  },[refresh])
  async function save(fields:PermissionChanges) {
    const seq = ++revision.current
    const result = await invoke<PermissionPolicy>('save_permission_policy',fields)
    if (seq===revision.current) setPolicy(result)
    else await refresh()
  }
  return {policy,error,refresh,save}
}
export type PolicyState = ReturnType<typeof usePermissionPolicy>
