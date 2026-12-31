import { useEffect, useImperativeHandle, useRef, useState, type Ref } from 'react'
import { Channel, invoke, isTauri } from '@tauri-apps/api/core'
import { FitAddon } from '@xterm/addon-fit'
import { Terminal } from '@xterm/xterm'
import { Copy, MessageSquare, RefreshCw, Terminal as TerminalIcon } from 'lucide-react'
import { TerminalInput } from '../terminal-input'

type PtyEvent = { event: 'data'; data: number[] } | { event: 'exit'; code: number | null }
export interface TerminalHandle {
  attach: (reference: string) => void
  focus: () => void
}

interface Props {
  chat: () => void
  ref: Ref<TerminalHandle>
  bindingId: string
  onReady: (ready: boolean) => void
  notify: (message: string) => void
}

export function TerminalPane({ ref, bindingId, onReady, notify, chat }: Props) {
  const mount = useRef<HTMLDivElement>(null)
  const current = useRef<(TerminalHandle & { copy: () => void }) | null>(null)
  const [run, setRun] = useState(0)
  const [phase, setPhase] = useState<'starting' | 'running' | 'closed'>('starting')
  const [message, setMessage] = useState('')
  const [canCopy, setCanCopy] = useState(false)
  useImperativeHandle(ref, () => ({
    focus: () => current.current?.focus(),
    attach: text => current.current?.attach(text),
  }), [])

  useEffect(() => {
    const host = mount.current!
    let dead = false
    let closed = false
    let id: number | undefined
    let pending = Promise.resolve()
    let frame = 0
    const input = new TerminalInput()
    setPhase('starting')
    setMessage('')
    setCanCopy(false)
    onReady(false)

    const term = new Terminal({
      fontFamily: '"Cascadia Mono", Consolas, "Microsoft YaHei UI", monospace',
      fontSize: 13,
      lineHeight: 1.2,
      cursorStyle: 'bar',
      cursorBlink: true,
      scrollback: 4000,
      windowsPty: { backend: 'conpty' },
      theme: {
        background: '#15191e', foreground: '#e3e7eb', cursor: '#a7bdff',
        selectionBackground: '#354b70', green: '#74d2a5', cyan: '#85d1eb',
        blue: '#8baff4', yellow: '#edc07f', red: '#f48f86',
      },
    })
    const fit = new FitAddon()
    term.loadAddon(fit)
    term.open(host)
    fit.fit()
    const size = () => ({ cols: term.cols, rows: term.rows })
    function finish(reason: string) {
      if (dead || closed) return
      closed = true
      setPhase('closed')
      setMessage(reason)
      onReady(false)
    }

    // Serialize keystrokes across async IPC. A failed write cancels the queue,
    // including any pending Enter, instead of submitting a partial instruction.
    function write(parts: string[]) {
      pending = pending.then(async () => {
        for (let index = 0; index < parts.length; index++) {
          if (index) await new Promise(resolve => setTimeout(resolve, 60))
          if (dead || closed || id === undefined) return
          await invoke('pty_write', { id, data: parts[index] })
        }
      }).catch(error => finish('输入失败 · ' + String(error)))
    }

    const controls = {
      focus() { term.focus() },
      attach(text: string) {
        if (closed || id === undefined) return
        write([input.attach(text, term.modes.bracketedPasteMode)])
        term.focus()
      },
      async copy() {
        try {
          await navigator.clipboard.writeText(term.getSelection())
          term.clearSelection()
          term.focus()
        } catch {
          notify('无法访问剪贴板，请选中文字后使用 Ctrl+C。')
        }
      },
    }
    current.current = controls
    term.attachCustomKeyEventHandler(e => {
      if (e.ctrlKey && e.code === 'KeyC' && term.hasSelection()) {
        if (e.type === 'keydown') void controls.copy()
        e.preventDefault()
        return false
      }
      return true
    })
    term.onSelectionChange(() => setCanCopy(term.hasSelection()))
    term.onData(data => write([data]))
    function resize({ cols, rows }: { cols: number; rows: number }) {
      if (id === undefined || closed || dead) return
      void invoke('pty_resize', { id, cols, rows }).catch(error => {
        if (!closed && !dead) notify('终端尺寸同步失败 · ' + String(error))
      })
    }
    term.onResize(resize)
    const observer = new ResizeObserver(() => {
      cancelAnimationFrame(frame)
      frame = requestAnimationFrame(() => {
        if (!dead && host.clientWidth && host.clientHeight) fit.fit()
      })
    })
    observer.observe(host)

    async function start() {
      if (!isTauri()) {
        finish('请在 Windows 桌面应用中启动本地终端。')
        return
      }
      const output = new Channel<PtyEvent>(packet => {
        if (dead || closed) return
        if (packet.event === 'data') {
          // xterm's byte writer buffers UTF-8 sequences split across reads.
          term.write(new Uint8Array(packet.data))
        } else {
          finish('Claude Code 已退出' + (packet.code === null ? '' : ' · ' + packet.code))
        }
      })
      const initial = size()
      id = await invoke<number>('pty_start', { ...initial, bindingId, output })
      if (dead || closed) {
        void invoke('pty_stop', { id }).catch(() => {})
        return
      }
      // Don't hold xterm's queued terminal replies behind a native resize.
      if (term.cols !== initial.cols || term.rows !== initial.rows) resize(size())
      setPhase('running')
      onReady(true)
      term.focus()
    }
    // ConPTY can send a cursor-position query via the channel before the
    // start command returns its session id. Queue xterm's reply behind it.
    pending = start().catch(error => finish('无法启动 Claude Code · ' + String(error)))
    return () => {
      dead = true
      observer.disconnect()
      cancelAnimationFrame(frame)
      current.current = null
      term.dispose()
      if (id !== undefined) void invoke('pty_stop', { id }).catch(() => {})
    }
  }, [run, onReady, notify, bindingId])

  return (
    <section className="terminal-pane flex min-h-0 flex-1 flex-col" aria-label="Claude Code 终端">
      <div className="terminal-heading flex h-10 shrink-0 items-center gap-2 px-3">
        <TerminalIcon size={16} />
        <h2 className="text-[13px] font-semibold">Claude Code</h2>
        <span className="flex items-center gap-1.5 text-[11px]" role="status">
          <i className={'status-dot ' + phase} />
          {phase === 'running' ? '运行中' : phase === 'starting' ? '启动中' : '已断开'}
        </span>
        <button className="tool ml-auto" disabled={!canCopy} onClick={() => current.current?.copy()}
          title="复制已选文字 · Ctrl+C" aria-label="复制已选文字"><Copy size={15} /></button>
        <button className="tool" title="切换到对话" aria-label="切换到对话" onClick={chat}><MessageSquare size={15}/></button>
      </div>
      {phase === 'closed' && (
        <div className="session-message flex items-start gap-3" role="alert">
          <span className="min-w-0 flex-1 break-words">{message}</span>
          {isTauri() && (
            <button className="flex shrink-0 items-center gap-1" onClick={() => setRun(x => x + 1)}>
              <RefreshCw size={13} />重新启动
            </button>
          )}
        </div>
      )}
      <div ref={mount} className="terminal-host min-h-0 flex-1 overflow-hidden" />
    </section>
  )
}
