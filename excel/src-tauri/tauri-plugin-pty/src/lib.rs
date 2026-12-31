//! Native-only adaptation of Tnze/tauri-plugin-pty 0.3.1 (MIT, see LICENSE).
//! The webview cannot specify a program or launch arguments. A single managed
//! ConPTY has a job guard, a blocking reader, and an ordered output channel.
mod stream;
pub use portable_pty::CommandBuilder;
use portable_pty::{native_pty_system, ChildKiller, PtyPair, PtySize};
use std::{
    io::Write,
    sync::{
        atomic::{AtomicU32, Ordering},
        Arc, Mutex,
    },
    thread,
};
use tauri::{
    ipc::Channel,
    plugin::{Builder, TauriPlugin},
    Manager, Runtime,
};

#[derive(serde::Serialize)]
#[serde(tag = "event", rename_all = "lowercase")]
pub enum Output {
    Data { data: Vec<u8> },
    Exit { code: Option<u32> },
}

#[derive(Default, Clone)]
pub struct Terminal(Arc<Mutex<Option<Session>>>);
struct Session {
    id: u32,
    killer: Box<dyn ChildKiller + Send + Sync>,
    _guard: Box<dyn Send>,
    writer: Arc<Mutex<Box<dyn Write + Send>>>,
    pair: PtyPair,
}
fn size(cols: u16, rows: u16) -> PtySize {
    PtySize {
        cols: cols.clamp(2, 1000),
        rows: rows.clamp(1, 500),
        pixel_width: 0,
        pixel_height: 0,
    }
}
fn err(e: impl std::fmt::Display) -> String {
    e.to_string()
}

impl Terminal {
    pub fn spawn<G: Send + 'static>(
        &self,
        cmd: CommandBuilder,
        cols: u16,
        rows: u16,
        output: Channel<Output>,
        bind: impl FnOnce(u32) -> Result<G, String>,
    ) -> Result<u32, String> {
        static NEXT: AtomicU32 = AtomicU32::new(1);
        self.close();
        let mut slot = self.0.lock().map_err(err)?;
        if slot.is_some() {
            return Err("A session is already running".into());
        }
        let pair = native_pty_system().openpty(size(cols, rows)).map_err(err)?;
        let writer = Arc::new(Mutex::new(pair.master.take_writer().map_err(err)?));
        let reader = pair.master.try_clone_reader().map_err(err)?;
        let response = Arc::downgrade(&writer);
        let stream = output.clone();
        // Read before spawning. Console initialization may itself be waiting
        // on a cursor response, before the webview knows the session id.
        let pump = thread::Builder::new()
            .name("conpty-output".into())
            .spawn(move || {
                stream::pump(
                    reader,
                    |reply| {
                        response.upgrade().is_some_and(|out| {
                            out.lock().is_ok_and(|mut w| w.write_all(reply).is_ok())
                        })
                    },
                    |data| stream.send(Output::Data { data }).is_ok(),
                );
            })
            .map_err(err)?;
        let mut child = pair.slave.spawn_command(cmd).map_err(err)?;
        let guard = match child
            .process_id()
            .ok_or_else(|| "Missing process id".to_string())
            .and_then(bind)
        {
            Ok(g) => g,
            Err(e) => {
                let _ = child.kill();
                let _ = child.wait();
                return Err(e);
            }
        };
        let id = NEXT.fetch_add(1, Ordering::Relaxed);
        *slot = Some(Session {
            id,
            killer: child.clone_killer(),
            _guard: Box::new(guard),
            writer,
            pair,
        });
        let active = Arc::downgrade(&self.0);
        thread::spawn(move || {
            let code = child.wait().ok().map(|s| s.exit_code());
            if let Some(active) = active.upgrade() {
                let old = {
                    let mut slot = active.lock().unwrap_or_else(|e| e.into_inner());
                    if slot.as_ref().is_some_and(|s| s.id == id) {
                        slot.take()
                    } else {
                        None
                    }
                };
                // Closing the master unblocks the final read on Windows.
                drop(old);
            }
            let _ = pump.join();
            let _ = output.send(Output::Exit { code });
        });
        Ok(id)
    }
    fn access<T>(
        &self,
        id: u32,
        op: impl FnOnce(&mut Session) -> Result<T, String>,
    ) -> Result<T, String> {
        let mut slot = self.0.lock().map_err(err)?;
        op(slot
            .as_mut()
            .filter(|s| s.id == id)
            .ok_or("Claude Code 会话已结束")?)
    }
    pub fn write(&self, id: u32, data: String) -> Result<(), String> {
        let writer = self.access(id, |s| Ok(s.writer.clone()))?;
        let mut w = writer.lock().map_err(err)?;
        w.write_all(data.as_bytes()).map_err(err)
    }
    pub fn resize(&self, id: u32, cols: u16, rows: u16) -> Result<(), String> {
        self.access(id, |s| s.pair.master.resize(size(cols, rows)).map_err(err))
    }
    pub fn stop(&self, id: u32) {
        let old = {
            let mut slot = self.0.lock().unwrap_or_else(|e| e.into_inner());
            if slot.as_ref().is_some_and(|s| s.id == id) {
                slot.take()
            } else {
                None
            }
        };
        if let Some(mut session) = old {
            let _ = session.killer.kill();
        }
    }
    pub fn close(&self) {
        let old = self.0.lock().unwrap_or_else(|e| e.into_inner()).take();
        if let Some(mut session) = old {
            let _ = session.killer.kill();
        }
    }
}
pub fn init<R: Runtime>() -> TauriPlugin<R> {
    Builder::new("pty")
        .setup(|app, _| {
            app.manage(Terminal::default());
            Ok(())
        })
        .build()
}
