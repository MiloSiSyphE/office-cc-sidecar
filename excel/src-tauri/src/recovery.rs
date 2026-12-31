//! Stage the recovery owner and chat fork before replacing the live frame. All checkpoints and target
//! paths are host-derived. No file path / Claude session ID is accepted by IPC.
use super::{
    bridge_manager,
    chat::Chat,
    execution_log::{self, failure, record},
    import,
    rewind::{History, Plan},
    Binding, Host,
};
use serde_json::{json, Value};
use std::{
    fs,
    os::windows::process::CommandExt,
    path::{Path, PathBuf},
    process::{Command, Stdio},
    sync::{mpsc, Arc, Mutex},
    time::{Duration, Instant},
};
use tauri::{ipc::Channel, AppHandle, Manager, State};
use windows::Win32::System::Threading::CREATE_NO_WINDOW;

#[derive(Default)]
pub(super) struct Chats {
    live: Mutex<Chat>,
    pub history: Arc<Mutex<History>>,
    pub gate: Mutex<()>,
}
impl Chats {
    pub fn current(&self) -> Chat {
        self.live.lock().unwrap_or_else(|e| e.into_inner()).clone()
    }
    pub fn idle(&self) -> Result<(), String> {
        if self.history.lock().map_err(|e| e.to_string())?.busy() {
            return Err("请先等待本轮结束。".into());
        }
        Ok(())
    }
    fn plan(&self, id: u32, host: &Host) -> Result<Plan, String> {
        let st = host.events.snapshot();
        let current = Some(st.session(id)?.name.as_str());
        self.history
            .lock()
            .map_err(|e| e.to_string())?
            .plan(id, st.target, current)
    }
}
pub(super) fn observe(history: &Mutex<History>, id: u32, packet: &Value) {
    execution_log::chat(id, packet);
    let result = history
        .lock()
        .unwrap_or_else(|e| e.into_inner())
        .observe(id, packet);
    if let Some((key, ops)) = result {
        match ops {
            Ok(records) => execution_log::journal(id, key, records),
            Err(e) => failure("com.journal_error", &e),
        }
    }
}

#[tauri::command]
pub(super) fn rewind_preview(
    host: State<Host>,
    chat: State<Chats>,
    id: u32,
) -> Result<Value, String> {
    let _lock = chat.gate.try_lock().map_err(|_| "会话切换中。")?;
    chat.plan(id, &host)
        .map(|p| p.preview)
        .inspect_err(|e| failure("rewind.preview_failed", e))
}

// Preserve any manual changes since the last COM operation. This backup
// belongs to the user, not the temporary journal directory.
fn safety(
    bridge: &Path,
    workspace: &Path,
    plan: &Plan,
    binding_id: &str,
) -> Result<PathBuf, String> {
    let dir = tempfile::Builder::new()
        .prefix("safety-")
        .tempdir_in(workspace)
        .map_err(|e| e.to_string())?;
    let pin = dir.path().join("window.txt");
    let name = plan.name.as_deref().unwrap_or_default();
    if name.chars().any(char::is_control) {
        return Err("工作簿名无效。".into());
    }
    fs::write(&pin, format!("{}\n{name}", plan.hwnd)).map_err(|e| e.to_string())?;
    let mut cmd = Command::new(bridge);
    if let Some(binding) = &plan.binding {
        cmd.env("EXCEL_SIDECAR_CHECKPOINT_TURN", binding);
    } else {
        cmd.env_remove("EXCEL_SIDECAR_CHECKPOINT_TURN");
    }
    let mut child = cmd
        .creation_flags(CREATE_NO_WINDOW.0)
        .current_dir(workspace)
        .env("EXCEL_SIDECAR_HWND_FILE", &pin)
        .env("EXCEL_SIDECAR_BINDING_ID", binding_id)
        .arg("--checkpoint")
        .arg(dir.path().join("current"))
        .stdin(Stdio::null())
        .stdout(Stdio::piped())
        .stderr(Stdio::null())
        .spawn()
        .map_err(|e| e.to_string())?;
    let deadline = Instant::now() + Duration::from_secs(90);
    while child.try_wait().map_err(|e| e.to_string())?.is_none() {
        if Instant::now() > deadline {
            let _ = child.kill();
            let _ = child.wait();
            return Err("保存回退前副本超时，请检查 Excel 对话框。".into());
        }
        std::thread::sleep(Duration::from_millis(45));
    }
    let output = child.wait_with_output().map_err(|e| e.to_string())?;
    let raw = String::from_utf8_lossy(&output.stdout);
    let packet: Value = serde_json::from_str(raw.trim_start_matches('\u{feff}').trim())
        .map_err(|_| "未收到有效的安全副本凭据，已停止回退。")?;
    if let Some(e) = packet["error"].as_str() {
        return Err(e.into());
    }
    let path = PathBuf::from(packet["path"].as_str().ok_or("未生成安全副本。")?);
    if !output.status.success()
        || !path.is_file()
        || path.file_stem() != Some("current".as_ref())
        || path.canonicalize().map_err(|e| e.to_string())?.parent()
            != Some(
                dir.path()
                    .canonicalize()
                    .map_err(|e| e.to_string())?
                    .as_path(),
            )
    {
        return Err("安全副本路径验证失败。".into());
    }
    let _ = fs::remove_file(pin);
    let _ = dir.keep();
    Ok(path)
}

struct Candidate(Chat);
impl Drop for Candidate {
    fn drop(&mut self) {
        self.0.close();
    }
}

fn perform(app: &AppHandle, id: u32, key: u64, output: Channel<Value>) -> Result<Value, String> {
    let host = app.state::<Host>();
    let chats = app.state::<Chats>();
    let imports = app.state::<import::Imports>();
    let _guard = chats.gate.try_lock().map_err(|_| "会话切换中。")?;
    let _busy = imports.busy.try_lock().map_err(|_| "工作簿切换中。")?;
    let plan = chats.plan(id, &host)?;
    if plan.key != key {
        return Err("该预览已过期，请重新查看回退范围。".into());
    }
    let original = host.events.snapshot().session(id)?.clone();
    let (backup, owner) = if let Some(source) = &plan.snapshot {
        let (bridge, cwd) = host.access(|s| Ok((s.launch.bridge.clone(), s.launch.cwd.clone())))?;
        let saved = safety(&bridge, &cwd, &plan, &original.binding_id)?;
        record("rewind.safety_copy", json!({"turnId":key}));
        let owner = import::win::restore(source, plan.name.as_deref(), &cwd, &bridge)
            .map_err(|e| format!("{e} 当前版本另有备份，位于 {}", saved.display()))?;
        (Some(saved), Some(owner))
    } else {
        (None, None)
    };
    let restored = owner.as_ref().map(|o| o.packet["path"].clone());
    let (new_id, report) =
        fork_and_commit(app, id, &plan, &original, owner, output).map_err(|e| {
            match (&restored, &backup) {
                (Some(path), Some(saved)) => format!(
                    "{e} 未切换固定目标。恢复副本位于 {}，当前版本备份位于 {}",
                    path.as_str().unwrap_or_default(),
                    saved.display()
                ),
                _ => e,
            }
        })?;
    Ok(json!({
        "id": new_id, "workbookRestored": restored.is_some(),
        "backupPath": backup, "restoredPath": restored,
        "report": report, "status": host.events.snapshot()
    }))
}

fn fork_and_commit(
    app: &AppHandle,
    id: u32,
    plan: &Plan,
    original: &Binding,
    owner: Option<import::Owner>,
    output: Channel<Value>,
) -> Result<(u32, Option<Value>), String> {
    let host = app.state::<Host>();
    let chats = app.state::<Chats>();
    let key = plan.key;
    let mut book = original.rewind_target(owner.as_ref().map(|o| &o.packet))?;
    // The MCP server binds to the ID in its launch environment. Changing
    // just the window file after starting Claude would leave the old ID.
    let previous = if owner.is_none() {
        chats.current().policy()
    } else {
        None
    };
    let (mut cmd, paths) = host.access(|s| {
        let paths = s.launch.channel(&book)?;
        Ok((s.launch.chat_command(previous, &paths.config)?, paths))
    })?;
    plan.args(&mut cmd.0);
    let mut staged = Candidate(Chat::default());
    let hist = chats.history.clone();
    let (ready, rx) = mpsc::channel();
    let ui = app.clone();
    let new_id = staged.0.start(
        cmd,
        paths.target,
        move |session, packet| {
            let data = &packet["data"];
            if data["type"] == "control_response" && data["response"]["request_id"] == "initialize"
            {
                let _ = ready.send(data["response"]["subtype"] == "success");
            } else if packet["event"] == "exit"
                || (data["type"] == "result" && data["is_error"] == true)
            {
                let _ = ready.send(false);
            }
            if packet["permissionStatus"].is_object()
                && ui.state::<Chats>().current().alive(session)
            {
                super::report_mode(&ui, &packet["permissionStatus"]);
            }
            observe(&hist, session, &packet);
            if packet["event"] == "exit" {
                ui.state::<Host>().events.update(|s| {
                    if let Some(b) = &mut s.binding {
                        b.end_session(session);
                    }
                });
            }
            output.send(packet).is_ok()
        },
        bridge_manager::process_guard,
    )?;
    if rx.recv_timeout(Duration::from_secs(30)) != Ok(true) {
        return Err(
            "Claude Code 未能恢复到上轮之前，请检查版本和本机会话记录。当前会话保留。".into(),
        );
    }
    if owner.is_none() {
        staged.0.inherit_references(new_id, &chats.current())?;
    }
    record(
        "rewind.fork_ready",
        json!({"id":new_id,"turnId":key,"bindingId":book.binding_id}),
    );
    book.session = Some(new_id);
    let replacement = owner
        .as_ref()
        .map(|o| import::identity(&o.packet).map(|(hwnd, _)| (hwnd, book.name.clone())))
        .transpose()?;
    // Up to this point the previous chat, owner, journal and watcher are
    // untouched. Discarding a failed candidate closes only its own process.
    let commit = || {
        let current = host.events.snapshot();
        current.require(&original.binding_id)?;
        current.session(id)?;
        if current.target != plan.hwnd || !staged.0.alive(new_id) {
            return Err("回退会话中断或固定目标已变化，请重新检查。".into());
        }
        let mut turns = host.turns.lock().map_err(|e| e.to_string())?;
        chats
            .history
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .commit(plan, new_id, replacement);
        *turns = paths.turns;
        std::mem::swap(
            &mut *chats.live.lock().unwrap_or_else(|e| e.into_inner()),
            &mut staged.0,
        );
        Ok(())
    };
    let report = if let Some(owner) = owner {
        let report = super::install_owner(app, owner, book, commit)?;
        record(
            "rewind.rebound",
            json!({"id":new_id,"turnId":key,"bindingId":report["bindingId"]}),
        );
        Some(report)
    } else {
        commit()?;
        host.events.update(|s| s.binding = Some(book));
        None
    };
    if let Some(p) = chats.current().policy() {
        super::report_mode(app, &p.report());
    }
    Ok((new_id, report))
}

#[tauri::command]
pub(super) async fn chat_rewind(
    app: AppHandle,
    id: u32,
    turn_id: u64,
    output: Channel<Value>,
) -> Result<Value, String> {
    tauri::async_runtime::spawn_blocking(move || {
        record("rewind.started", json!({"id":id,"turnId":turn_id}));
        let start = Instant::now();
        let result = perform(&app, id, turn_id, output);
        record(
            "rewind.finished",
            json!({"ok":result.is_ok(),"turnId":turn_id,"durationMs":start.elapsed().as_millis()}),
        );
        result.inspect_err(|e| failure("rewind.failed", e))
    })
    .await
    .map_err(|e| e.to_string())?
}
