//! Import a disposable *copy* into the local Claude workspace. The copy is kept
//! for Excel and the user even if a protected document cannot be inspected.
use serde_json::Value;
use std::{
    io::{BufRead, BufReader, Write},
    path::{Path, PathBuf},
    process::{Command, Stdio},
    sync::{mpsc, Mutex},
    thread,
    time::{Duration, Instant},
};

#[derive(Default)]
pub struct Imports {
    pub busy: Mutex<()>,
    pub last: Mutex<Option<Value>>,
    pending: Mutex<Option<(String, Owner)>>,
}

fn workbook_name(path: &Path) -> Result<&str, String> {
    let name = path
        .file_name()
        .and_then(|v| v.to_str())
        .unwrap_or_default();
    let extension = path
        .extension()
        .and_then(|v| v.to_str())
        .unwrap_or_default();
    if name.starts_with("~$")
        || name.contains([':', '\0'])
        || !["xls", "xlsx", "xlsm", "xlsb"]
            .iter()
            .any(|ext| extension.eq_ignore_ascii_case(ext))
    {
        return Err(
            "请选择本机 Excel 工作簿（.xlsx、.xlsm、.xlsb 或 .xls），请勿选择临时锁文件。".into(),
        );
    }
    Ok(name)
}

fn stage(
    workspace: &Path,
    source: &Path,
    copy: impl FnOnce(&Path, &Path) -> Result<(), String>,
) -> Result<PathBuf, String> {
    let name = workbook_name(source)?;
    if !source.is_absolute() || !source.is_file() {
        return Err("找不到本机工作簿，请检查文件位置。".into());
    }
    // tempdir_in creates exclusively. Never reuse a folder for a repeated
    // import, or fall back to opening the original when copying fails.
    let folder = tempfile::Builder::new()
        .prefix("excel-")
        .tempdir_in(workspace)
        .map_err(|e| format!("无法创建本地工作目录：{e}"))?;
    let destination = folder.path().join(name);
    copy(source, &destination)?;
    let _ = folder.keep();
    Ok(destination)
}

pub fn identity(packet: &Value) -> Result<(isize, u32), String> {
    let hwnd = packet["targetHwnd"]
        .as_str()
        .and_then(|s| s.parse::<isize>().ok())
        .filter(|h| *h > 0);
    let pid = packet["excelPid"]
        .as_u64()
        .and_then(|p| u32::try_from(p).ok())
        .filter(|p| *p > 0);
    hwnd.zip(pid)
        .ok_or_else(|| "无法确认 Excel 进程或窗口，检查 Bridge 是否与主程序版本一致。".into())
}

fn report(packet: Value, copy: &Path) -> Result<Value, String> {
    if let Some(error) = packet["error"].as_str() {
        return Err(error.to_owned());
    }
    check_report(packet, copy, workbook_name(copy)?)
}
fn check_report(packet: Value, copy: &Path, expected_name: &str) -> Result<Value, String> {
    check_report_fields(&packet, copy, expected_name)?;
    Ok(packet)
}
fn check_report_fields(packet: &Value, copy: &Path, expected_name: &str) -> Result<(), String> {
    if let Some(error) = packet["error"].as_str() {
        return Err(error.into());
    }
    if packet["name"].as_str() != Some(expected_name)
        || packet["path"].as_str().map(Path::new) != Some(copy)
        || !packet["findings"].is_array()
        || !packet["partial"].is_boolean()
        || ["sheets", "formulas", "tables", "pivots", "charts", "issues"]
            .iter()
            .any(|key| !packet[*key].is_u64())
    {
        return Err("未能验证工作副本或诊断结果。".into());
    }
    identity(packet)?;
    Ok(())
}

#[cfg(test)]
fn run_bridge(mut command: Command, copy: &Path, progress: impl Fn(&str)) -> Result<Value, String> {
    command.arg("--import").arg(copy);
    inspect(command, copy, None, progress)
}

fn inspect(
    mut command: Command,
    copy: &Path,
    request: Option<&Value>,
    progress: impl Fn(&str),
) -> Result<Value, String> {
    // This process opens a user-owned Excel instance. It must never enter the
    // watch/Claude kill-on-close Jobs. Only the short-lived inspector may time out.
    let mut child = command
        .stdin(if request.is_some() {
            Stdio::piped()
        } else {
            Stdio::null()
        })
        .stdout(Stdio::piped())
        .stderr(Stdio::null())
        .spawn()
        .map_err(|e| format!("无法启动工作簿检查：{e}"))?;
    if let Some(data) = request {
        let Some(mut pipe) = child.stdin.take() else {
            let _ = child.kill();
            let _ = child.wait();
            return Err("诊断输入不可用。".into());
        };
        let wire = serde_json::json!({"path":data["path"],"excelPid":data["excelPid"]});
        if let Err(e) = writeln!(pipe, "{wire}") {
            let _ = child.kill();
            let _ = child.wait();
            return Err(format!("无法提交诊断请求：{e}"));
        }
    }
    let stdout = child.stdout.take().ok_or("诊断输出不可用。")?;
    let (tx, rx) = mpsc::channel();
    thread::spawn(move || {
        for line in BufReader::new(stdout).lines() {
            let Ok(line) = line else { break };
            let Ok(packet) = serde_json::from_str::<Value>(line.trim_start_matches('\u{feff}'))
            else {
                break;
            };
            let done = !packet["progress"].is_string();
            if tx.send(packet).is_err() || done {
                break;
            }
        }
    });
    let deadline = Instant::now() + Duration::from_secs(240);
    let result = loop {
        match rx.recv_timeout(deadline.saturating_duration_since(Instant::now())) {
            Ok(packet) => {
                if let Some(text) = packet["progress"].as_str() {
                    progress(text);
                } else {
                    if let Some(prior) = request.and_then(|v| v["name"].as_str()) {
                        break check_report(packet, copy, prior);
                    }
                    break report(packet, copy);
                }
            }
            Err(mpsc::RecvTimeoutError::Timeout) => {
                break Err("工作簿检查超时，请查看 Excel 的提示。".into())
            }
            Err(_) => break Err("工作簿检查意外结束，请检查 Excel 和 COM Bridge。".into()),
        }
    };
    // Do not wait for EOF, which could be delayed by inherited handles.
    let finish = Instant::now() + Duration::from_secs(2);
    loop {
        match child.try_wait() {
            Ok(Some(status)) if status.success() || result.is_err() => return result,
            Ok(Some(status)) => return Err(format!("工作簿检查失败（{status}）。")),
            Ok(None) if Instant::now() < finish => thread::sleep(Duration::from_millis(25)),
            _ => {
                let _ = child.kill();
                let _ = child.wait();
                return result;
            }
        }
    }
}

// Retry is a request to the same bridge STA. A path, window, or retry token
// alone must never reopen a file or upgrade an original to a disposable copy.
enum Target {
    Copy(PathBuf),
    Original(Value),
    List,
}

pub struct Owner {
    target: Target,
    pub packet: Value,
    pub child: std::process::Child,
    pub events: mpsc::Receiver<Value>,
}

const RETRY_LOST: &str = "原窗口已关闭、已更换或重试已失效。请重新选择要连接的工作簿。";
const TARGET_CHANGED: &str = "工作簿或窗口已变化，未切换固定目标。请刷新后重新选择。";

impl Owner {
    fn launch(
        mut command: Command,
        target: Target,
        progress: impl Fn(&str),
    ) -> Result<Self, String> {
        command
            .env_remove("EXCEL_SIDECAR_BINDING_ID")
            .env_remove("EXCEL_SIDECAR_HWND_FILE")
            .env_remove("EXCEL_SIDECAR_CHOSEN_PID")
            .env_remove("EXCEL_SIDECAR_CHOSEN_PATH")
            .env_remove("EXCEL_SIDECAR_RETRY");
        match &target {
            Target::Copy(path) => {
                command
                    .env("EXCEL_SIDECAR_RETRY", "1")
                    .arg("--import-anchor")
                    .arg(path);
            }
            Target::Original(c) => {
                let (hwnd, pid) = identity(c)?;
                command
                    .env("EXCEL_SIDECAR_RETRY", "1")
                    .env("EXCEL_SIDECAR_CHOSEN_PID", pid.to_string())
                    .env(
                        "EXCEL_SIDECAR_CHOSEN_PATH",
                        c["path"].as_str().ok_or("缺少文件路径。")?,
                    )
                    .arg("--anchor")
                    .arg(hwnd.to_string());
            }
            Target::List => {
                command.arg("--list-workbooks");
            }
        }
        let mut child = command
            .stdin(Stdio::piped())
            .stdout(Stdio::piped())
            .stderr(Stdio::null())
            .spawn()
            .map_err(|e| e.to_string())?;
        let out = child.stdout.take().ok_or("无法读取固定工作簿的状态。")?;
        let (tx, events) = mpsc::channel();
        thread::spawn(move || {
            for line in BufReader::new(out).lines().map_while(Result::ok) {
                let Ok(v) = serde_json::from_str(line.trim_start_matches('\u{feff}')) else {
                    break;
                };
                if tx.send(v).is_err() {
                    break;
                }
            }
        });
        Self {
            target,
            packet: Value::Null,
            child,
            events,
        }
        .receive(progress)
    }
    // Once anchored the STA only emits a terminal event. Its pipe can
    // close before the process exits, e.g. while a new Claude session starts.
    pub fn require_live(&mut self) -> Result<(), String> {
        if self.packet["event"] != "anchored" {
            return Err(self.packet["error"]
                .as_str()
                .unwrap_or(TARGET_CHANGED)
                .to_owned());
        }
        if !matches!(self.child.try_wait(), Ok(None))
            || !matches!(self.events.try_recv(), Err(mpsc::TryRecvError::Empty))
        {
            return Err(TARGET_CHANGED.into());
        }
        Ok(())
    }
    pub fn original(&self) -> Option<&Value> {
        match &self.target {
            Target::Original(c) => Some(c),
            _ => None,
        }
    }
    fn is_copy(&self) -> bool {
        matches!(self.target, Target::Copy(_))
    }
    fn same_target(msg: &Value, expected: &Value) -> bool {
        ["targetHwnd", "excelPid", "name", "path"]
            .iter()
            .all(|k| msg[*k] == expected[*k])
    }
    fn receive(mut self, progress: impl Fn(&str)) -> Result<Self, String> {
        let listing = matches!(self.target, Target::List);
        let retry = self.packet["event"] == "anchor_failed";
        let until = Instant::now() + Duration::from_secs(if listing { 30 } else { 240 });
        loop {
            let msg = self
                .events
                .recv_timeout(until.saturating_duration_since(Instant::now()))
                .map_err(|_| {
                    if retry {
                        RETRY_LOST
                    } else {
                        "无法确认 Excel 工作簿，连接已中止。"
                    }
                })?;
            let failed = msg["event"] == "anchor_failed";
            if !failed {
                if let Some(err) = msg["error"].as_str() {
                    return Err(err.into());
                }
                if let Some(stage) = msg["progress"].as_str() {
                    progress(stage);
                    continue;
                }
            }
            if !listing {
                if failed && !msg["error"].is_string() || !failed && msg["event"] != "anchored" {
                    return Err(TARGET_CHANGED.into());
                }
                identity(&msg)?;
                let name = msg["name"]
                    .as_str()
                    .filter(|s| !s.is_empty())
                    .ok_or(TARGET_CHANGED)?;
                let path = msg["path"]
                    .as_str()
                    .filter(|s| !s.is_empty())
                    .ok_or(TARGET_CHANGED)?;
                if retry && !Self::same_target(&msg, &self.packet)
                    || self.original().is_some_and(|c| !Self::same_target(&msg, c))
                {
                    return Err(TARGET_CHANGED.into());
                }
                if let Target::Copy(copy) = &self.target {
                    if Path::new(path) != copy || workbook_name(copy)? != name {
                        return Err(TARGET_CHANGED.into());
                    }
                }
                if !failed {
                    check_report_fields(&msg, Path::new(path), name)?;
                }
                crate::execution_log::anchor(&msg, self.is_copy());
            }
            self.packet = msg;
            return Ok(self);
        }
    }
    pub fn retry(mut self, progress: impl Fn(&str)) -> Result<Self, String> {
        if self.packet["event"] != "anchor_failed" || !matches!(self.child.try_wait(), Ok(None)) {
            return Err(RETRY_LOST.into());
        }
        let pipe = self.child.stdin.as_mut().ok_or(RETRY_LOST)?;
        pipe.write_all(b"retry\n")
            .and_then(|()| pipe.flush())
            .map_err(|_| RETRY_LOST)?;
        self.receive(progress)
    }
    pub fn notice(&self, token: &str) -> Value {
        let p = &self.packet;
        let (stage, code) = (
            p["stage"].as_str().unwrap_or("anchor"),
            p["hresult"].as_str().unwrap_or("未知错误"),
        );
        let error = p["error"].as_str().unwrap_or_default();
        let message = if error.starts_with("Excel 已打开，但固定失败") {
            error.to_owned()
        } else {
            format!("Excel 已打开，但固定失败（{stage} · {code}）。{error}")
        };
        serde_json::json!({"message":message,"retryId":token,
            "candidate":{"name":p["name"],"path":p["path"],"targetHwnd":p["targetHwnd"],"excelPid":p["excelPid"],"kind":if self.is_copy(){"copy"}else{"original"}}})
    }
}

impl Drop for Owner {
    fn drop(&mut self) {
        // EOF asks only the dedicated bridge to release its COM references.
        // Never close the Excel instance or send it a job termination signal.
        drop(self.child.stdin.take());
        let until = Instant::now() + Duration::from_millis(750);
        let mut timed_out = false;
        while !matches!(self.child.try_wait(), Ok(Some(_))) {
            if Instant::now() >= until {
                timed_out = true;
                let _ = self.child.kill();
                let _ = self.child.wait();
                break;
            }
            thread::sleep(Duration::from_millis(20));
        }
        if self.packet["event"] == "anchored" {
            while let Ok(mut msg) = self.events.recv_timeout(Duration::from_millis(60)) {
                if msg["event"] == "anchor_closed" {
                    msg["bindingId"] = self.packet["bindingId"].clone();
                    crate::execution_log::anchor(&msg, self.is_copy());
                    return;
                }
            }
            crate::execution_log::record(
                "binding.cleanup_unconfirmed",
                serde_json::json!({
                "bindingId":self.packet["bindingId"],"ok":false,"timeout":timed_out}),
            );
        }
    }
}

impl Imports {
    // A token only selects the retained process. Fresh token per failure makes
    // double clicks, delayed UI commands and stale dismissals harmless.
    pub fn accept_or_hold(&self, owner: Owner) -> Result<Owner, Value> {
        use std::sync::atomic::{AtomicU64, Ordering};
        static NEXT: AtomicU64 = AtomicU64::new(1);
        if owner.packet["event"] != "anchor_failed" {
            return Ok(owner);
        }
        let token = NEXT.fetch_add(1, Ordering::Relaxed).to_string();
        let notice = owner.notice(&token);
        let old = self
            .pending
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .replace((token, owner));
        drop(old);
        Err(notice)
    }
    pub fn take_retry(&self, token: &str) -> Result<Owner, String> {
        self.pending
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .take_if(|(id, _)| id == token)
            .map(|(_, owner)| owner)
            .ok_or_else(|| RETRY_LOST.into())
    }
    pub fn clear_retry(&self) {
        let old = self
            .pending
            .lock()
            .unwrap_or_else(|e| e.into_inner())
            .take();
        drop(old);
    }
}

#[cfg(windows)]
pub mod win {
    use super::*;
    use std::{
        ffi::OsString,
        mem::size_of,
        os::windows::{
            ffi::{OsStrExt, OsStringExt},
            process::CommandExt,
        },
        path::{Component, Prefix},
    };
    use windows::{
        core::{w, PCWSTR, PWSTR},
        Win32::{
            Foundation::HWND,
            Storage::FileSystem::{CopyFileExW, GetDriveTypeW, COPY_FILE_FAIL_IF_EXISTS},
            System::Threading::CREATE_NO_WINDOW,
            UI::Controls::Dialogs::*,
        },
    };

    fn choose(owner: isize, english: bool) -> Result<Option<PathBuf>, String> {
        let mut buffer = vec![0u16; 32768];
        let mut dialog = OPENFILENAMEW {
            lStructSize: size_of::<OPENFILENAMEW>() as u32,
            hwndOwner: HWND(owner as *mut _),
            lpstrTitle: if english {
                w!("Select an Excel workbook to create a working copy")
            } else {
                w!("选择 Excel 工作簿，将自动创建工作副本")
            },
            lpstrFilter: if english {
                w!("Excel workbooks (*.xlsx;*.xlsm;*.xlsb;*.xls)\0*.xlsx;*.xlsm;*.xlsb;*.xls\0")
            } else {
                w!("Excel 工作簿 (*.xlsx;*.xlsm;*.xlsb;*.xls)\0*.xlsx;*.xlsm;*.xlsb;*.xls\0")
            },
            nFilterIndex: 1,
            lpstrFile: PWSTR(buffer.as_mut_ptr()),
            nMaxFile: buffer.len() as u32,
            Flags: OFN_EXPLORER
                | OFN_PATHMUSTEXIST
                | OFN_FILEMUSTEXIST
                | OFN_NOCHANGEDIR
                | OFN_HIDEREADONLY,
            ..Default::default()
        };
        if !unsafe { GetOpenFileNameW(&mut dialog) }.as_bool() {
            return match unsafe { CommDlgExtendedError() }.0 {
                0 => Ok(None),
                code => Err(format!("无法打开文件选择器（0x{code:X}）。")),
            };
        }
        let len = buffer
            .iter()
            .position(|&n| n == 0)
            .ok_or("文件路径过长。")?;
        Ok(Some(OsString::from_wide(&buffer[..len]).into()))
    }

    fn local(path: &Path) -> bool {
        let Some(Component::Prefix(prefix)) = path.components().next() else {
            return false;
        };
        let (Prefix::Disk(letter) | Prefix::VerbatimDisk(letter)) = prefix.kind() else {
            return false;
        };
        if !path.is_absolute() || path.components().any(|part| matches!(part, Component::Normal(s) if s.encode_wide().any(|c| c==0 || c==58))) {
            return false;
        }
        let root = [letter as u16, b':' as u16, b'\\' as u16, 0];
        // Removable, fixed, optical or RAM drives. Reject network mappings,
        // device names and UNC paths before touching the candidate.
        matches!(
            unsafe { GetDriveTypeW(PCWSTR(root.as_ptr())) },
            2 | 3 | 5 | 6
        )
    }

    pub(super) fn copy_native(source: &Path, destination: &Path) -> Result<(), String> {
        let wide = |p: &Path| p.as_os_str().encode_wide().chain([0]).collect::<Vec<_>>();
        let from = wide(source);
        let to = wide(destination);
        // CopyFileExW preserves NTFS named streams, including Zone.Identifier.
        unsafe {
            CopyFileExW(
                PCWSTR(from.as_ptr()),
                PCWSTR(to.as_ptr()),
                None,
                None,
                None,
                COPY_FILE_FAIL_IF_EXISTS,
            )
        }
        .map_err(|e| format!("无法复制工作簿：{e}"))
    }

    pub fn restore(
        source: &Path,
        original: Option<&str>,
        workspace: &Path,
        bridge: &Path,
    ) -> Result<Owner, String> {
        let folder = tempfile::Builder::new()
            .prefix("recovered-")
            .tempdir_in(workspace)
            .map_err(|e| e.to_string())?;
        let name = original.map(Path::new).filter(|p| {
            p.components().count() == 1
                && workbook_name(p).is_ok()
                && p.extension()
                    .zip(source.extension())
                    .is_some_and(|(a, b)| a.eq_ignore_ascii_case(b))
        });
        let copy = folder.path().join(
            name.and_then(Path::file_name)
                .or_else(|| source.file_name())
                .ok_or("无效的快照名称。")?,
        );
        if !local(&copy) || !local(source) {
            return Err("只能使用本机恢复目录。".into());
        }
        copy_native(source, &copy)?;
        let _ = folder.keep();
        // Use the same persistent, independently verified STA as a normal
        // copy import. Never find the restored workbook by name or focus.
        spawn_owner(bridge, workspace, None, Some(&copy), |_| {})
            .and_then(|mut owner| {
                owner.require_live()?;
                Ok(owner)
            })
            .map_err(|e| format!("{e} 恢复副本位于 {}", copy.display()))
    }

    pub fn retry(
        bridge: &Path,
        workspace: &Path,
        prior: &Value,
        progress: impl Fn(&str),
    ) -> Result<Value, String> {
        let (hwnd, pid) = identity(prior)?;
        let copy = Path::new(prior["path"].as_str().ok_or("缺少工作副本路径。")?);
        let mut command = Command::new(bridge);
        command
            .creation_flags(CREATE_NO_WINDOW.0)
            .current_dir(workspace)
            .env(
                "EXCEL_SIDECAR_BINDING_ID",
                prior["bindingId"].as_str().ok_or("缺少绑定标识。")?,
            )
            .env_remove("EXCEL_SIDECAR_HWND_FILE")
            .arg("--retry-diagnosis")
            .arg(hwnd.to_string());
        let request = serde_json::json!({"name":prior["name"],"path":copy,"excelPid":pid});
        let updated = inspect(command, copy, Some(&request), progress)?;
        if identity(&updated)? != (hwnd, pid) {
            return Err("Excel 进程或窗口已变化，已丢弃诊断结果。".into());
        }
        let refreshed = updated;
        for key in ["bindingId", "workbookId"] {
            if !refreshed[key].is_string() || refreshed[key] != prior[key] {
                return Err("诊断目标已失效。".into());
            }
        }
        Ok(refreshed)
    }
    pub fn import(
        owner: isize,
        path: Option<String>,
        english: bool,
        workspace: &Path,
        bridge: &Path,
        progress: impl Fn(&str),
    ) -> Result<Option<Owner>, String> {
        let source = if let Some(value) = path {
            PathBuf::from(value)
        } else if let Some(value) = choose(owner, english)? {
            value
        } else {
            return Ok(None);
        };
        workbook_name(&source)?;
        if !local(&source) || !local(workspace) {
            return Err("仅支持本机磁盘上的 Excel 工作簿。".into());
        }
        let source = source
            .canonicalize()
            .map_err(|e| format!("无法访问工作簿：{e}"))?;
        let folder = workspace.canonicalize().map_err(|e| e.to_string())?;
        let install = std::env::current_exe()
            .and_then(|exe| exe.canonicalize())
            .map_err(|e| e.to_string())?;
        let root = install.parent().ok_or("无法确认应用目录。")?;
        if !local(&source)
            || !local(&folder)
            || source.starts_with(root.join("bin"))
            || source.starts_with(root.join("resources"))
        {
            return Err("请从本机文档目录选择 Excel 工作簿。".into());
        }
        progress("正在复制到独立工作目录");
        let copy = stage(workspace, &source, copy_native)?;
        progress("已创建工作副本，正在启动 Excel");
        spawn_owner(bridge, workspace, None, Some(&copy), progress)
            .map(Some)
            .map_err(|e| format!("{e}\n工作副本已保留在 {}", copy.display()))
    }
    pub fn spawn_owner(
        bridge: &Path,
        workspace: &Path,
        candidate: Option<&Value>,
        copy: Option<&Path>,
        progress: impl Fn(&str),
    ) -> Result<Owner, String> {
        let mut command = Command::new(bridge);
        command
            .creation_flags(CREATE_NO_WINDOW.0)
            .current_dir(workspace);
        let target = match (candidate, copy) {
            (Some(c), None) => Target::Original(c.clone()),
            (None, Some(p)) => Target::Copy(p.to_owned()),
            (None, None) => Target::List,
            _ => return Err(TARGET_CHANGED.into()),
        };
        Owner::launch(command, target, progress)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::fs;

    // Same wire protocol as the long-lived Excel STA, without installing Excel.
    // A successful retry must keep the original process and open no new copies.
    fn retry_fixture(original: bool, scenario: &str) -> Result<Owner, String> {
        let path = "working-copy/分析.xlsx";
        let mut command = Command::new("node");
        command.env("CASE",scenario).args(["-e",r#"
            const [mode,arg]=process.argv.slice(1)
            const env=process.env
            if (env.EXCEL_SIDECAR_RETRY!=='1') process.exit(1)
            if (mode==='--anchor') {
                if(arg!=='125'||env.EXCEL_SIDECAR_CHOSEN_PID!=='987'||env.EXCEL_SIDECAR_CHOSEN_PATH!=='working-copy/分析.xlsx') process.exit(2)
            } else if(mode!=='--import-anchor'||arg!=='working-copy/分析.xlsx'||env.EXCEL_SIDECAR_CHOSEN_PID) process.exit(3)
            let identity={name:'分析.xlsx',path:'working-copy/分析.xlsx',targetHwnd:'125',excelPid:987}
            const send=p=>console.log(JSON.stringify(p))
            function fail(){
                send({...identity,event:'anchor_failed',error:mode==='--anchor'?'Excel 已打开，但固定失败。注册工作簿身份失败（register · 0x80070057）。':'Value does not fall within the expected range.',
                  stage:'register',hresult:'0x80070057',diagnostics:{objectType:'IBindCtx',flags:1}})
            }
            if(env.CASE==='wrong_path')identity.path='other-copy/分析.xlsx'
            fail()
            let tries=0, active=false
            const rl=require('node:readline').createInterface({input:process.stdin})
            rl.on('line',line=>{
                if (line!=='retry') process.exit(4)
                send({progress:'正在重试固定'})
                if(env.CASE==='closed')return send({error:'已关闭'})
                if(env.CASE==='wrong_window')identity.targetHwnd='126'
                if(env.CASE==='twice'&&++tries===1)return fail()
                send({...identity,event:'anchored',sheets:1,formulas:2,tables:0,pivots:0,charts:0,
                    issues:1,partial:false,findings:[],bindingId:'0000007d'+'a'.repeat(24),workbookId:'B'.repeat(64)})
                active=true
            })
            rl.on('close',()=>{if(active)send({event:'anchor_closed',diagnostics:{revoked:true}})})
        "#,"--"]);
        let target = if original {
            Target::Original(
                serde_json::json!({"name":"分析.xlsx","path":path,"targetHwnd":"125","excelPid":987,"kind":"copy"}),
            )
        } else {
            Target::Copy(PathBuf::from(path))
        };
        Owner::launch(command, target, |_| {})
    }

    #[test]
    fn listing_never_inherits_binding_or_retry_state() {
        let mut command = Command::new("node");
        command.env("EXCEL_SIDECAR_RETRY","1").env("EXCEL_SIDECAR_BINDING_ID","previous")
            .env("EXCEL_SIDECAR_CHOSEN_PATH","previous").args(["-e",r#"
              const e=process.env
              if (process.argv[1]!=='--list-workbooks'||e.EXCEL_SIDECAR_RETRY||e.EXCEL_SIDECAR_BINDING_ID||e.EXCEL_SIDECAR_CHOSEN_PATH) process.exit(1)
              console.log('{"workbooks":[]}')
            "#,"--"]);
        let listing = Owner::launch(command, Target::List, |_| {}).unwrap();
        assert_eq!(listing.packet["workbooks"], serde_json::json!([]));
        assert!(listing.retry(|_| {}).is_err());
    }
    #[test]
    fn recovery_owner_must_survive_until_commit() {
        let mut owner = retry_fixture(false, "once").unwrap();
        assert!(owner.require_live().is_err());
        let mut owner = owner.retry(|_| {}).unwrap();
        owner.require_live().unwrap();
        // Simulate a workbook closing while the Claude fork initializes.
        drop(owner.child.stdin.take());
        assert!(owner.child.wait().unwrap().success());
        assert!(owner.require_live().is_err());
    }
    #[test]
    fn copy_failure_twice_uses_one_process_and_fresh_retry_tokens() {
        let imports = Imports::default();
        *imports.last.lock().unwrap() = Some(serde_json::json!({"bindingId":"previous"}));
        let owner = retry_fixture(false, "twice").unwrap();
        let pid = owner.child.id();
        let first = imports.accept_or_hold(owner).err().unwrap();
        assert_eq!(first["candidate"]["kind"], "copy");
        assert!(first["message"]
            .as_str()
            .unwrap()
            .starts_with("Excel 已打开，但固定失败"));
        assert!(first["message"].as_str().unwrap().contains("0x80070057"));
        let id = first["retryId"].as_str().unwrap();
        let owner = imports
            .take_retry(id)
            .unwrap()
            .retry(|stage| assert_eq!(stage, "正在重试固定"))
            .unwrap();
        let second = imports.accept_or_hold(owner).err().unwrap();
        assert_ne!(first["retryId"], second["retryId"]);
        assert!(imports.take_retry(id).is_err());
        assert_eq!(
            imports.last.lock().unwrap().as_ref().unwrap()["bindingId"],
            "previous"
        );
        let owner = imports
            .take_retry(second["retryId"].as_str().unwrap())
            .unwrap()
            .retry(|_| {})
            .unwrap();
        let owner = imports.accept_or_hold(owner).unwrap();
        assert_eq!(owner.child.id(), pid);
        let mut binding =
            crate::binding::Binding::from_report(&owner.packet, owner.original()).unwrap();
        assert_eq!(binding.kind, "copy");
        assert!(!binding.copy_access);
        assert!(binding.access(&binding.binding_id.clone(), true).is_ok());
        assert!(imports
            .take_retry(second["retryId"].as_str().unwrap())
            .is_err());
    }
    #[test]
    fn retry_cannot_upgrade_an_original_to_a_copy() {
        let imports = Imports::default();
        let notice = imports
            .accept_or_hold(retry_fixture(true, "success").unwrap())
            .err()
            .unwrap();
        assert_eq!(notice["candidate"]["kind"], "original");
        assert_eq!(
            notice["message"],
            "Excel 已打开，但固定失败。注册工作簿身份失败（register · 0x80070057）。"
        );
        let owner = imports
            .take_retry(notice["retryId"].as_str().unwrap())
            .unwrap()
            .retry(|_| {})
            .unwrap();
        let mut binding =
            crate::binding::Binding::from_report(&owner.packet, owner.original()).unwrap();
        assert_eq!(binding.kind, "original");
        assert!(binding.access(&binding.binding_id.clone(), true).is_err());
    }
    #[test]
    fn reject_mismatched_or_closed_candidates_and_disposed_tokens() {
        for original in [true, false] {
            assert_eq!(
                retry_fixture(original, "wrong_path").err().unwrap(),
                TARGET_CHANGED
            );
            assert_eq!(
                retry_fixture(original, "wrong_window")
                    .unwrap()
                    .retry(|_| {})
                    .err()
                    .unwrap(),
                TARGET_CHANGED
            );
        }
        assert_eq!(
            retry_fixture(false, "closed")
                .unwrap()
                .retry(|_| {})
                .err()
                .unwrap(),
            "已关闭"
        );
        let imports = Imports::default();
        let notice = imports
            .accept_or_hold(retry_fixture(false, "success").unwrap())
            .err()
            .unwrap();
        let latest = imports
            .accept_or_hold(retry_fixture(true, "success").unwrap())
            .err()
            .unwrap();
        assert!(imports
            .take_retry(notice["retryId"].as_str().unwrap())
            .is_err());
        imports.clear_retry();
        assert!(imports
            .take_retry(latest["retryId"].as_str().unwrap())
            .is_err());
    }
    #[test]
    fn imported_frame_requires_process_and_window() {
        use serde_json::json;
        for invalid in [
            json!({"targetHwnd":"42"}),
            json!({"targetHwnd":"42","excelPid":0}),
            json!({"targetHwnd":"0","excelPid":42}),
            json!({"targetHwnd":"42","excelPid":4294967296_u64}),
        ] {
            assert!(identity(&invalid).is_err());
        }
        assert_eq!(
            identity(&json!({"targetHwnd":"42","excelPid":123})),
            Ok((42, 123))
        );
    }

    #[test]
    fn filenames_accept_only_supported_workbooks() {
        for name in ["报表.XLSX", "二季度.xls", "预算.xlsm", "附件 3.xlsb"] {
            assert_eq!(workbook_name(Path::new(name)).unwrap(), name);
        }
        for name in [
            "报表.xlsx.exe",
            "~$锁定.xls",
            "sheet.csv",
            "sheet.xls:other.xlsx",
            "sheet",
            "app/bin/ExcelComBridge.exe",
        ] {
            assert!(workbook_name(Path::new(name)).is_err());
        }
    }

    #[test]
    fn repeated_imports_never_write_the_same_file_or_the_original() {
        let parent = tempfile::tempdir().unwrap();
        let file = parent.path().join("分析 报表.xlsx");
        fs::write(&file, "original").unwrap();
        let copy =
            |src: &Path, dst: &Path| fs::copy(src, dst).map(|_| ()).map_err(|e| e.to_string());
        let first = stage(parent.path(), &file, copy).unwrap();
        let next = stage(parent.path(), &file, copy).unwrap();
        assert_ne!(first.parent(), next.parent());
        assert_eq!(first.file_name(), file.file_name());
        fs::write(&first, "edited").unwrap();
        assert_eq!(fs::read_to_string(&file).unwrap(), "original");
        assert_eq!(fs::read_to_string(next).unwrap(), "original");
        assert!(stage(parent.path(), &file, |_, _| Err("copy failed".into())).is_err());
        assert_eq!(fs::read_dir(parent.path()).unwrap().count(), 3);
    }

    #[test]
    fn import_json_lines_requires_the_exact_copy_and_checks_failures() {
        let copy = Path::new("data/表 2.xlsm");
        let mut command = Command::new("node");
        command.args([
            "-e",
            r#"
            if(process.argv[1]!=='--import') process.exit(2)
            console.log(JSON.stringify({progress:'正在解析'}))
            console.log(JSON.stringify({name:'表 2.xlsm',path:process.argv[2],targetHwnd:'122',excelPid:203,
                sheets:1,formulas:2,tables:0,pivots:0,charts:0,issues:1,partial:true,findings:[]}))
        "#,
            "--",
        ]);
        let (tx, rx) = mpsc::channel();
        let report_value =
            run_bridge(command, copy, |text| tx.send(text.to_owned()).unwrap()).unwrap();
        assert_eq!(rx.try_recv().unwrap(), "正在解析");
        assert_eq!(report_value["targetHwnd"], "122");
        assert!(report(report_value, Path::new("other/表 2.xlsm")).is_err());
        let mut failed = Command::new("node");
        failed.args([
            "-e",
            "console.log(JSON.stringify({error:'工作簿受保护'}));process.exitCode=1",
            "--",
        ]);
        assert_eq!(
            run_bridge(failed, copy, |_| {}).unwrap_err(),
            "工作簿受保护"
        );
    }

    #[cfg(windows)]
    #[test]
    fn ntfs_zone_follows_the_copy() {
        let dir = tempfile::tempdir().unwrap();
        let file = dir.path().join("book.xlsx");
        let copy = dir.path().join("copy.xlsx");
        let stream = |p: &Path| format!("{}:Zone.Identifier", p.display());
        fs::write(&file, "contents").unwrap();
        let mark = "[ZoneTransfer]\r\nZoneId=3\r\n";
        fs::write(stream(&file), mark).unwrap();
        super::win::copy_native(&file, &copy).unwrap();
        assert_eq!(fs::read_to_string(stream(&copy)).unwrap(), mark);
    }
}
