//! Local diagnostics. Only host-generated events and explicitly selected
//! metadata cross this boundary. No files are created until Save As.
use serde_json::{json, Value};
#[cfg(any(windows, test))]
use std::path::Path;
use std::{
    collections::{HashMap, VecDeque},
    hash::BuildHasher,
    sync::{LazyLock, Mutex, MutexGuard},
    time::{Instant, SystemTime, UNIX_EPOCH},
};

const LIMIT: usize = 2_000;
static LOG: LazyLock<Mutex<Log>> = LazyLock::new(Mutex::default);

fn now_ms() -> u64 {
    SystemTime::now()
        .duration_since(UNIX_EPOCH)
        .unwrap_or_default()
        .as_millis() as u64
}

fn log() -> MutexGuard<'static, Log> {
    LOG.lock().unwrap_or_else(|poison| poison.into_inner())
}

struct Call {
    seq: u64,
    started: Instant,
    task_mode: Option<&'static str>,
    tool: &'static str,
    category: &'static str,
}

#[derive(Default)]
struct TurnStats {
    key: Option<u64>,
    started: u64,
    failed: u64,
    unfinished: u64,
    review: u64,
    approvals: u64,
}

fn needs_review(block: &Value) -> bool {
    // Consume only fixed booleans and the existence of warnings. Never retain
    // the reply body, a workbook name, color codes or cell addresses in logs.
    let text = |s: &str| {
        let Ok(v) = serde_json::from_str::<Value>(s) else {
            return true;
        };
        !v.is_object()
            || v["ok"] == false
            || v["status"] == "partial"
            || v["warnings"].as_array().is_some_and(|a| !a.is_empty())
    };
    let content = &block["content"];
    if let Some(s) = content.as_str() {
        return text(s);
    }
    content
        .as_array()
        .and_then(|parts| parts.iter().find_map(|v| v["text"].as_str()))
        .is_none_or(text)
}

#[derive(Default)]
struct Log {
    stats: HashMap<u32, TurnStats>,
    bindings: HashMap<u64, String>,
    last_mode: HashMap<u32, Value>,
    rows: VecDeque<Value>,
    seq: u64,
    // Correlate using the process-local randomized hasher. No Claude ID,
    // arguments or tool output is retained, even for calls still in flight.
    calls: HashMap<(u32, u64), Call>,
}

const FIELDS: &[&str] = &[
    "id",
    "turnId",
    "hwnd",
    "pid",
    "width",
    "height",
    "leftWidth",
    "dpi",
    "enabled",
    "watch",
    "excel",
    "docked",
    "pinned",
    "rows",
    "cols",
    "locked",
    "allow",
    "autoMode",
    "regularExcel",
    "failedChecks",
    "referenceCount",
    "sheets",
    "formulas",
    "charts",
    "pivots",
    "tables",
    "issues",
    "partial",
    "copy",
    "hiddenRows",
    "hiddenColumns",
    "unknownSpans",
    "probes",
    "durationMs",
    "timeout",
    "code",
    "ok",
];

fn safe_fields(input: &Value) -> Value {
    let mut fields = json!({});
    for &key in FIELDS {
        let v = &input[key];
        if v.is_boolean() || v.is_number() {
            fields[key] = v.clone();
        }
    }
    if let Some(scope @ ("once" | "session" | "always")) = input["scope"].as_str() {
        fields["scope"] = json!(scope);
    }
    if let Some(id) = input["bindingId"]
        .as_str()
        .filter(|v| v.len() == 32 && v.bytes().all(|b| b.is_ascii_hexdigit()))
    {
        fields["bindingId"] = json!(id);
    }
    fields
}

// The binding envelope contains a full path, workbook name and raw exception.
// Export only protocol enums, counters, HRESULTs and validation results.
fn anchor_fields(msg: &Value, copy: bool) -> Value {
    let mut fields =
        safe_fields(&json!({"copy":copy,"bindingId":msg["bindingId"],"pid":msg["excelPid"]}));
    if let Some(hwnd) = msg["targetHwnd"]
        .as_str()
        .and_then(|x| x.parse::<u32>().ok())
    {
        fields["hwnd"] = json!(hwnd);
    }
    let diag = &msg["diagnostics"];
    let lookup = |key: &str| {
        if diag[key].is_null() {
            &msg[key]
        } else {
            &diag[key]
        }
    };
    for key in ["hresult", "cleanupHresult"] {
        if let Some(code) = lookup(key)
            .as_str()
            .and_then(|v| v.strip_prefix("0x"))
            .filter(|v| v.len() == 8 && v.bytes().all(|b| b.is_ascii_hexdigit()))
        {
            fields[key] = json!(format!("0x{}", code.to_ascii_uppercase()));
        }
    }
    if let Some(
        stage @ ("verify" | "lookup" | "create_context" | "store" | "register" | "readback"
        | "identity" | "probe" | "publish" | "ready" | "revoke" | "cleanup"),
    ) = lookup("stage").as_str()
    {
        fields["stage"] = json!(stage);
    }
    for (key, expected) in [
        ("objectType", "IBindCtx"),
        ("payloadType", "Excel.Workbook"),
        ("monikerType", "ItemMoniker"),
    ] {
        if diag[key] == expected {
            fields[key] = json!(expected);
        }
    }
    for key in ["flags", "attempt"] {
        if diag[key].is_u64() {
            fields[key] = diag[key].clone();
        }
    }
    for key in ["readback", "identityMatched", "revoked"] {
        if diag[key].is_boolean() {
            fields[key] = diag[key].clone();
        }
    }
    fields
}
pub fn anchor(msg: &Value, copy: bool) {
    let (event, ok) = match msg["event"].as_str() {
        Some("anchored") => ("binding.verified", true),
        Some("anchor_failed") => ("binding.failed", false),
        Some("anchor_closed") => (
            "binding.closed",
            msg["diagnostics"]["revoked"] == true && msg["diagnostics"]["cleanupHresult"].is_null(),
        ),
        _ => return,
    };
    let mut fields = anchor_fields(msg, copy);
    fields["ok"] = json!(ok);
    log().push(event, fields);
}

pub fn record(event: &'static str, fields: Value) {
    let mut log = log();
    if event == "turn.sent" {
        if let Some(id) = fields["id"].as_u64().and_then(|x| u32::try_from(x).ok()) {
            log.stats.entry(id).or_default().key = fields["turnId"].as_u64();
            log.last_mode.remove(&id);
        }
    }
    log.push(event, safe_fields(&fields));
}

fn error_fields(error: &str) -> Value {
    // Never capture the original string, paths, or unlabelled sequences of digits.
    let text = error
        .chars()
        .take(2048)
        .collect::<String>()
        .to_ascii_lowercase();
    let kind = [
        ("timeout", &["超时", "timed out", "timeout"][..]),
        ("permission", &["权限", "拒绝", "denied", "permission"]),
        (
            "missing",
            &["找不到", "未找到", "not found", "no such file"],
        ),
        ("changed", &["切换", "变化", "已更换"]),
        ("protected", &["受保护", "protected view"]),
        (
            "disconnected",
            &["断开", "已退出", "已关闭", "disconnected"],
        ),
        ("protocol", &["json", "协议"]),
        ("window", &["窗口", "setparent", "hwnd"]),
        ("excel", &["excel", "工作簿"]),
        ("claude", &["claude"]),
    ]
    .into_iter()
    .find_map(|(kind, words)| words.iter().any(|w| text.contains(w)).then_some(kind))
    .unwrap_or("other");
    let mut fields = json!({"ok":false,"kind":kind});
    for marker in ["(0x", "（0x", "hresult: 0x", "hresult 0x", "hresult=0x"] {
        if let Some((_, tail)) = text.split_once(marker) {
            let digits: String = tail.chars().take_while(char::is_ascii_hexdigit).collect();
            if digits.len() == 8 && !tail[8..].starts_with(char::is_alphanumeric) {
                fields["hresult"] = json!(format!("0x{}", digits.to_ascii_uppercase()));
                break;
            }
        }
    }
    for marker in [
        "os error ",
        "win32 error ",
        "win32: ",
        "win32=",
        "（win32 ",
        "(win32 ",
    ] {
        if let Some((_, tail)) = text.split_once(marker) {
            let digits: String = tail.chars().take_while(char::is_ascii_digit).collect();
            if let Ok(code) = digits.parse::<u16>() {
                fields["win32"] = json!(code);
                break;
            }
        }
    }
    fields
}

pub fn failure(event: &'static str, error: &str) {
    let fields = error_fields(error);
    log().push(event, fields);
}

// Return static strings only; even an Excel-looking prefix can be spoofed.
fn tool_name(name: &Value) -> (&'static str, &'static str) {
    let full = name.as_str().unwrap_or_default();
    match full {
        "Bash" => return ("Bash", "system"),
        "PowerShell" => return ("PowerShell", "system"),
        "AskUserQuestion" => return ("AskUserQuestion", "question"),
        _ => {}
    }
    let name = full.strip_prefix("mcp__excel-live__").unwrap_or(full);
    for (category, tools) in [
        (
            "read",
            &[
                "plan_task",
                "get_active_context",
                "read_range",
                "verify_report",
                "check_presentation",
                "vba_project_status",
                "inspect_workbook_structure",
                "diagnose_workbook",
                "list_charts",
                "describe_chart",
                "list_pivots",
                "describe_pivot",
                "workbook_catalog",
                "inspect_range",
                "find_cells",
                "list_shapes",
                "list_slicers",
            ][..],
        ),
        (
            "edit",
            &[
                "write_range",
                "advanced_batch",
                "set_dashboard_filters",
                "build_live_dashboard",
                "polish_dashboard",
                "batch_write",
                "batch_format",
                "format_range",
                "manage_sheet",
                "create_pivot_or_table",
                "create_chart",
                "modify_chart",
                "modify_pivot",
                "edit_range",
                "sort_range",
                "filter_range",
                "modify_table",
                "manage_name",
                "edit_validation",
                "conditional_format",
                "worksheet_view",
                "sheet_layout",
                "recalculate",
                "modify_shape",
                "filter_slicer",
                "create_slicer",
            ],
        ),
        ("file", &["save_workbook_copy", "export_sheet_pdf"]),
        (
            "vba",
            &["vba_list_modules", "vba_upsert_module", "vba_run_macro"],
        ),
        ("object", &["excel_object"]),
    ] {
        if let Some(&known) = tools.iter().find(|&&item| item == name) {
            return (known, category);
        }
    }
    ("other", "other")
}

impl Log {
    fn push(&mut self, event: &'static str, mut row: Value) -> u64 {
        if let Some(id) = row["id"].as_u64() {
            if let Some(b) = row["bindingId"].as_str() {
                self.bindings.insert(id, b.into());
            } else if let Some(b) = self.bindings.get(&id) {
                row["bindingId"] = json!(b);
            }
        }
        self.seq += 1;
        row["seq"] = json!(self.seq);
        row["tsMs"] = json!(now_ms());
        row["version"] = json!(env!("CARGO_PKG_VERSION"));
        row["event"] = json!(event);
        if self.rows.len() == LIMIT {
            self.rows.pop_front();
        }
        self.rows.push_back(row);
        self.seq
    }

    fn start(&mut self, id: u32, block: &Value) {
        let Some(raw) = block["id"].as_str().filter(|v| !v.is_empty()) else {
            return;
        };
        let key = (id, self.calls.hasher().hash_one(raw));
        // A streamed start is normally followed by the canonical assistant block.
        if self.calls.contains_key(&key) {
            return;
        }
        let (tool, category) = tool_name(&block["name"]);
        self.stats.entry(id).or_default().started += 1;
        let seq = self.push(
            "tool.started",
            json!({"id":id,"tool":tool,"category":category}),
        );
        if self.calls.len() >= LIMIT {
            self.calls.retain(|_, call| seq - call.seq < LIMIT as u64);
        }
        self.calls.insert(
            key,
            Call {
                seq,
                started: Instant::now(),
                task_mode: None,
                tool,
                category,
            },
        );
    }

    fn finish(&mut self, key: (u32, u64), event: &'static str) {
        if let Some(call) = self.calls.remove(&key) {
            let stats = self.stats.entry(key.0).or_default();
            if event == "tool.failed" {
                stats.failed += 1;
            }
            if event == "tool.unfinished" {
                stats.unfinished += 1;
            }
            if let Some(mode) = call.task_mode {
                self.push("task.mode",json!({"id":key.0,"callSeq":call.seq,"requested":mode,"succeeded":event=="tool.succeeded"}));
            }
            self.push(
                event,
                json!({"id":key.0, "callSeq":call.seq, "tool":call.tool,
                "category":call.category, "durationMs":call.started.elapsed().as_millis() as u64}),
            );
        }
    }

    fn close_calls(&mut self, id: u32) {
        let mut pending: Vec<_> = self
            .calls
            .iter()
            .filter(|(key, _)| key.0 == id)
            .map(|(&key, call)| (call.seq, key))
            .collect();
        pending.sort_unstable();
        for (_, key) in pending {
            self.finish(key, "tool.unfinished");
        }
    }

    fn chat(&mut self, id: u32, packet: &Value) {
        if packet["event"] == "exit" {
            self.close_calls(id);
            self.last_mode.remove(&id);
            self.stats.remove(&id);
            self.push(
                "claude.exit",
                json!({"id":id, "code":packet["code"].as_i64()}),
            );
            return;
        }
        if packet["event"] != "data" {
            return;
        }
        if let Some(p) = packet.get("permissionStatus") {
            let mode = p["effectiveMode"]
                .as_str()
                .filter(|m| {
                    matches!(
                        *m,
                        "auto"
                            | "default"
                            | "plan"
                            | "acceptEdits"
                            | "dontAsk"
                            | "bypassPermissions"
                    )
                })
                .unwrap_or("unknown");
            let observed = json!({"id":id,"autoRequested":p["autoMode"].as_bool(),"regularExcel":p["regularExcel"].as_bool(),"effectiveMode":mode});
            if self.last_mode.get(&id) != Some(&observed) {
                self.last_mode.insert(id, observed.clone());
                self.push("permission.mode", observed);
            }
        }
        let data = &packet["data"];
        match data["type"].as_str() {
            Some("system") if data["subtype"] == "init" => {
                self.push("claude.init", json!({"id":id}));
            }
            Some("control_request") if data["request"]["subtype"] == "can_use_tool" => {
                let (tool, category) = tool_name(&data["request"]["tool_name"]);
                if category != "question" {
                    self.stats.entry(id).or_default().approvals += 1;
                }
                self.push(
                    "permission.request",
                    json!({"id":id,"tool":tool,"category":category}),
                );
            }
            Some("stream_event") if data["event"]["type"] == "content_block_start" => {
                let block = &data["event"]["content_block"];
                if block["type"] == "tool_use" {
                    self.start(id, block);
                }
            }
            Some("assistant" | "user") => {
                if let Some(blocks) = data["message"]["content"].as_array() {
                    for block in blocks {
                        if data["type"] == "assistant" && block["type"] == "tool_use" {
                            self.start(id, block);
                            if block["name"] == "mcp__excel-live__plan_task" {
                                if let Some(raw) = block["id"].as_str() {
                                    let key = (id, self.calls.hasher().hash_one(raw));
                                    if let Some(call) = self.calls.get_mut(&key) {
                                        call.task_mode = match block["input"]["mode"].as_str() {
                                            Some("standard") => Some("standard"),
                                            Some("advanced") => Some("advanced"),
                                            _ => None,
                                        };
                                    }
                                }
                            }
                        } else if data["type"] == "user" && block["type"] == "tool_result" {
                            if let Some(raw) = block["tool_use_id"].as_str() {
                                let key = (id, self.calls.hasher().hash_one(raw));
                                if block["is_error"] != true {
                                    if let Some(call) = self.calls.get(&key) {
                                        if matches!(
                                            call.tool,
                                            "build_live_dashboard"
                                                | "polish_dashboard"
                                                | "check_presentation"
                                        ) && needs_review(block)
                                        {
                                            self.stats.entry(id).or_default().review += 1;
                                            self.push("tool.review",json!({"id":id,"callSeq":call.seq,"tool":call.tool}));
                                        }
                                    }
                                }
                                self.finish(
                                    key,
                                    if block["is_error"] == true {
                                        "tool.failed"
                                    } else {
                                        "tool.succeeded"
                                    },
                                );
                            }
                        }
                    }
                }
            }
            Some("result") => {
                self.close_calls(id);
                let ok = data["is_error"] != true
                    && data["subtype"].as_str().is_none_or(|s| s == "success");
                let stats = self.stats.remove(&id).unwrap_or_default();
                let clean = stats.failed + stats.unfinished + stats.review == 0;
                let status = if !ok {
                    "failed"
                } else if clean {
                    "complete"
                } else {
                    "review"
                };
                let mut fields = json!({"id":id,"ok":ok&&clean,"cliOk":ok,"status":status,
                    "toolCalls":stats.started,"failedTools":stats.failed,"unfinishedTools":stats.unfinished,
                    "reviewTools":stats.review,"permissionRequests":stats.approvals});
                if let Some(k) = stats.key {
                    fields["turnId"] = json!(k);
                }
                if let Some(ms) = data["duration_ms"].as_u64() {
                    fields["durationMs"] = json!(ms);
                }
                self.push("turn.finished", fields);
            }
            _ => {}
        }
    }

    #[cfg(any(windows, test))]
    fn snapshot(&self) -> Vec<u8> {
        let mut bytes = Vec::new();
        for row in &self.rows {
            bytes.extend_from_slice(row.to_string().as_bytes());
            bytes.push(b'\n');
        }
        bytes
    }
}

// Project only approved fields from the native journal. In particular, the
// workbook, sheet, cell address, raw arguments and responses stay local.
pub fn journal(id: u32, turn: u64, events: Vec<Value>) {
    project_journal(&mut log(), id, turn, events);
}
fn project_journal(buffer: &mut Log, id: u32, turn: u64, events: Vec<Value>) {
    for op in events {
        let (tool, category) = tool_name(&op["tool"]);
        let event = match op["phase"].as_str() {
            Some("started") => "com.started",
            Some("succeeded") => "com.succeeded",
            Some("failed") => "com.failed",
            _ => continue,
        };
        let mut row = json!({"id":id,"turnId":turn,"operation":op["callSeq"].as_u64(),
            "tool":tool,"category":category,"mutating":op["mutating"].as_bool(),
            "comTsMs":op["tsMs"].as_u64(),"durationMs":op["durationMs"].as_u64()});
        if event == "com.failed" {
            if let Some(stage @ ("snapshot" | "binding" | "execute")) = op["stage"].as_str() {
                row["stage"] = json!(stage);
            }
            if let Some(hr) = op["hresult"].as_i64().and_then(|v| i32::try_from(v).ok()) {
                row["hresult"] = json!(format!("0x{:08X}", hr as u32));
            }
        }
        buffer.push(event, row);
    }
}
pub fn chat(id: u32, packet: &Value) {
    log().chat(id, packet);
}

#[cfg(any(windows, test))]
fn save_new(path: &Path, data: &[u8]) -> Result<(), String> {
    use std::io::Write;
    if !path.is_absolute()
        || !path
            .extension()
            .is_some_and(|s| s.eq_ignore_ascii_case("jsonl"))
    {
        return Err("请选择新的 .jsonl 文件。".into());
    }
    let folder = path.parent().ok_or("请选择本机文件夹。")?;
    let mut temp =
        tempfile::NamedTempFile::new_in(folder).map_err(|_| "无法在目标文件夹创建日志。")?;
    temp.write_all(data)
        .and_then(|_| temp.as_file().sync_all())
        .map_err(|_| "无法写入执行日志。")?;
    temp.persist_noclobber(path).map_err(|failure| {
        if failure.error.kind() == std::io::ErrorKind::AlreadyExists {
            "文件已存在，请另选新文件名。"
        } else {
            "无法保存执行日志，请检查文件夹权限。"
        }
    })?;
    Ok(())
}

#[cfg(windows)]
pub fn export(owner: isize, english: bool) -> Result<Option<String>, String> {
    use std::{
        ffi::OsString,
        mem::size_of,
        os::windows::ffi::{OsStrExt, OsStringExt},
        path::{Component, PathBuf, Prefix},
    };
    use windows::{
        core::{w, PCWSTR, PWSTR},
        Win32::{Foundation::HWND, Storage::FileSystem::GetDriveTypeW, UI::Controls::Dialogs::*},
    };
    fn local(path: &Path) -> bool {
        let Some(Component::Prefix(prefix)) = path.components().next() else {
            return false;
        };
        let (Prefix::Disk(letter) | Prefix::VerbatimDisk(letter)) = prefix.kind() else {
            return false;
        };
        if !path.is_absolute()
            || path.components().any(|part| {
                matches!(part,
            Component::Normal(s) if s.encode_wide().any(|c| c == 0 || c == 58))
            })
        {
            return false;
        }
        let drive = [letter as u16, b':' as u16, b'\\' as u16, 0];
        matches!(unsafe { GetDriveTypeW(PCWSTR(drive.as_ptr())) }, 2 | 3 | 6)
    }
    let mut buffer = vec![0u16; 32768];
    for (dest, c) in buffer
        .iter_mut()
        .zip(format!("Excel-Live-Sidecar-{}.jsonl", now_ms()).encode_utf16())
    {
        *dest = c;
    }
    let mut dialog = OPENFILENAMEW {
        lStructSize: size_of::<OPENFILENAMEW>() as u32,
        hwndOwner: HWND(owner as *mut _),
        lpstrTitle: if english {
            w!("Export execution log with a new file name")
        } else {
            w!("导出执行日志，请使用新文件名")
        },
        lpstrFilter: w!("JSON Lines (*.jsonl)\0*.jsonl\0"),
        lpstrDefExt: w!("jsonl"),
        nFilterIndex: 1,
        lpstrFile: PWSTR(buffer.as_mut_ptr()),
        nMaxFile: buffer.len() as u32,
        Flags: OFN_EXPLORER
            | OFN_HIDEREADONLY
            | OFN_NOCHANGEDIR
            | OFN_PATHMUSTEXIST
            | OFN_NODEREFERENCELINKS
            | OFN_NOTESTFILECREATE,
        ..Default::default()
    };
    if !unsafe { GetSaveFileNameW(&mut dialog) }.as_bool() {
        return match unsafe { CommDlgExtendedError() }.0 {
            0 => Ok(None),
            code => Err(format!("无法打开另存为窗口（0x{code:X}）。")),
        };
    }
    let len = buffer
        .iter()
        .position(|&v| v == 0)
        .ok_or("日志文件名过长。")?;
    let path = PathBuf::from(OsString::from_wide(&buffer[..len]));
    if !local(&path) {
        return Err("执行日志只能保存到本机磁盘。".into());
    }
    let folder = path
        .parent()
        .ok_or("请选择本机文件夹。")?
        .canonicalize()
        .map_err(|_| "无法访问目标文件夹。")?;
    if !local(&folder) {
        return Err("执行日志只能保存到本机磁盘。".into());
    }
    let bytes = log().snapshot();
    save_new(
        &folder.join(path.file_name().ok_or("请指定日志文件名。")?),
        &bytes,
    )?;
    Ok(Some(path.display().to_string()))
}

#[cfg(not(windows))]
pub fn export(_: isize, _: bool) -> Result<Option<String>, String> {
    Err("需要使用 Windows 桌面版导出执行日志。".into())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn binding_diagnostics_keep_hresult_and_stage_without_workbook_data() {
        let mut packet = json!({"name":"secret.xlsx","error":"secret fault","path":"C:/secret.xlsx",
            "targetHwnd":"131","excelPid":711,"stage":"register","hresult":"0x80070057",
            "diagnostics":{"objectType":"IBindCtx","monikerType":"ItemMoniker","flags":1,
              "payloadType":"Excel.Workbook","readback":false,"identityMatched":false,
              "attempt":1,"path":"secret.xlsx","cleanupHresult":"0x80004005","revoked":true}});
        let fields = anchor_fields(&packet, true);
        for key in ["stage", "hresult"] {
            assert_eq!(fields[key], packet[key]);
        }
        assert_eq!(fields["hwnd"], 131);
        assert_eq!(fields["copy"], true);
        assert_eq!(fields["flags"], 1);
        assert_eq!(fields["readback"], false);
        assert_eq!(fields["revoked"], true);
        assert_eq!(fields["cleanupHresult"], "0x80004005");
        assert!(!fields.to_string().contains("secret"));
        packet["diagnostics"] = json!({"objectType":"secret","stage":"secret","hresult":"0x80070057 secret","attempt":"secret","readback":"secret"});
        assert!(!anchor_fields(&packet, false).to_string().contains("secret"));
    }
    #[test]
    fn host_fields_and_errors_do_not_reveal_payloads() {
        assert_eq!(
            safe_fields(&json!({"allow":true,"scope":"session","tool":"unknown"})),
            json!({"allow":true,"scope":"session"})
        );
        assert_eq!(
            safe_fields(&json!({"scope":"private","failedChecks":2})),
            json!({"failedChecks":2})
        );
        let fields = safe_fields(&json!({"id":42, "ok":false, "rows":2, "sheet":"秘密",
            "preview":[["秘密"]],"durationMs":"秘密","hwnd":{"extra":true},
            "address":5,"formula":"=SUM(E2:E7)","code":"秘密","path":"秘密"}));
        assert_eq!(fields, json!({"id":42,"ok":false,"rows":2}));
        let fields = error_fields("Excel 拒绝访问 C:\\秘密\\财务.xlsx (0x800a03ec) (os error 5)");
        assert_eq!(
            fields,
            json!({"ok":false,"kind":"permission","hresult":"0x800A03EC","win32":5})
        );
        assert_eq!(
            error_fields("等待超时，文件路径 0x22557744-秘密"),
            json!({"ok":false,"kind":"timeout"})
        );
        assert_eq!(
            error_fields("无法调整 Excel 窗口样式（Win32 1400）。"),
            json!({"ok":false,"kind":"window","win32":1400})
        );
        assert_eq!(
            error_fields("未知 1532165412 (0x123456789)"),
            json!({"ok":false,"kind":"other"})
        );
    }

    fn packet(data: Value) -> Value {
        json!({"event":"data", "data":data})
    }

    #[test]
    fn com_projection_includes_only_numeric_codes_and_canonical_stages() {
        let mut buffer = Log::default();
        project_journal(
            &mut buffer,
            8,
            12,
            vec![
                json!({"phase":"failed","callSeq":3,"tool":"write_range","sheet":"secret","range":"A1","stage":"execute","hresult":-2146827284_i64}),
                json!({"phase":"failed","callSeq":5,"tool":"secret","stage":"secret","hresult":"secret"}),
            ],
        );
        assert_eq!(buffer.rows[0]["hresult"], "0x800A03EC");
        assert_eq!(buffer.rows[0]["stage"], "execute");
        assert_eq!(buffer.rows[0]["operation"], 3);
        assert_eq!(buffer.rows[0]["turnId"], 12);
        assert!(!String::from_utf8(buffer.snapshot())
            .unwrap()
            .contains("secret"));
        assert!(buffer.rows[1].get("stage").is_none());
    }

    #[test]
    fn task_mode_logs_result_but_no_reason_or_reference() {
        let mut log = Log::default();
        for (mode, failed) in [("advanced", false), ("standard", true), ("secret", true)] {
            let block = json!({"type":"tool_use","name":"mcp__excel-live__plan_task","id":"secret-token",
                "input":{"mode":mode,"roles":["secret-role"],"reason":"secret-reason"}});
            log.chat(1,&packet(json!({"type":"stream_event","event":{"type":"content_block_start","content_block":block}})));
            log.chat(
                1,
                &packet(json!({"type":"assistant","message":{"content":[block]}})),
            );
            log.chat(1,&packet(json!({"type":"user","message":{"content":[{"type":"tool_result","tool_use_id":"secret-token","is_error":failed}]}})));
        }
        let modes: Vec<_> = log
            .rows
            .iter()
            .filter(|r| r["event"] == "task.mode")
            .collect();
        assert_eq!(modes.len(), 2);
        assert_eq!(modes[0]["requested"], "advanced");
        assert_eq!(modes[0]["succeeded"], true);
        assert_eq!(modes[1]["succeeded"], false);
        assert!(!String::from_utf8(log.snapshot())
            .unwrap()
            .contains("secret"));
    }

    #[test]
    fn tool_events_deduplicate_and_match_out_of_order_without_text() {
        let mut history = Log::default();
        history.chat(
            3,
            &packet(json!({"type":"system","subtype":"init","model":"secret"})),
        );
        history.chat(
            3,
            &packet(json!({"type":"control_request", "request_id":"secret",
            "request":{"subtype":"can_use_tool","tool_name":"mcp__excel-live__read_range",
                "input":{"range":"secret"}}})),
        );
        let known = json!({"type":"tool_use","name":"mcp__excel-live__read_range",
            "id":"secret-1", "input":{"sheet":"secret"}});
        let other = json!({"type":"tool_use","name":"mcp__excel-live__read_range_secret",
            "id":"secret-2", "input":"secret"});
        history.chat(
            3,
            &packet(json!({"type":"stream_event","event":{
            "type":"content_block_start","content_block":known}})),
        );
        history.chat(
            3,
            &packet(json!({"type":"assistant","message":{
            "content":[{"type":"text","text":"secret"},known,other]}})),
        );
        history.chat(
            3,
            &packet(json!({"type":"user","message":{"content":[
                {"type":"tool_result","tool_use_id":"secret-2","is_error":true,"content":"secret"},
                {"type":"tool_result","tool_use_id":"secret-1","content":[{"text":"secret"}]}
            ]}})),
        );
        history.chat(
            3,
            &packet(
                json!({"type":"result","subtype":"success","result":"secret","duration_ms":321}),
            ),
        );
        history.chat(3, &json!({"event":"exit","code":1,"message":"secret"}));
        assert_eq!(history.rows.len(), 8);
        let rows = &history.rows;
        assert_eq!(rows[0]["event"], "claude.init");
        assert_eq!(rows[1]["event"], "permission.request");
        assert_eq!(rows[2]["tool"], "read_range");
        assert_eq!(rows[2]["category"], "read");
        assert_eq!(rows[3]["tool"], "other");
        assert_eq!(rows[4]["event"], "tool.failed");
        assert_eq!(rows[4]["callSeq"], rows[3]["seq"]);
        assert_eq!(rows[5]["event"], "tool.succeeded");
        assert_eq!(rows[5]["callSeq"], rows[2]["seq"]);
        assert!(rows[5]["durationMs"].is_u64());
        assert_eq!(rows[6]["durationMs"], 321);
        assert_eq!(rows[6]["ok"], false);
        assert_eq!(rows[6]["status"], "review");
        assert_eq!(rows[6]["cliOk"], true);
        assert_eq!(rows[6]["toolCalls"], 2);
        assert_eq!(rows[6]["failedTools"], 1);
        assert_eq!(rows[6]["permissionRequests"], 1);
        assert!(history.calls.is_empty());
        assert!(!String::from_utf8(history.snapshot())
            .unwrap()
            .contains("secret"));
    }

    #[test]
    fn dashboard_warnings_are_not_cli_failures_and_do_not_leak_or_cross_turns() {
        let mut history = Log::default();
        let msg = json!({"event":"data","permissionStatus":{"autoMode":true,"effectiveMode":"auto","regularExcel":true}});
        history.chat(1, &msg);
        history.chat(1, &msg);
        assert_eq!(history.rows.len(), 1);
        history.start(
            1,
            &json!({"name":"mcp__excel-live__build_live_dashboard","id":"secret"}),
        );
        let content =
            json!({"ok":true,"status":"partial","warnings":["secret reason"]}).to_string();
        history.chat(1,&packet(json!({"type":"user","message":{"content":[{"type":"tool_result","tool_use_id":"secret","content":[{"type":"text","text":content}]}]}})));
        history.chat(1, &packet(json!({"type":"result","subtype":"success"})));
        let row = history.rows.back().unwrap();
        assert_eq!(row["reviewTools"], 1);
        assert_eq!(row["failedTools"], 0);
        assert_eq!(row["status"], "review");
        assert_eq!(row["cliOk"], true);
        assert_eq!(row["ok"], false);
        assert!(!String::from_utf8(history.snapshot())
            .unwrap()
            .contains("secret"));
        history.chat(1, &packet(json!({"type":"result","subtype":"success"})));
        assert_eq!(history.rows.back().unwrap()["ok"], true);
        assert!(!needs_review(
            &json!({"content":r#"{"status":"complete","warnings":[]}"#})
        ));
    }

    #[test]
    fn replay_first_turn_counts_are_distinct_from_cli_exit() {
        let mut h = Log::default();
        for i in 0..49 {
            let id = i.to_string();
            h.start(7, &json!({"name":"mcp__excel-live__batch_format","id":id}));
            if i < 8 {
                h.chat(7,&packet(json!({"type":"control_request","request":{"subtype":"can_use_tool","tool_name":"Bash"}})));
            }
            h.chat(7,&packet(json!({"type":"user","message":{"content":[{"type":"tool_result","tool_use_id":id,"is_error":i<4}]}})));
        }
        h.chat(7, &packet(json!({"type":"result","subtype":"success"})));
        let row = h.rows.back().unwrap();
        assert_eq!(row["ok"], false);
        assert_eq!(row["cliOk"], true);
        assert_eq!(row["toolCalls"], 49);
        assert_eq!(row["failedTools"], 4);
        assert_eq!(row["permissionRequests"], 8);
    }

    #[test]
    fn unrelated_exit_does_not_finish_new_session_calls() {
        let mut history = Log::default();
        let block =
            json!({"type":"tool_use","name":"mcp__excel-live__write_range","id":"identical"});
        history.start(1, &block);
        history.start(2, &block);
        history.chat(1, &json!({"event":"exit","code":null,"message":"private"}));
        assert_eq!(history.calls.len(), 1);
        assert_eq!(history.rows[2]["event"], "tool.unfinished");
        assert_eq!(history.rows[2]["id"], 1);
        history.chat(
            2,
            &packet(json!({"type":"result","subtype":"error_during_execution"})),
        );
        assert!(history.calls.is_empty());
        assert_eq!(history.rows[4]["id"], 2);
        assert_eq!(history.rows[5]["ok"], false);
    }

    #[test]
    fn bounded_jsonl_has_version_time_and_monotonic_sequence() {
        let mut history = Log::default();
        for i in 0..LIMIT + 20 {
            history.push("test", json!({"id":i}));
        }
        let bytes = history.snapshot();
        let data = std::str::from_utf8(&bytes).unwrap();
        assert!(data.ends_with('\n'));
        assert_eq!(data.lines().count(), LIMIT);
        for (n, line) in data.lines().enumerate() {
            let row: Value = serde_json::from_str(line).unwrap();
            assert_eq!(row["seq"], n + 21);
            assert_eq!(row["version"], env!("CARGO_PKG_VERSION"));
            assert!(row["tsMs"].as_u64().unwrap() > 0);
        }
    }

    #[test]
    fn export_is_an_explicit_new_jsonl_file_only() {
        let dir = tempfile::tempdir().unwrap();
        let path = dir.path().join("测试 导出.JSONL");
        assert!(save_new(Path::new("file.jsonl"), b"test").is_err());
        assert!(save_new(&dir.path().join("input.xlsx"), b"test").is_err());
        save_new(&path, b"{}\n").unwrap();
        assert!(save_new(&path, b"second").is_err());
        assert_eq!(std::fs::read(&path).unwrap(), b"{}\n");
        assert_eq!(std::fs::read_dir(dir.path()).unwrap().count(), 1);
    }
}
