//! Tauri entry points. Only the dedicated reader has access to the live
//! selection. Saving the form is a separate operation with no COM access.
use super::{import, preferences as prefs, preferences::Preferences, record, Chats, Host, Status};
use serde_json::{json, Value};
use std::{
    io::{Read, Write},
    os::windows::process::CommandExt,
    path::Path,
    process::{Command, Stdio},
    thread,
    time::{Duration, Instant},
};
use tauri::{AppHandle, Manager, State};
use windows::Win32::System::Threading::CREATE_NO_WINDOW;

#[tauri::command]
pub(crate) async fn get_excel_preferences(host: State<'_, Host>) -> Result<Value, String> {
    host.access(|s| prefs::get(&s.launch.cwd))
}
#[tauri::command]
pub(crate) async fn preview_excel_preferences(
    host: State<'_, Host>,
    preferences: Preferences,
) -> Result<Value, String> {
    host.access(|s| prefs::preview(&s.launch.cwd, preferences))
}
#[tauri::command]
pub(crate) async fn save_excel_preferences(
    host: State<'_, Host>,
    chat: State<'_, Chats>,
    preferences: Preferences,
) -> Result<Value, String> {
    let _gate = chat.gate.try_lock().map_err(|_| "请等待当前操作结束。")?;
    chat.idle()?;
    let result = host.access(|s| prefs::save(&s.launch.cwd, preferences));
    record("preferences.save", json!({"ok":result.is_ok()}));
    result
}

fn target(s: Status) -> Result<(isize, Value), String> {
    const NO: &str = "请先在 Excel 中选择包含表头的连续区域，或选中普通图表后再试。";
    let v = s.selection.ok_or(NO)?;
    if !s.excel
        || !s.watch
        || s.watch_error.is_some()
        || s.target <= 0
        || v["targetHwnd"]
            .as_str()
            .and_then(|n| n.parse::<isize>().ok())
            != Some(s.target)
    {
        return Err(NO.into());
    }
    let book = v["workbook"].as_str().filter(|s| !s.is_empty()).ok_or(NO)?;
    let sheet = v["sheet"].as_str().filter(|s| !s.is_empty()).ok_or(NO)?;
    let (address, object) = match v["object"]["kind"].as_str() {
        Some("chart") => (
            "",
            v["object"]["name"]
                .as_str()
                .filter(|s| !s.is_empty())
                .ok_or(NO)?,
        ),
        None | Some("table" | "pivotTable") => (
            v["address"]
                .as_str()
                .filter(|s| !s.is_empty() && !s.contains(',') && s.len() <= 64)
                .ok_or(NO)?,
            "",
        ),
        _ => return Err("仅支持连续单元格区域或普通嵌入图表。".into()),
    };
    let expected = json!({"workbook":book,"sheet":sheet,"address":address,"objectName":object});
    if expected.to_string().len() > 3500 {
        return Err(NO.into());
    }
    Ok((s.target, expected))
}

fn sample(bridge: &Path, binding_id: &str, hwnd: isize, expected: &Value) -> Result<Value, String> {
    let mut child = Command::new(bridge)
        .creation_flags(CREATE_NO_WINDOW.0)
        .env_remove("EXCEL_SIDECAR_HWND_FILE")
        .env("EXCEL_SIDECAR_BINDING_ID", binding_id)
        .args(["--sample-style", &hwnd.to_string()])
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::null())
        .spawn()
        .map_err(|_| "无法启动样式读取器，请完整解压便携包。")?;
    let mut run = || -> Result<Value, String> {
        let stdout = child.stdout.take().ok_or("无法读取样式结果。")?;
        // Drain the pipe while waiting. A busy Excel must not block the UI.
        let reader = thread::spawn(move || {
            let mut bytes = Vec::new();
            stdout.take(16_385).read_to_end(&mut bytes).map(|_| bytes)
        });
        writeln!(child.stdin.take().ok_or("无法核对选区。")?, "{expected}")
            .map_err(|_| "无法核对选区。")?;
        let deadline = Instant::now() + Duration::from_secs(18);
        loop {
            if let Some(status) = child.try_wait().map_err(|_| "样式读取器意外结束。")? {
                let raw = reader
                    .join()
                    .map_err(|_| "样式结果异常。")?
                    .map_err(|_| "无法读取样式结果。")?;
                if raw.len() > 16_384 {
                    return Err("样式结果超出预期。".into());
                }
                let packet: Value = serde_json::from_str(
                    String::from_utf8_lossy(&raw)
                        .trim_start_matches('\u{feff}')
                        .trim(),
                )
                .map_err(|_| "未收到有效样式，请检查桥接程序版本。")?;
                if !status.success() && packet["ok"] != false {
                    return Err("无法提取样式，请检查 Excel 窗口。".into());
                }
                return prefs::check_sample(packet);
            }
            if Instant::now() > deadline {
                return Err("读取样式超时。请退出单元格编辑或关闭 Excel 弹窗后重试。".into());
            }
            thread::sleep(Duration::from_millis(40));
        }
    };
    let result = run();
    if result.is_err() {
        let _ = child.kill();
        let _ = child.wait();
    }
    result
}
#[tauri::command]
pub(crate) async fn sample_excel_style(
    app: AppHandle,
    binding_id: String,
) -> Result<Value, String> {
    let start = Instant::now();
    let result = tauri::async_runtime::spawn_blocking(move || {
        let host = app.state::<Host>();
        let imports = app.state::<import::Imports>();
        let _busy = imports
            .busy
            .try_lock()
            .map_err(|_| "正在导入或读取工作簿，请稍候。")?;
        app.state::<Chats>().idle()?;
        host.events.snapshot().require(&binding_id)?;
        let binding = target(host.events.snapshot())?;
        let bridge = host.access(|s| Ok(s.launch.bridge.clone()))?;
        let data = sample(&bridge, &binding_id, binding.0, &binding.1)?;
        if target(host.events.snapshot())? != binding {
            return Err("选区已切换，请重新提取。".into());
        }
        Ok(data)
    })
    .await
    .map_err(|_| "样式读取器异常退出。")?;
    record(
        "preferences.sample",
        json!({"ok":result.is_ok(),"durationMs":start.elapsed().as_millis()}),
    );
    result
}

fn bridge_probe(
    binding_id: &str,
    path: &Path,
    hwnd: isize,
    selections: &[Value],
    locate: bool,
) -> Result<Vec<Value>, String> {
    let action = if locate {
        "--locate-reference"
    } else {
        "--check-references"
    };
    let mut child = Command::new(path)
        .creation_flags(CREATE_NO_WINDOW.0)
        .env_remove("EXCEL_SIDECAR_HWND_FILE")
        .env("EXCEL_SIDECAR_BINDING_ID", binding_id)
        .args([action, &hwnd.to_string()])
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::null())
        .spawn()
        .map_err(|_| "无法启动引用检查，请检查桥接程序。")?;
    let result = (|| {
        let mut input = child.stdin.take().ok_or("无法提交引用。")?;
        let output = child.stdout.take().ok_or("无法读取引用结果。")?;
        let mut clean = selections.to_vec();
        for item in &mut clean {
            if let Some(obj) = item.as_object_mut() {
                obj.remove("preview");
                obj.remove("areas");
            }
        }
        let msg = json!({"selections":clean}).to_string();
        let writer = thread::spawn(move || writeln!(input, "{msg}"));
        let reader = thread::spawn(move || {
            let mut buf = Vec::new();
            output.take(2000001).read_to_end(&mut buf).map(|_| buf)
        });
        let deadline = Instant::now() + Duration::from_secs(10);
        while child.try_wait().map_err(|_| "检查意外中断。")?.is_none() {
            if Instant::now() > deadline {
                return Err("Excel 暂时无响应，请退出编辑状态后重试。".to_string());
            }
            thread::sleep(Duration::from_millis(25));
        }
        writer
            .join()
            .map_err(|_| "无法提交引用。")?
            .map_err(|e| e.to_string())?;
        let bytes = reader
            .join()
            .map_err(|_| "无法取回引用结果。")?
            .map_err(|e| e.to_string())?;
        let response: Value = serde_json::from_str(
            String::from_utf8_lossy(&bytes)
                .trim_start_matches('\u{feff}')
                .trim(),
        )
        .map_err(|_| "引用检查失败，请检查桥接程序版本。")?;
        if let Some(e) = response["error"].as_str() {
            return Err(e.into());
        }
        let rows = response["results"]
            .as_array()
            .filter(|rows| {
                rows.len() == selections.len()
                    && rows.iter().all(|row| {
                        matches!(row["state"].as_str(), Some("valid" | "invalid" | "busy"))
                            && row["reason"].is_string()
                    })
            })
            .ok_or("引用检查结果不完整。")?;
        Ok(rows.clone())
    })();
    if result.is_err() {
        let _ = child.kill();
        let _ = child.wait();
    }
    result
}
async fn probe(
    app: AppHandle,
    id: u32,
    items: Vec<Value>,
    locate: bool,
) -> Result<Vec<Value>, String> {
    tauri::async_runtime::spawn_blocking(move || {
        let session = app.state::<Chats>();
        let live = session.current();
        live.known(id, &items)?;
        let host = app.state::<Host>();
        let state = host.events.snapshot();
        let mut rows = vec![
            json!({"state":"busy","reason":"Excel 暂忙，退出编辑状态后会重新检查。"});
            items.len()
        ];
        let book = state.session(id)?;
        let mut same = vec![];
        let mut indices = vec![];
        for (i, v) in items.iter().enumerate() {
            if !book.allows(v) {
                rows[i] =
                    json!({"state":"invalid","reason":"工作簿已切换，请切回原文件或重新绑定。"});
            } else {
                same.push(v.clone());
                indices.push(i);
            }
        }
        if same.is_empty() {
            return Ok(rows);
        }
        let imports = app.state::<import::Imports>();
        let Ok(_busy) = imports.busy.try_lock() else {
            return Ok(rows);
        };
        if session.idle().is_err() || !live.alive(id) {
            return Ok(rows);
        }
        let path = host.access(|s| Ok(s.launch.bridge.clone()))?;
        let result = bridge_probe(&book.binding_id, &path, state.target, &same, locate);
        record(
            if locate {
                "references.locate"
            } else {
                "references.check"
            },
            json!({"referenceCount":same.len(),"ok":result.is_ok()}),
        );
        let current = host.events.snapshot();
        current.require(&book.binding_id)?;
        current.session(id)?;
        for (index, value) in indices.into_iter().zip(result?) {
            if value["state"] == "valid" && !locate {
                let fresh = &value["selection"];
                if !book.allows(fresh) {
                    return Err("预览身份不匹配，请重新添加引用。".into());
                }
                live.refresh(id, &items[index], fresh)?;
            }
            rows[index] = value;
        }
        Ok(rows)
    })
    .await
    .map_err(|_| "引用检查中断。")?
}
#[tauri::command]
pub(crate) async fn check_references(
    app: AppHandle,
    id: u32,
    selections: Vec<Value>,
) -> Result<Vec<Value>, String> {
    probe(app, id, selections, false).await
}
#[tauri::command]
pub(crate) async fn locate_reference(
    app: AppHandle,
    id: u32,
    selection: Value,
) -> Result<(), String> {
    let rows = probe(app, id, vec![selection], true).await?;
    if rows[0]["state"] != "valid" {
        return Err(rows[0]["reason"]
            .as_str()
            .unwrap_or("无法定位引用。")
            .into());
    }
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn binding_drops_values_and_requires_same_window() {
        let mut s = Status {
            target: 81,
            watch: true,
            excel: true,
            selection: Some(
                json!({"workbook":"A.xlsx","sheet":"Raw","address":"A1:D5","targetHwnd":"81","preview":[["private"]]}),
            ),
            ..Default::default()
        };
        let (_, msg) = target(s.clone()).unwrap();
        assert!(!msg.to_string().contains("private"));
        s.target = 89;
        assert!(target(s).is_err())
    }
}
