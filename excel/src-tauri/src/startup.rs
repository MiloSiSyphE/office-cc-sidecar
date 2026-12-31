//! Both the portable ZIP and the Tauri installer are resolved relative to
//! the resource directory. Never search the caller's working directory or PATH.
use std::{
    fs,
    path::{Path, PathBuf},
};

pub fn components(root: &Path) -> Result<(PathBuf, String), String> {
    if !root.is_absolute() {
        return Err("无法确定应用程序所在目录。".into());
    }
    let bridge = ["bin/ExcelComBridge.exe", "excel-com-bridge.exe"]
        .into_iter()
        .map(|name| root.join(name))
        .find(|path| path.is_file())
        .ok_or_else(|| format!(
            "缺少 Excel COM Bridge。\n目录：{}\n便携版需要 bin/ExcelComBridge.exe，安装版需要 excel-com-bridge.exe。",
            root.display()
        ))?;
    let path = root.join("resources/AGENT_WORKFLOW_SPEC.md");
    let workflow = fs::read_to_string(&path)
        .map_err(|error| format!("无法读取工作流规范 {}。\n{error}", path.display()))?;
    if workflow.trim_start_matches('\u{feff}').trim().is_empty() {
        return Err(format!("工作流规范为空：{}", path.display()));
    }
    Ok((bridge, workflow))
}

#[cfg(windows)]
pub mod diagnostics {
    use std::{
        panic,
        sync::atomic::{AtomicBool, Ordering},
        thread,
    };
    use windows::{
        core::{w, PCWSTR},
        Win32::UI::WindowsAndMessaging::{
            MessageBoxW, MB_ICONERROR, MB_OK, MB_SETFOREGROUND, MB_TASKMODAL,
        },
    };

    static STARTING: AtomicBool = AtomicBool::new(true);

    // Tauri creates the configured WebView before invoking our setup callback.
    // Failures in either step are raised by its Ready handler as a panic.
    // A hook runs before unwinding across the Win32 callback boundary.
    pub fn install() {
        let main_thread = thread::current().id();
        let previous = panic::take_hook();
        panic::set_hook(Box::new(move |error| {
            if thread::current().id() == main_thread && STARTING.swap(false, Ordering::AcqRel) {
                let text = format!(
                    "Excel Live Sidecar 无法启动。\n\n请完整解压便携包，保留 bin 和 resources 文件夹，再从解压目录运行主程序。安装版请尝试重新安装。\n\n如果文件齐全，请检查 Microsoft Edge WebView2 Runtime 是否已安装并可用。\n\n详细信息\n{error}"
                );
                let wide: Vec<u16> = text.encode_utf16().chain([0]).collect();
                unsafe {
                    let _ = MessageBoxW(
                        None,
                        PCWSTR(wide.as_ptr()),
                        w!("Excel Live Sidecar"),
                        MB_OK | MB_ICONERROR | MB_SETFOREGROUND | MB_TASKMODAL,
                    );
                }
            }
            previous(error);
        }));
    }

    pub fn ready() {
        STARTING.store(false, Ordering::Release);
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::{
        env, process,
        sync::atomic::{AtomicUsize, Ordering},
    };

    struct Fixture(PathBuf);
    impl Fixture {
        fn new() -> Self {
            static NEXT: AtomicUsize = AtomicUsize::new(0);
            let dir = env::temp_dir().join(format!(
                "Excel 便携测试 {}-{}",
                process::id(),
                NEXT.fetch_add(1, Ordering::Relaxed)
            ));
            fs::create_dir(&dir).unwrap();
            let fixture = Self(dir);
            fs::create_dir(fixture.0.join("resources")).unwrap();
            fs::write(
                fixture.0.join("resources/AGENT_WORKFLOW_SPEC.md"),
                "第一行\nsecond",
            )
            .unwrap();
            fixture
        }
    }
    impl Drop for Fixture {
        fn drop(&mut self) {
            let _ = fs::remove_dir_all(&self.0);
        }
    }

    #[test]
    fn installed_and_portable_lookup_uses_only_resource_root() {
        let fixture = Fixture::new();
        let base = &fixture.0;
        assert!(components(Path::new(".")).is_err());
        assert!(components(base)
            .unwrap_err()
            .contains("bin/ExcelComBridge.exe"));
        let adjacent = base.join("excel-com-bridge.exe");
        fs::write(&adjacent, []).unwrap();
        assert_eq!(
            components(base).unwrap(),
            (adjacent.clone(), "第一行\nsecond".into())
        );
        fs::create_dir(base.join("bin")).unwrap();
        let portable = base.join("bin/ExcelComBridge.exe");
        fs::write(&portable, []).unwrap();
        assert_eq!(components(base).unwrap().0, portable);
        fs::remove_file(&adjacent).unwrap();
        assert_eq!(components(base).unwrap().0, portable);
    }

    #[test]
    fn missing_or_blank_workflow_reports_required_path() {
        let fixture = Fixture::new();
        let base = &fixture.0;
        fs::write(base.join("excel-com-bridge.exe"), []).unwrap();
        let path = base.join("resources/AGENT_WORKFLOW_SPEC.md");
        fs::write(&path, "\u{feff}   \n").unwrap();
        assert!(components(base)
            .unwrap_err()
            .contains("AGENT_WORKFLOW_SPEC.md"));
        fs::remove_file(&path).unwrap();
        assert!(components(base)
            .unwrap_err()
            .contains("AGENT_WORKFLOW_SPEC.md"));
    }
}
