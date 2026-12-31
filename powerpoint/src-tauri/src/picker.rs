use std::{mem::size_of, ptr::null};
use windows_sys::Win32::{
    Foundation::HWND,
    System::Com::{CoInitializeEx, CoUninitialize, COINIT_APARTMENTTHREADED},
    UI::Controls::Dialogs::*,
};

fn wide(s: &str) -> Vec<u16> {
    s.encode_utf16().chain(std::iter::once(0)).collect()
}

// Called in its own thread. The main UI keeps pumping messages for the dialog owner.
pub fn choose(owner: isize, kind: &str) -> Result<Option<String>, String> {
    let (ext, filter, basename) = match kind {
        "xlsx" => ("xlsx", "Excel 工作簿 (*.xlsx)\0*.xlsx\0", ""),
        "pptx" => ("pptx", "PowerPoint 演示文稿 (*.pptx)\0*.pptx\0", ""),
        "template" => (
            "pptx",
            "PowerPoint 模板或演示文稿 (*.potx, *.pptx)\0*.potx;*.pptx\0",
            "",
        ),
        "image" => (
            "png",
            "图片 (*.png, *.jpg, *.jpeg)\0*.png;*.jpg;*.jpeg\0",
            "",
        ),
        "save_pptx" => (
            "pptx",
            "PowerPoint 演示文稿 (*.pptx)\0*.pptx\0",
            "演示文稿副本.pptx",
        ),
        "save_pdf" => ("pdf", "PDF (*.pdf)\0*.pdf\0", "演示文稿.pdf"),
        "save_zip" => ("zip", "ZIP (*.zip)\0*.zip\0", "PowerPoint-Live-Logs.zip"),
        _ => return Err("不支持的文件类型".into()),
    };
    let save = !basename.is_empty();
    let mut buf = vec![0u16; 32768];
    for (unit, dst) in basename.encode_utf16().zip(buf.iter_mut()) {
        *dst = unit;
    }
    let filter = wide(filter);
    let default_ext = wide(ext);
    let title = wide(if save {
        "导出到新文件，请使用未占用的文件名"
    } else {
        "选择文件"
    });
    let mut ofn = OPENFILENAMEW {
        hwndOwner: owner as HWND,
        lStructSize: size_of::<OPENFILENAMEW>() as u32,
        lpstrFilter: filter.as_ptr(),
        nFilterIndex: 1,
        lpstrFile: buf.as_mut_ptr(),
        nMaxFile: buf.len() as u32,
        lpstrDefExt: default_ext.as_ptr(),
        lpstrTitle: title.as_ptr(),
        Flags: OFN_EXPLORER
            | OFN_NOCHANGEDIR
            | OFN_PATHMUSTEXIST
            | OFN_HIDEREADONLY
            | OFN_DONTADDTORECENT
            | if save { 0 } else { OFN_FILEMUSTEXIST },
        ..Default::default()
    };
    // SAFETY: pointers to the filter, path buffer and extension stay live until
    // the modal API returns. CoUninitialize is paired on the same thread.
    let (ok, error) = unsafe {
        let initialized = CoInitializeEx(null(), COINIT_APARTMENTTHREADED as u32);
        let ok = if save {
            GetSaveFileNameW(&mut ofn)
        } else {
            GetOpenFileNameW(&mut ofn)
        };
        let error = CommDlgExtendedError();
        if initialized >= 0 {
            CoUninitialize();
        }
        (ok, error)
    };
    if ok == 0 {
        return if error == 0 {
            Ok(None)
        } else {
            Err(format!("文件对话框错误 0x{error:X}"))
        };
    }
    let end = buf.iter().position(|&i| i == 0).unwrap_or(buf.len());
    let path = String::from_utf16(&buf[..end]).map_err(|_| "文件路径编码无效")?;
    let extension = std::path::Path::new(&path)
        .extension()
        .and_then(|e| e.to_str())
        .unwrap_or_default()
        .to_ascii_lowercase();
    if extension != ext
        && !(kind == "template" && extension == "potx")
        && !(kind == "image" && matches!(extension.as_str(), "jpg" | "jpeg"))
    {
        return Err("请使用所选格式的文件扩展名。".into());
    }
    if save && std::path::Path::new(&path).exists() {
        return Err("文件已存在。请使用新文件名。".into());
    }
    Ok(Some(path))
}
