//! Binding identities originate in the live owner process. A window number
//! is a layout hint and can never authorize a workbook operation.
use serde::Serialize;
use serde_json::{json, Value};
#[derive(Clone, Serialize, Debug)]
#[serde(rename_all = "camelCase")]
pub struct Binding {
    pub binding_id: String,
    pub target_hwnd: String,
    pub excel_pid: u32,
    pub workbook_id: String,
    pub name: String,
    pub path: String,
    pub kind: &'static str,
    pub valid: bool,
    pub copy_access: bool,
    pub reason: Option<String>,
    #[serde(skip)]
    pub session: Option<u32>,
}
pub const LOST: &str = "固定工作簿已失效。请手动重新打开或连接工作簿。";
impl Binding {
    pub fn from_report(report: &Value, candidate: Option<&Value>) -> Result<Self, String> {
        let (hwnd, pid) = crate::import::identity(report)?;
        if report["event"] != "anchored"
            || candidate.is_some_and(|c| {
                ["targetHwnd", "excelPid", "name", "path"]
                    .iter()
                    .any(|k| c[*k] != report[*k])
            })
        {
            return Err("候选工作簿已经变化，请刷新后重新选择。".into());
        }
        let field = |name: &str| {
            report[name]
                .as_str()
                .filter(|v| !v.is_empty() && !v.chars().any(char::is_control))
                .map(str::to_owned)
                .ok_or(LOST)
        };
        let hex = |name: &str, n: usize| {
            field(name).and_then(|v| {
                if v.len() == n && v.bytes().all(|b| b.is_ascii_hexdigit()) {
                    Ok(v)
                } else {
                    Err(LOST)
                }
            })
        };
        Ok(Self {
            binding_id: hex("bindingId", 32)?,
            target_hwnd: hwnd.to_string(),
            excel_pid: pid,
            workbook_id: hex("workbookId", 64)?,
            name: field("name")?,
            path: field("path")?,
            kind: if candidate.is_none() {
                "copy"
            } else {
                "original"
            },
            valid: true,
            copy_access: false,
            reason: None,
            session: None,
        })
    }
    // A restored file is a new workbook even when its display name is identical.
    // No caller-supplied path or selection participates in this transition.
    pub fn rewind_target(&self, report: Option<&Value>) -> Result<Self, String> {
        if !self.valid {
            return Err(LOST.into());
        }
        let mut book = match report {
            Some(report) => {
                let copy = Binding::from_report(report, None)?;
                if copy.binding_id == self.binding_id
                    || copy.workbook_id == self.workbook_id
                    || copy.path.eq_ignore_ascii_case(&self.path)
                {
                    return Err("未能验证恢复副本的独立身份。".into());
                }
                copy
            }
            None => self.clone(),
        };
        book.copy_access = false;
        book.session = None;
        Ok(book)
    }

    pub fn active(&self, id: &str) -> bool {
        self.valid && self.binding_id == id
    }
    pub fn allows(&self, v: &Value) -> bool {
        self.valid
            && v["bindingId"] == self.binding_id
            && v["targetHwnd"] == self.target_hwnd
            && v["workbookId"] == self.workbook_id
            && v["workbook"] == self.name
    }
    pub fn context(&self) -> Value {
        json!({"bindingId":self.binding_id,"workbookId":self.workbook_id,"workbook":self.name,"targetHwnd":self.target_hwnd})
    }
    pub fn access(&mut self, id: &str, on: bool) -> Result<(), String> {
        if !self.active(id) || self.kind != "copy" {
            return Err("仅当前已固定的工作副本可开启本次会话放行。".into());
        }
        self.copy_access = on;
        Ok(())
    }
    pub fn end_session(&mut self, id: u32) {
        if self.session == Some(id) {
            self.session = None;
            self.copy_access = false;
        }
    }
    pub fn invalidate(&mut self, reason: String) {
        self.valid = false;
        self.copy_access = false;
        self.reason = Some(reason);
        self.session = None;
    }
}
#[cfg(test)]
mod tests {
    use super::*;
    fn book() -> Value {
        json!({"event":"anchored","bindingId":"a".repeat(32),"workbookId":"b".repeat(64),"targetHwnd":"25","excelPid":3,"name":"A.xlsx","path":"C:/A.xlsx"})
    }
    #[test]
    fn rewind_keeps_read_only_identity_but_only_accepts_a_new_verified_copy_for_writes() {
        let mut original = Binding::from_report(&book(), None).unwrap();
        original.session = Some(7);
        original.copy_access = true;
        let read = original.rewind_target(None).unwrap();
        assert!(read.allows(&original.context()));
        assert!(read.session.is_none() && !read.copy_access);

        let mut report = book();
        report["path"] = json!("C:/recovered-1/A.xlsx");
        report["bindingId"] = json!("c".repeat(32));
        report["workbookId"] = json!("d".repeat(64));
        report["targetHwnd"] = json!("29");
        report["excelPid"] = json!(4);
        for field in ["path", "bindingId", "workbookId"] {
            let mut stale = report.clone();
            stale[field] = book()[field].clone();
            assert!(original.rewind_target(Some(&stale)).is_err());
        }
        let mut failed = report.clone();
        failed["event"] = json!("anchor_failed");
        assert!(original.rewind_target(Some(&failed)).is_err());
        assert_eq!(original.session, Some(7));
        assert!(original.active(&"a".repeat(32)) && original.copy_access);
        let mut copy = original.rewind_target(Some(&report)).unwrap();
        assert_eq!(copy.kind, "copy");
        assert!(copy.session.is_none() && !copy.copy_access);
        report["workbook"] = report["name"].clone();
        assert!(copy.allows(&report));
        assert!(!copy.allows(&original.context()));
        copy.session = Some(8);
        copy.end_session(7);
        assert_eq!(copy.session, Some(8));
        let direct = Binding::from_report(&book(), Some(&book())).unwrap();
        assert_eq!(direct.rewind_target(None).unwrap().kind, "original");
        assert_eq!(direct.rewind_target(Some(&report)).unwrap().kind, "copy");
        original.invalidate("closed".into());
        assert!(original.rewind_target(Some(&report)).is_err());
    }

    #[test]
    fn matching_path_or_hwnd_cannot_reacquire_a_lost_book() {
        let mut b = Binding::from_report(&book(), None).unwrap();
        let v = b.context();
        assert!(b.allows(&v));
        for field in ["bindingId", "targetHwnd", "workbookId", "workbook"] {
            let mut other = v.clone();
            other[field] = json!("new");
            assert!(!b.allows(&other));
        }
        b.invalidate("closed".into());
        assert!(!b.allows(&v));
        assert!(b.access(&"a".repeat(32), true).is_err());
    }
    #[test]
    fn consent_is_session_and_copy_local() {
        let mut b = Binding::from_report(&book(), None).unwrap();
        let key = b.binding_id.clone();
        b.session = Some(4);
        b.access(&key, true).unwrap();
        b.end_session(3);
        assert!(b.copy_access);
        b.end_session(4);
        assert!(!b.copy_access);
        assert!(b.access(&"c".repeat(32), true).is_err());
        let mut original = Binding::from_report(&book(), Some(&book())).unwrap();
        assert!(original.access(&key, true).is_err());
    }
    #[test]
    fn compare_every_candidate_field_before_committing() {
        for key in ["targetHwnd", "excelPid", "path", "name"] {
            let mut c = book();
            c[key] = json!("changed");
            assert!(Binding::from_report(&book(), Some(&c)).is_err());
        }
        for key in ["event", "bindingId", "workbookId", "path"] {
            let mut c = book();
            c[key] = json!("");
            assert!(Binding::from_report(&c, None).is_err());
        }
    }
}
