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
