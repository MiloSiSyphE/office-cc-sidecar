//! The UI describes order and intent. Only watcher-authenticated snapshots may
//! be attached. Selection movement never updates the identity of a pinned item.
use super::{reference, Chat, Excel, Session, CHANGED};
use serde::{Deserialize, Serialize};
use serde_json::{json, Value};
use std::{collections::HashSet, fs, path::Path};

const LIMIT: usize = 32;
const LOST: &str = "引用不在本次会话中，请在 Excel 中重新绑定。";

#[derive(Clone, Serialize, Deserialize)]
#[serde(deny_unknown_fields)]
pub struct Pinned {
    pub selection: Value,
    #[serde(default)]
    pub alias: String,
    pub role: String,
}

pub struct TurnInput<'a> {
    pub english: bool,
    pub text: &'a str,
    pub selection: Option<&'a Value>,
    pub locked: bool,
    pub excel: Excel<'a>,
    pub preferences: &'a str,
    pub mode: &'a str,
    pub references: &'a [Pinned],
    pub dir: &'a Path,
}

impl Session {
    pub(super) fn trust(&mut self, selection: &Value, excel: Excel<'_>) -> Result<(), String> {
        let areas = selection["areas"]
            .as_array()
            .filter(|a| !a.is_empty())
            .map(Vec::as_slice)
            .unwrap_or(std::slice::from_ref(selection));
        if areas.len() > LIMIT {
            return Err("一次最多添加 32 处引用，请分组选择。".into());
        }
        for value in areas {
            excel.verify(value)?;
            reference(value)?;
        }
        for value in areas {
            if self.trusted.contains(value) {
                continue;
            }
            self.trusted.push(value.clone());
        }
        Ok(())
    }
    fn submit_task(&mut self, t: TurnInput<'_>) -> Result<(), String> {
        if self.busy {
            return Err("请等待本轮结束。".into());
        }
        if t.text.trim().is_empty() {
            return Err("请输入消息。".into());
        }
        if !matches!(t.mode, "auto" | "standard" | "advanced") {
            return Err("无效的执行模式。".into());
        }
        if t.references.len() > LIMIT {
            return Err("单轮最多 32 处引用。".into());
        }
        if !t.references.is_empty() && (t.selection.is_some() || t.locked) {
            return Err("多处引用不能混用自动跟随选区。".into());
        }
        let mut aliases = HashSet::new();
        let mut ids = HashSet::new();
        let mut prompt = vec![];
        let mut bound = vec![];
        for (i, r) in t.references.iter().enumerate() {
            let stored = self
                .trusted
                .iter()
                .find(|s| **s == r.selection)
                .ok_or(LOST)?;
            t.excel.verify(stored)?;
            if stored["workbookId"].as_str().is_none_or(str::is_empty)
                || stored["sheetId"].is_null()
            {
                return Err("缺少工作簿标识。请重新加载新版桥接程序。".into());
            }
            let alias = r.alias.trim();
            if alias.chars().count() > 40
                || alias
                    .chars()
                    .any(|c| c.is_control() || matches!(c, '@' | '<' | '>'))
                || (!alias.is_empty() && !aliases.insert(alias.to_lowercase()))
            {
                return Err("别名请勿重复，最多 40 字，不能含 @、换行或尖括号。".into());
            }
            if !matches!(r.role.as_str(), "source" | "style" | "target" | "auto") {
                return Err("无效的引用用途。".into());
            }
            let label = reference(stored)?;
            let id = (
                label.clone(),
                stored["address"].as_str().unwrap_or_default().to_owned(),
                stored["object"]["seriesIndex"].as_i64(),
                stored["object"]["pointIndex"].as_i64(),
            );
            if !ids.insert(id) {
                return Err("同一目标不能重复添加。".into());
            }
            // Keep previews in the conversation only, not in local journal metadata.
            let mut identity = stored.clone();
            let fields = identity.as_object_mut().ok_or(CHANGED)?;
            fields.remove("preview");
            fields.remove("areas");
            if let Some(obj) = identity["object"].as_object_mut() {
                obj.retain(|k, _| {
                    matches!(
                        k.as_str(),
                        "kind"
                            | "name"
                            | "id"
                            | "range"
                            | "seriesIndex"
                            | "pointIndex"
                            | "part"
                            | "pivotName"
                            | "shapeName"
                            | "cache"
                    )
                });
            }
            bound.push(json!({"selection":identity,"alias":alias,"role":r.role}));
            let mut object = stored["object"].clone();
            if let Some(obj) = object.as_object_mut() {
                obj.remove("id");
            }
            prompt.push(json!({"index":i+1,"reference":label,"alias":alias,"role":r.role,
                "workbook":stored["workbook"],"sheet":stored["sheet"],"address":stored["address"],
                "rows":stored["rows"],"cols":stored["cols"],"preview":stored["preview"],"object":object}));
        }
        let req = json!({"bindingId":t.excel.current.map(|v|&v["bindingId"]),"mode":t.mode,"follow":t.selection.is_some(),"workbookId":t.excel.current.and_then(|v|v["workbookId"].as_str()),"references":bound});
        let context = json!({"uiLanguage":if t.english { "en" } else { "zh-CN" },"mode":t.mode,"workbook":t.excel.current.and_then(|v|v["workbook"].as_str()),"references":prompt,"follow":t.selection.is_some()});
        let encoded = context
            .to_string()
            .replace('<', "\\u003c")
            .replace('>', "\\u003e");
        if encoded.len() > 1_000_000 {
            return Err("引用预览过大，请缩小范围或分轮处理。".into());
        }
        let mut text = t.text.to_owned();
        text.push_str(&format!("\n\n<excel_task>\n{encoded}\n</excel_task>"));
        if self.sent_preferences.as_deref() != Some(t.preferences) {
            text.push_str(t.preferences);
        }
        fs::write(t.dir.join("sidecar-request.json"), req.to_string())
            .map_err(|e| format!("无法保存本轮引用约束：{e}"))?;
        // A busy watcher cannot prove which workbook belongs to this HWND.
        // Text remains available, but this turn must not acquire a later workbook.
        let verified = if t
            .excel
            .current
            .is_some_and(|v| v["workbookId"].as_str().is_some_and(|s| !s.is_empty()))
        {
            t.excel
        } else {
            Excel {
                hwnd: 0,
                current: None,
            }
        };
        self.send(&text, t.selection, t.locked, verified)?;
        self.turn = Some(t.dir.to_path_buf());
        self.sent_preferences = Some(t.preferences.to_owned());
        // Keep snapshots used in this turn. Removed items carry no authority
        // in future turns until explicitly locked from the watcher again.
        self.trusted
            .retain(|s| t.references.iter().any(|r| same_item(s, &r.selection)));
        Ok(())
    }
}

fn same_item(a: &Value, b: &Value) -> bool {
    [
        "bindingId",
        "workbookId",
        "workbook",
        "targetHwnd",
        "sheet",
        "sheetId",
        "address",
    ]
    .iter()
    .all(|k| a[*k] == b[*k])
        && ["kind", "name", "id", "seriesIndex", "pointIndex"]
            .iter()
            .all(|k| a["object"][*k] == b["object"][*k])
}
impl Chat {
    pub fn refresh(&self, id: u32, old: &Value, new: &Value) -> Result<(), String> {
        self.visit(id, |s| {
            if s.busy || !s.trusted.contains(old) || !same_item(old, new) {
                return Err(LOST.into());
            }
            if !s.trusted.contains(new) {
                s.trusted.retain(|v| v == old || !same_item(v, old));
                s.trusted.push(new.clone());
            }
            Ok(())
        })
    }

    pub fn send_task(&self, id: u32, t: TurnInput<'_>) -> Result<(), String> {
        self.visit(id, |s| s.submit_task(t))
    }
    pub fn known(&self, id: u32, items: &[Value]) -> Result<(), String> {
        self.visit(id, |s| {
            if !items.is_empty()
                && items.len() <= LIMIT
                && items.iter().all(|v| s.trusted.contains(v))
            {
                Ok(())
            } else {
                Err(LOST.into())
            }
        })
    }
    pub fn inherit_references(&self, id: u32, previous: &Self) -> Result<(), String> {
        let refs = previous
            .0
            .lock()
            .map_err(|e| e.to_string())?
            .as_ref()
            .map(|s| s.trusted.clone())
            .unwrap_or_default();
        self.visit(id, |s| {
            s.trusted = refs;
            Ok(())
        })
    }
}
