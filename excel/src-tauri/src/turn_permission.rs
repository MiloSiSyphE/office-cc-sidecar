//! Application-owned approval. Never derive expanded scope from the text of
//! the user's prompt, CLI permission suggestions, or a model-supplied flag.
use super::{policy, Answers, Session};
use serde_json::{json, Value};
use std::{fs, path::Path};

const CLARIFY:&str="请先在 plan_task.write_targets 中完整声明本轮所有既有单元格目标。如果返回 needs_scope，先按返回的原文发起 AskUserQuestion。确认前不能写入。";
fn read(dir: &Path, name: &str) -> Option<Value> {
    let f = dir.join(name);
    let meta = fs::symlink_metadata(&f).ok()?;
    if !meta.is_file() || meta.len() > 1_048_576 {
        return None;
    }
    serde_json::from_slice(&fs::read(f).ok()?).ok()
}
fn pending(dir: &Path) -> Result<Option<Value>, String> {
    let Some(scope) = read(dir, "scope-request.json") else {
        return if dir.join("scope-request.json").try_exists().unwrap_or(true) {
            Err(CLARIFY.into())
        } else {
            Ok(None)
        };
    };
    let token = scope["requestId"]
        .as_str()
        .filter(|s| s.len() == 32 && s.bytes().all(|b| b.is_ascii_hexdigit()))
        .ok_or(CLARIFY)?;
    if read(dir, "scope-approved.json").is_some_and(|a| a["requestId"] == token) {
        return Ok(None);
    }
    let req = read(dir, "sidecar-request.json").ok_or(CLARIFY)?;
    let targets = scope["missingTargets"]
        .as_array()
        .filter(|a| !a.is_empty())
        .ok_or(CLARIFY)?
        .iter()
        .map(|v| v.as_str().ok_or(CLARIFY))
        .collect::<Result<Vec<_>, _>>()?;
    let question = format!("确认追加修改范围{}", targets.join("、"));
    let label = if targets.len() == 1 {
        format!(
            "追加 {} 并继续",
            targets[0].rsplit_once('!').ok_or(CLARIFY)?.1
        )
    } else {
        format!("追加 {} 处并继续", targets.len())
    };
    if !req["workbookId"].is_string()
        || req["workbookId"] != scope["workbookId"]
        || scope["expectedQuestion"] != question
        || scope["expectedLabel"] != label
    {
        return Err(CLARIFY.into());
    }
    Ok(Some(scope))
}
fn question_matches(scope: &Value, request: &Value) -> bool {
    let all = &request["input"]["questions"];
    let q = &all[0];
    all.as_array().is_some_and(|a| a.len() == 1)
        && q["question"] == scope["expectedQuestion"]
        && q["multiSelect"] != true
        && q["options"].as_array().is_some_and(|a| {
            a.len() == 2 && a[0]["label"] == scope["expectedLabel"] && a[1]["label"] == "取消本轮"
        })
}
fn store_answer(dir: &Path, scope: &Value, answers: &Answers) -> Result<(), String> {
    let q = scope["expectedQuestion"].as_str().ok_or(CLARIFY)?;
    if answers.len() != 1 || answers.get(q).is_none_or(|a| scope["expectedLabel"] != *a) {
        return Ok(());
    }
    let token = json!({"requestId":scope["requestId"]});
    let mut tmp = tempfile::NamedTempFile::new_in(dir).map_err(|e| e.to_string())?;
    serde_json::to_writer(tmp.as_file_mut(), &token).map_err(|e| e.to_string())?;
    tmp.persist(dir.join("scope-approved.json"))
        .map_err(|e| e.to_string())?;
    Ok(())
}
fn writes(name: &str) -> bool {
    matches!(
        name,
        "advanced_batch"
            | "set_dashboard_filters"
            | "build_live_dashboard"
            | "polish_dashboard"
            | "manage_sheet"
            | "write_range"
            | "format_range"
            | "batch_write"
            | "batch_format"
            | "modify_pivot"
            | "create_pivot_or_table"
            | "create_chart"
            | "modify_chart"
            | "edit_range"
            | "sort_range"
            | "modify_table"
            | "manage_name"
            | "edit_validation"
            | "conditional_format"
            | "recalculate"
            | "modify_shape"
            | "filter_range"
            | "worksheet_view"
            | "sheet_layout"
            | "filter_slicer"
            | "create_slicer"
            | "excel_object"
            | "vba_upsert_module"
            | "vba_run_macro"
    )
}
fn preflight(dir: &Path, name: &str, input: &Value) -> Result<(), String> {
    if pending(dir)?.is_some() {
        return Err(CLARIFY.into());
    }
    let req = read(dir, "sidecar-request.json").ok_or(CLARIFY)?;
    let plan = read(dir, "sidecar-plan.json").ok_or(CLARIFY)?;
    if req["references"].as_array().is_some_and(|a| !a.is_empty()) {
        let targets = plan["write_targets"].as_array().ok_or(CLARIFY)?;
        if name == "set_dashboard_filters" {
            for addr in ["B3", "E3", "H3", "K3", "N3", "P3"] {
                let key = format!("{}!{addr}", input["sheet"].as_str().ok_or(CLARIFY)?);
                if input.get(addr).is_some()
                    && !targets
                        .iter()
                        .any(|v| v.as_str().is_some_and(|t| t.eq_ignore_ascii_case(&key)))
                {
                    return Err(CLARIFY.into());
                }
            }
        }
    }
    Ok(())
}
impl Session {
    pub(super) fn confirm_answer(
        &self,
        key: &str,
        request: &Value,
        answers: &Answers,
    ) -> Result<(), String> {
        if let Some(dir) = &self.turn {
            if let Some(scope) = pending(dir)? {
                if !question_matches(&scope, request)
                    || self
                        .scope_keys
                        .get(key)
                        .is_none_or(|id| scope["requestId"] != *id)
                {
                    return Err("确认范围已更改，请重新核对。".into());
                }
                store_answer(dir, &scope, answers)?;
            } else if self.scope_keys.contains_key(key) {
                return Err("确认已失效。".into());
            }
        }
        Ok(())
    }
    // true means the control frame was consumed here, so the UI must never
    // receive a second card for this same call.
    pub(super) fn route(&mut self, data: &Value) -> Result<bool, String> {
        let Some(dir) = self.turn.as_ref() else {
            return Ok(false);
        };
        if data["type"] != "control_request"
            || data["request"]["subtype"] != "can_use_tool"
            || self.interrupt.is_some()
        {
            return Ok(false);
        }
        let key = data["request_id"].as_str().ok_or(CLARIFY)?;
        let request = &data["request"];
        let full = request["tool_name"].as_str().unwrap_or("");
        let input = &request["input"];
        let deny = |reason: &str| {
            self.enqueue(json!({"type":"control_response","response":{"subtype":"success","request_id":key,"response":{"behavior":"deny","message":reason}}}))
        };
        if full == "AskUserQuestion" {
            match pending(dir) {
                Ok(Some(scope)) if question_matches(&scope, request) => {
                    self.scope_keys.insert(
                        key.into(),
                        scope["requestId"].as_str().ok_or(CLARIFY)?.into(),
                    );
                }
                Ok(None) => (),
                _ => {
                    deny("请重新读取 plan_task 的 needs_scope 结果，逐字使用 expectedQuestion、expectedLabel 和第二项「取消本轮」。")?;
                    self.pending.remove(key);
                    return Ok(true);
                }
            }
            return Ok(false);
        }
        let Some(name) = full.strip_prefix("mcp__excel-live__") else {
            return Ok(false);
        };
        if name == "vba_list_modules" {
            let req = read(dir, "sidecar-request.json");
            let state = read(dir, "vba-status.json");
            let bound = state.as_ref().filter(|v| {
                v["workbookId"].is_string()
                    && req
                        .as_ref()
                        .is_some_and(|r| r["workbookId"] == v["workbookId"])
            });
            if !bound.is_some_and(|v| v["hasVbProject"] == true) {
                deny(if bound.is_some_and(|v| v["hasVbProject"] == false) {
                    "no_project，当前工作簿没有 VBA 工程，不读取源码。"
                } else {
                    "请先调用 vba_project_status，确认存在 VBA 工程后再请求源码。"
                })?;
                self.pending.remove(key);
                return Ok(true);
            }
        }
        if writes(name)
            && !(name == "excel_object"
                && matches!(input["action"].as_str(), Some("get" | "capabilities")))
        {
            if let Err(message) = preflight(dir, name, input) {
                deny(&message)?;
                self.pending.remove(key);
                crate::execution_log::record("permission.preflight_block", json!({"id":self.id}));
                return Ok(true);
            }
        }
        if self.busy && self.copy_access && policy::copy_permitted(full, input) {
            self.respond(key, true, None, "once")?;
            crate::execution_log::record("permission.copy_allow", json!({"id":self.id}));
            return Ok(true);
        }
        Ok(false)
    }
}
