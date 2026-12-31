//! Process-local Claude rules. Never trust a permission suggestion, an MCP
//! annotation or a WebView-supplied tool name as evidence that a tool is safe.
use serde::{Deserialize, Serialize};
use serde_json::{json, Value};
use std::{
    collections::{BTreeMap, BTreeSet},
    fs,
    io::Write,
    path::{Path, PathBuf},
};

const PREFIX: &str = "mcp__excel-live__";
const REGULAR: &[&str] = &[
    "get_active_context",
    "read_range",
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
    "verify_report",
    "check_presentation",
    "vba_project_status",
    // manage_sheet's schema is create, duplicate, rename or move. No deletion.
    "manage_sheet",
    "format_range",
    "batch_write",
    "batch_format",
    "create_chart",
    "modify_chart",
    "create_pivot_or_table",
    "filter_range",
    "worksheet_view",
    "sheet_layout",
    "filter_slicer",
    "create_slicer",
];
// Mixed tools stay here even when a particular call looks harmless. For example
// write_range may replace populated cells, while batch_write enforces blanks.
const REVIEW: &[&str] = &[
    "advanced_batch",
    "set_dashboard_filters",
    "build_live_dashboard",
    "polish_dashboard",
    "write_range",
    "modify_pivot",
    "edit_range",
    "sort_range",
    "modify_table",
    "manage_name",
    "edit_validation",
    "conditional_format",
    "recalculate",
    "modify_shape",
    "save_workbook_copy",
    "export_sheet_pdf",
    "vba_list_modules",
    "vba_upsert_module",
    "vba_run_macro",
    "excel_object",
];
const INVALID: &str = "授权文件 Excel_Permissions.json 无效。请检查或移出该文件后重连。";
// This capability is never serialized or converted to CLI permission rules.
// Even a user-approved copy is not permission to use a shell, files or VBA.
pub fn copy_permitted(full: &str, input: &Value) -> bool {
    if !input.is_object() {
        return false;
    }
    let Some(name) = full.strip_prefix(PREFIX) else {
        return false;
    };
    match name {
        "excel_object" => matches!(
            input["action"].as_str(),
            Some("capabilities" | "get" | "set" | "call")
        ),
        "advanced_batch" => input.get("restricted_ps").is_none() && input["steps"].is_array(),
        "set_dashboard_filters"
        | "build_live_dashboard"
        | "polish_dashboard"
        | "write_range"
        | "modify_pivot"
        | "edit_range"
        | "sort_range"
        | "modify_table"
        | "manage_name"
        | "edit_validation"
        | "conditional_format"
        | "recalculate"
        | "modify_shape" => true,
        _ => REGULAR.contains(&name),
    }
}
pub fn rememberable(full: &str) -> bool {
    full.strip_prefix(PREFIX)
        .is_some_and(|s| REGULAR.contains(&s))
}

#[derive(Clone, Serialize, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Rules {
    pub auto_mode: bool,
    pub regular_excel: bool,
    pub always: BTreeSet<String>,
}
impl Default for Rules {
    fn default() -> Self {
        Self {
            auto_mode: true,
            regular_excel: true,
            always: BTreeSet::new(),
        }
    }
}

#[derive(Default, Clone)]
pub struct Policy {
    path: PathBuf,
    rules: Rules,
    session: BTreeSet<String>,
    requested: Option<(bool, bool)>,
    effective: String,
    version: String,
    model: String,
    models: BTreeMap<String, bool>,
}
impl Policy {
    pub fn load(workspace: &Path) -> Result<Self, String> {
        let path = workspace.with_file_name("Excel_Permissions.json");
        let rules: Rules = match fs::read(&path) {
            Ok(data) if data.len() <= 16384 => {
                serde_json::from_slice(&data).map_err(|_| INVALID)?
            }
            Err(e) if e.kind() == std::io::ErrorKind::NotFound => Rules::default(),
            _ => return Err(INVALID.into()),
        };
        if !rules.always.iter().all(|s| REGULAR.contains(&s.as_str())) {
            return Err(INVALID.into());
        }
        Ok(Self {
            rules,
            path,
            ..Default::default()
        })
    }
    fn save(&self, rules: &Rules) -> Result<(), String> {
        let dir = self.path.parent().ok_or(INVALID)?;
        let mut f = tempfile::NamedTempFile::new_in(dir).map_err(|e| e.to_string())?;
        let bytes = serde_json::to_vec_pretty(rules).map_err(|e| e.to_string())?;
        f.write_all(&bytes)
            .and_then(|_| f.as_file().sync_all())
            .map_err(|e| e.to_string())?;
        f.persist(&self.path).map_err(|e| e.to_string())?;
        Ok(())
    }
    pub fn configure(&mut self, rules: Rules, session: BTreeSet<String>) -> Result<Value, String> {
        if !session.is_subset(&self.session) || !rules.always.is_subset(&self.rules.always) {
            return Err("只能通过待处理的授权请求新增规则。".into());
        }
        self.save(&rules)?;
        self.rules = rules;
        self.session = session;
        Ok(self.report())
    }
    pub fn inherit(&mut self, old: &Self) {
        self.session.clone_from(&old.session);
    }
    pub fn args(&mut self) -> Vec<String> {
        self.requested = Some((self.rules.auto_mode, self.rules.regular_excel));
        let mut args = vec![
            "--permission-mode".into(),
            if self.rules.auto_mode {
                "auto"
            } else {
                "default"
            }
            .into(),
        ];
        let allowed: Vec<_> = REGULAR
            .iter()
            .copied()
            .filter(|s| {
                self.rules.regular_excel
                    || self.rules.always.contains(*s)
                    || self.session.contains(*s)
            })
            .map(|s| format!("{PREFIX}{s}"))
            .chain([format!("{PREFIX}plan_task")])
            .collect();
        if !allowed.is_empty() {
            args.push("--allowedTools".into());
            args.extend(allowed);
        }
        let mut ask = vec![
            "Bash".to_owned(),
            "PowerShell".to_owned(),
            "Write".to_owned(),
            "Edit".to_owned(),
            "NotebookEdit".to_owned(),
        ];
        ask.extend(REVIEW.iter().map(|s| format!("{PREFIX}{s}")));
        args.push("--settings".into());
        args.push(
            json!({"permissions":{"ask":ask},"sandbox":{"autoAllowBashIfSandboxed":false}})
                .to_string(),
        );
        args
    }
    // The scope follows the native pending request, never a tool name from IPC.
    pub fn grant(&mut self, tool: &str, scope: &str) -> Result<Value, String> {
        if !rememberable(tool) || !matches!(scope, "session" | "always") {
            return Err("该工具只能单次授权。".into());
        }
        let short = &tool[PREFIX.len()..];
        if scope == "always" {
            let mut rules = self.rules.clone();
            rules.always.insert(short.to_owned());
            self.save(&rules)?;
            self.rules = rules;
            self.session.remove(short);
        } else if !self.rules.always.contains(short) {
            self.session.insert(short.to_owned());
        }
        // Persistence is Sidecar-local. Claude only receives a session rule, never
        // userSettings/projectSettings or unverified permission_suggestions.
        Ok(
            json!([{"type":"addRules","rules":[{"toolName":tool}],"behavior":"allow","destination":"session"}]),
        )
    }
    pub fn observe(&mut self, data: &Value) -> bool {
        let mode = if data["type"] == "control_response"
            && data["response"]["request_id"] == "initialize"
            && data["response"]["subtype"] == "success"
        {
            let init = &data["response"]["response"];
            self.version = clean(&init["claude_code_version"]);
            if let Some(models) = init["models"].as_array() {
                for m in models {
                    if let Some(ok) = m["supportsAutoMode"].as_bool() {
                        for k in ["value", "resolvedModel"] {
                            if let Some(name) = m[k].as_str() {
                                self.models.insert(name.to_owned(), ok);
                            }
                        }
                    }
                }
            }
            &init["current_permission_mode"]
        } else if data["type"] == "system"
            && (data["subtype"] == "init" || data["subtype"] == "status")
        {
            let model = clean(&data["model"]);
            if !model.is_empty() {
                self.model = model
            }
            &data["permissionMode"]
        } else {
            return false;
        };
        let mode = clean(mode);
        if !mode.is_empty() {
            self.effective = mode;
        }
        true
    }
    pub fn report(&self) -> Value {
        let requested = self
            .requested
            .unwrap_or((self.rules.auto_mode, self.rules.regular_excel));
        let mut reason = String::new();
        if requested.0 && !self.effective.is_empty() && self.effective != "auto" {
            reason.push_str("Auto 未生效，当前按 CLI 返回的模式运行。请检查模型、账户与组织策略。");
        }
        if requested.0 && self.models.get(&self.model) == Some(&false) {
            reason.push_str("CLI 报告当前模型不支持 Auto。");
        }
        if requested != (self.rules.auto_mode, self.rules.regular_excel) {
            reason.push_str("启动设置已更改，重新连接后生效。");
        }
        json!({"autoMode":self.rules.auto_mode,"regularExcel":self.rules.regular_excel,"always":self.rules.always,
           "session":self.session,"effectiveMode":if self.effective.is_empty(){"unknown"}else{&self.effective},
           "cliVersion":self.version,"model":self.model,"reason":reason})
    }
}
fn clean(v: &Value) -> String {
    v.as_str()
        .filter(|s| s.len() <= 160 && !s.chars().any(char::is_control))
        .unwrap_or_default()
        .into()
}
#[cfg(test)]
mod tests {
    use super::*;
    // Runs the real installed CLI with a throwaway local profile. Both the
    // model and Excel are inert fixtures, no account or Office needed.
    #[test]
    #[ignore = "requires Claude Code and Node.js"]
    fn permission_cli_smoke() {
        let mut p = Policy::default();
        let mut q = Policy {
            rules: Rules {
                auto_mode: false,
                regular_excel: false,
                always: Default::default(),
            },
            ..Default::default()
        };
        let fixture = json!({"auto":p.args(),"manual":q.args(),"remember":p.grant("mcp__excel-live__read_range","session").unwrap()});
        let path = Path::new(env!("CARGO_MANIFEST_DIR")).join(file!());
        let runner = path
            .parent()
            .unwrap()
            .join("../../scripts/permission-smoke.mjs");
        assert!(std::process::Command::new("node")
            .arg(runner)
            .env("SIDECAR_TEST_POLICY", fixture.to_string())
            .status()
            .unwrap()
            .success());
    }
    #[test]
    fn default_auto_has_disjoint_exact_rules() {
        let mut p = Policy::default();
        let args = p.args();
        assert_eq!(args[1], "auto");
        let allow = &args[3..args.len() - 2];
        assert!(allow
            .iter()
            .all(|s| (rememberable(s) || s == "mcp__excel-live__plan_task") && !s.contains('*')));
        assert_eq!(allow.len(), REGULAR.len() + 1);
        assert_eq!(allow.len() + REVIEW.len(), 49);
        let settings: Value = serde_json::from_str(args.last().unwrap()).unwrap();
        for t in REVIEW {
            let f = format!("{PREFIX}{t}");
            assert!(!allow.contains(&f));
            assert!(settings["permissions"]["ask"]
                .as_array()
                .unwrap()
                .contains(&json!(f)));
        }
        assert_eq!(settings["permissions"]["ask"][0], "Bash");
        assert!(!args.join(" ").contains("skip-permissions"));
    }
    #[test]
    fn exact_grants_persist_only_for_explicit_scope() {
        let dir = tempfile::tempdir().unwrap();
        let cwd = dir.path().join("ClaudeWorkspace");
        let mut p = Policy::load(&cwd).unwrap();
        let manual = Rules {
            auto_mode: false,
            regular_excel: false,
            always: Default::default(),
        };
        p.configure(manual.clone(), Default::default()).unwrap();
        assert_eq!(&p.args()[3], "mcp__excel-live__plan_task");
        assert_eq!(p.args()[4], "--settings");
        for bad in [
            "read_range",
            "mcp__other__read_range",
            "mcp__excel-live__*",
            "mcp__excel-live__vba_run_macro",
            "mcp__excel-live__excel_object",
            "Bash",
        ] {
            assert!(p.grant(bad, "always").is_err());
        }
        p.grant("mcp__excel-live__read_range", "session").unwrap();
        p.grant("mcp__excel-live__create_chart", "always").unwrap();
        let mut q = Policy::load(&cwd).unwrap();
        assert_eq!(q.args()[1], "default");
        assert_eq!(q.report()["always"], json!(["create_chart"]));
        assert_eq!(q.report()["session"], json!([]));
        q.inherit(&p);
        assert!(q.args().contains(&"mcp__excel-live__read_range".into()));
        assert!(q
            .configure(manual.clone(), ["batch_write".into()].into())
            .is_err());
        q.configure(manual, Default::default()).unwrap();
        assert_eq!(Policy::load(&cwd).unwrap().args()[4], "--settings");
        fs::write(
            &q.path,
            r#"{"autoMode":true,"regularExcel":true,"always":["vba_run_macro"]}"#,
        )
        .unwrap();
        assert!(Policy::load(&cwd).is_err());
    }
    #[test]
    fn mode_tracks_cli_instead_of_request() {
        let mut p = Policy::default();
        p.args();
        assert_eq!(p.report()["effectiveMode"], "unknown");
        assert!(p.observe(&json!({"type":"control_response","response":{"request_id":"initialize","subtype":"success","response":{
     "current_permission_mode":"auto","claude_code_version":"2.1.358","models":[{"resolvedModel":"limited","supportsAutoMode":false}]}}})));
        assert_eq!(p.report()["effectiveMode"], "auto");
        p.observe(
            &json!({"type":"system","subtype":"init","model":"limited","permissionMode":"default"}),
        );
        assert!(p.report()["reason"].as_str().unwrap().contains("不支持"));
        assert!(!p.observe(&json!({"type":"assistant","permissionMode":"auto"})));
        assert_eq!(p.report()["effectiveMode"], "default");
    }
}
