//! One turn = one local COM journal, at most one pre-write workbook image,
//! and the Claude assistant message that ended that turn. No text replay.
use serde_json::{json, Value};
use std::{
    fs,
    path::{Path, PathBuf},
    process::Command,
    sync::atomic::{AtomicU64, Ordering},
};

static NEXT: AtomicU64 = AtomicU64::new(1);
const NO_TURN: &str = "当前对话没有可回退的轮次。";
const OTHER: &str = "当前工作簿与该轮操作对象不同。请先切回原工作簿。";

#[derive(Clone, Debug, Default)]
pub struct History {
    id: u32,
    active: bool,
    turns: Vec<Turn>,
}
#[derive(Clone, Debug)]
struct Turn {
    key: u64,
    hwnd: isize,
    name: Option<String>,
    path: PathBuf,
    anchor: Option<(String, String)>,
    rebound: bool,
    snapshot_seen: bool,
}

#[derive(Clone)]
pub struct Plan {
    pub key: u64,
    pub hwnd: isize,
    pub name: Option<String>,
    pub binding: Option<PathBuf>,
    pub snapshot: Option<PathBuf>,
    pub preview: Value,
    anchor: Option<(String, String)>,
}

fn uuid(s: &str) -> bool {
    s.len() == 36
        && s.bytes().enumerate().all(|(i, b)| {
            if matches!(i, 8 | 13 | 18 | 23) {
                b == b'-'
            } else {
                b.is_ascii_hexdigit()
            }
        })
}

fn operations(root: &Path) -> Result<Vec<Value>, String> {
    let journal = root.join("journal.jsonl");
    if !journal.try_exists().map_err(|e| e.to_string())? {
        return Ok(vec![]);
    }
    let meta = fs::symlink_metadata(&journal).map_err(|e| e.to_string())?;
    if !meta.is_file() || meta.len() > 16 * 1024 * 1024 {
        return Err("操作记录不可用或过大。".into());
    }
    fs::read_to_string(&journal)
        .map_err(|e| e.to_string())?
        .trim_start_matches('\u{feff}')
        .lines()
        .filter(|l| !l.trim().is_empty())
        .map(|l| {
            let value: Value =
                serde_json::from_str(l).map_err(|_| "操作记录不完整，请等待执行结束。")?;
            if !value["seq"].is_u64()
                || !value["tool"].is_string()
                || !value["mutating"].is_boolean()
                || !matches!(
                    value["phase"].as_str(),
                    Some("started" | "succeeded" | "failed")
                )
            {
                return Err("操作记录格式不匹配。".into());
            }
            Ok(value)
        })
        .collect()
}
// Match TurnJournal.ProofOf without transmitting workbook data. Detect a
// lost, incomplete or replaced file even between the preview and confirmation.
fn snapshot_proof(root: &Path, meta: &fs::Metadata) -> Result<String, String> {
    let invalid = "快照凭据异常，已停止回退。";
    let binding = fs::read_to_string(root.join("binding.id")).map_err(|_| invalid)?;
    if binding.len() != 64 || !binding.bytes().all(|c| c.is_ascii_hexdigit()) {
        return Err(invalid.into());
    }
    // .NET DateTime UTC ticks start at 0001-01-01, in 100 ns units.
    let modified = meta
        .modified()
        .map_err(|_| invalid)?
        .duration_since(std::time::UNIX_EPOCH)
        .map_err(|_| invalid)?;
    let ticks = 621_355_968_000_000_000u128 + modified.as_nanos() / 100;
    Ok(format!("{binding}:{}:{ticks}", meta.len()))
}
fn snapshot(root: &Path) -> Result<Option<PathBuf>, String> {
    let mut found = None;
    for ext in ["xlsx", "xlsm", "xlsb", "xls"] {
        let p = root.join("before").with_extension(ext);
        if !p.try_exists().map_err(|e| e.to_string())? {
            continue;
        }
        let meta = fs::symlink_metadata(&p).map_err(|e| e.to_string())?;
        if found.is_some()
            || !meta.is_file()
            || meta.len() == 0
            || p.canonicalize().ok().as_deref().and_then(Path::parent)
                != Some(root.canonicalize().map_err(|e| e.to_string())?.as_path())
        {
            return Err("快照异常或存在多个版本，已停止回退。".into());
        }
        let proof = fs::read_to_string(root.join("snapshot.id"))
            .map_err(|_| "快照缺少凭据，已停止回退。")?;
        if proof != snapshot_proof(root, &meta)? {
            return Err("快照已变化，已停止回退。".into());
        }
        found = Some(p);
    }
    if found.is_none()
        && root
            .join("snapshot.id")
            .try_exists()
            .map_err(|e| e.to_string())?
    {
        return Err("找不到写入前的快照，已停止回退。".into());
    }
    Ok(found)
}
impl History {
    pub fn reset(&mut self, id: u32) {
        *self = Self {
            id,
            ..Self::default()
        };
    }
    pub fn busy(&self) -> bool {
        self.active
    }
    // Reserve the directory before enqueuing. The I/O worker cannot observe
    // the model's response until the caller releases this history mutex.
    pub fn begin(
        &mut self,
        root: &Path,
        id: u32,
        hwnd: isize,
        name: Option<&str>,
        send: impl FnOnce(&Path) -> Result<(), String>,
    ) -> Result<u64, String> {
        if id != self.id || self.active {
            return Err("会话已切换或上轮尚未结束。".into());
        }
        let key = NEXT.fetch_add(1, Ordering::Relaxed);
        let path = root.join(key.to_string());
        fs::create_dir(&path).map_err(|e| format!("无法创建回退目录：{e}"))?;
        let next = root.join("current.next");
        let result = fs::write(&next, key.to_string())
            .and_then(|_| fs::rename(&next, root.join("current.txt")))
            .map_err(|e| format!("无法切换本轮操作记录：{e}"))
            .and_then(|_| send(&path));
        if let Err(e) = result {
            let _ = fs::remove_file(path.join("sidecar-request.json"));
            let _ = fs::remove_dir(&path);
            return Err(e);
        }
        self.turns.push(Turn {
            key,
            hwnd,
            name: name.map(str::to_owned),
            path,
            anchor: None,
            rebound: false,
            snapshot_seen: false,
        });
        self.active = true;
        Ok(key)
    }
    pub fn observe(
        &mut self,
        id: u32,
        packet: &Value,
    ) -> Option<(u64, Result<Vec<Value>, String>)> {
        if !self.active || self.id != id {
            return None;
        }
        let t = self.turns.last_mut()?;
        let data = &packet["data"];
        if data["type"] == "assistant" && data["parent_tool_use_id"].is_null() {
            if let (Some(session), Some(at)) = (data["session_id"].as_str(), data["uuid"].as_str())
            {
                if uuid(session) && uuid(at) {
                    t.anchor = Some((session.into(), at.into()));
                }
            }
        }
        if data["type"] == "result" || packet["event"] == "exit" {
            self.active = false;
            t.snapshot_seen = !matches!(snapshot(&t.path), Ok(None));
            return Some((t.key, operations(&t.path)));
        }
        None
    }
    pub fn plan(&self, id: u32, hwnd: isize, current: Option<&str>) -> Result<Plan, String> {
        if id != self.id {
            return Err("会话已切换。".into());
        }
        if self.active {
            return Err("请先等待执行结束。".into());
        }
        let (t, earlier) = self.turns.split_last().ok_or(NO_TURN)?;
        let ops = operations(&t.path)?;
        let before = snapshot(&t.path)?;
        if before.is_none()
            && (t.snapshot_seen
                || ops
                    .iter()
                    .any(|v| v["mutating"] == true && v["phase"] == "succeeded"))
        {
            return Err("写入前的快照已丢失，无法安全回退。".into());
        }
        if before.is_some()
            && (t.hwnd == 0
                || t.hwnd != hwnd
                || current.zip(t.name.as_deref()).is_some_and(|(a, b)| a != b))
        {
            return Err(OTHER.into());
        }
        let anchor = match earlier.last() {
            None => None,
            Some(last) => Some(
                last.anchor
                    .clone()
                    .ok_or("上一轮缺少 Claude 消息定位信息，无法安全重建会话。")?,
            ),
        };
        let risky = ops
            .iter()
            .any(|v| v["risk"] == "external" || v["tool"] == "vba_run_macro");
        let mut preview = json!({"turnId":t.key,"hasSnapshot":before.is_some(),"operations":ops,"workbook":t.name});
        if risky {
            preview["warning"] =
                json!("这轮包含宏或外部操作，请另行检查已生成的文件及其他外部影响。");
        }
        Ok(Plan {
            key: t.key,
            hwnd: t.hwnd,
            name: t.name.clone(),
            binding: (!t.rebound).then(|| t.path.clone()),
            snapshot: before,
            preview,
            anchor,
        })
    }
    // Re-bind only the chain for this workbook. Another open workbook's
    // entries must never become valid just because their names coincide.
    pub fn commit(&mut self, plan: &Plan, id: u32, replacement: Option<(isize, String)>) {
        self.turns.pop();
        self.id = id;
        if let Some((handle, name)) = replacement {
            for t in self
                .turns
                .iter_mut()
                .filter(|t| t.hwnd == plan.hwnd && t.name == plan.name)
            {
                t.hwnd = handle;
                t.name = Some(name.clone());
                t.rebound = true;
            }
        }
    }
}
impl Plan {
    pub fn args(&self, cmd: &mut Command) {
        if let Some((session, at)) = &self.anchor {
            cmd.arg("--resume")
                .arg(session)
                .arg("--resume-session-at")
                .arg(at)
                .arg("--fork-session");
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    const SID: &str = "fd3017cf-a2de-4017-b12c-ee5840ac4f56";
    const A: &str = "5a9633bb-f5d7-4a0b-9756-419496ab9aa1";
    const B: &str = "bd6b3100-9309-41a8-a4d1-aa32f1f4a3a2";
    fn finish(h: &mut History, id: u32, at: &str) {
        h.observe(
            id,
            &json!({"data":{"type":"assistant","session_id":SID,"uuid":at}}),
        );
        h.observe(id, &json!({"data":{"type":"result"}}))
            .unwrap()
            .1
            .unwrap();
    }
    fn start(h: &mut History, r: &Path, id: u32, hwnd: isize, write: bool) -> PathBuf {
        let k = h.begin(r, id, hwnd, Some("raw.xlsx"), |_| Ok(())).unwrap();
        let p = r.join(k.to_string());
        assert_eq!(
            fs::read_to_string(r.join("current.txt")).unwrap(),
            k.to_string()
        );
        if write {
            fs::write(p.join("before.xlsx"), "before").unwrap();
            fs::write(p.join("binding.id"), "A".repeat(64)).unwrap();
            let meta = fs::metadata(p.join("before.xlsx")).unwrap();
            fs::write(p.join("snapshot.id"), snapshot_proof(&p, &meta).unwrap()).unwrap();
            fs::write(
                p.join("journal.jsonl"),
                r#"{"seq":1,"tool":"write_range","phase":"succeeded","mutating":true}"#,
            )
            .unwrap();
        }
        p
    }
    #[test]
    fn two_turns_undo_in_order_and_branch_at_previous_response() {
        let root = tempfile::tempdir().unwrap();
        let mut h = History::default();
        h.reset(7);
        start(&mut h, root.path(), 7, 8, true);
        finish(&mut h, 7, A);
        start(&mut h, root.path(), 7, 8, true);
        assert!(h.plan(7, 8, None).is_err());
        finish(&mut h, 7, B);
        assert!(h.plan(7, 9, None).is_err());
        assert!(h.plan(7, 8, Some("wrong.xlsx")).is_err());
        let p = h.plan(7, 8, None).unwrap();
        assert_eq!(p.preview["operations"][0]["tool"], "write_range");
        let mut cmd = Command::new("test");
        p.args(&mut cmd);
        assert_eq!(
            cmd.get_args().collect::<Vec<_>>(),
            vec!["--resume", SID, "--resume-session-at", A, "--fork-session"]
        );
        h.commit(&p, 9, Some((10, "raw.xlsx".into())));
        assert!(h.plan(7, 10, None).is_err());
        let prior = h.plan(9, 10, None).unwrap();
        assert!(prior.anchor.is_none() && prior.binding.is_none() && prior.snapshot.is_some());
        h.commit(&prior, 12, None);
        assert!(h.plan(12, 10, None).is_err());
    }
    #[test]
    fn restored_copy_can_answer_then_rewind_through_an_earlier_write() {
        let root = tempfile::tempdir().unwrap();
        let restored = tempfile::tempdir().unwrap();
        let mut h = History::default();
        h.reset(1);
        let first = start(&mut h, root.path(), 1, 21, true);
        finish(&mut h, 1, A);
        start(&mut h, root.path(), 1, 21, true);
        finish(&mut h, 1, B);
        let last = h.plan(1, 21, Some("raw.xlsx")).unwrap();
        // The original journal remains intact until a verified hand-off.
        assert_eq!(h.plan(1, 21, None).unwrap().key, last.key);
        h.commit(&last, 2, Some((22, "raw.xlsx".into())));
        assert!(h.plan(2, 21, Some("raw.xlsx")).is_err());
        start(&mut h, restored.path(), 2, 22, false);
        finish(&mut h, 2, B);
        let question = h.plan(2, 22, None).unwrap();
        assert!(question.snapshot.is_none());
        h.commit(&question, 3, None);
        let earlier = h.plan(3, 22, Some("raw.xlsx")).unwrap();
        assert_eq!(earlier.snapshot, Some(first.join("before.xlsx")));
        assert!(earlier.binding.is_none());
        h.commit(&earlier, 4, Some((23, "raw.xlsx".into())));
        assert!(h.plan(4, 23, None).is_err());
    }

    #[test]
    fn readonly_or_failed_send_cannot_revert_a_previous_write() {
        let root = tempfile::tempdir().unwrap();
        let mut h = History::default();
        h.reset(2);
        let p = start(&mut h, root.path(), 2, 11, true);
        finish(&mut h, 2, A);
        start(&mut h, root.path(), 2, 11, false);
        finish(&mut h, 2, B);
        let q = h.plan(2, 11, None).unwrap();
        assert!(q.snapshot.is_none());
        h.commit(&q, 3, None);
        assert!(h
            .begin(root.path(), 3, 11, None, |_| Err("not sent".into()))
            .is_err());
        fs::remove_file(p.join("before.xlsx")).unwrap();
        assert!(h.plan(3, 11, None).is_err());
    }
    #[test]
    fn stale_snapshot_cannot_replace_previewed_file() {
        let root = tempfile::tempdir().unwrap();
        let mut h = History::default();
        h.reset(5);
        let path = start(&mut h, root.path(), 5, 11, true);
        finish(&mut h, 5, A);
        assert!(h.plan(5, 11, None).is_ok());
        fs::write(path.join("before.xlsx"), "changed").unwrap();
        assert!(h.plan(5, 11, None).is_err());
    }
    #[test]
    fn interrupted_turn_invalid_frames_and_unknown_previous_message() {
        let root = tempfile::tempdir().unwrap();
        let mut h = History::default();
        h.reset(1);
        start(&mut h, root.path(), 1, 12, false);
        finish(&mut h, 1, "invalid");
        let p = start(&mut h, root.path(), 1, 12, true);
        assert!(h.observe(4, &json!({"event":"exit"})).is_none());
        assert!(h.busy());
        assert!(h.observe(1, &json!({"event":"exit"})).is_some());
        assert!(h.plan(1, 12, None).is_err());
        fs::write(p.join("journal.jsonl"), "{").unwrap();
        assert!(operations(&p).is_err());
    }
}
