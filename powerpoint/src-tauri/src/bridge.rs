//! One reader and one supervisor, independent of the WebView and PowerPoint STA.
//! Only the supervisor writes to the pipe. A failed operation is never replayed.
use serde_json::{json, Value};
use std::{
    collections::HashMap,
    io::{BufRead, BufReader, Write},
    path::PathBuf,
    process::{Child, ChildStdin, Command, Stdio},
    sync::{mpsc, Mutex},
    thread,
    time::{Duration, Instant},
};
use tokio::sync::oneshot;

type Reply = oneshot::Sender<Result<Value, String>>;

enum Mail {
    Invoke(String, Value, Reply),
    Received(u64, Value),
    Disconnect(u64, String),
    Quit,
}

pub struct Bridge {
    tx: mpsc::Sender<Mail>,
    thread: Mutex<Option<thread::JoinHandle<()>>>,
}

impl Bridge {
    pub fn start(push: impl Fn(Value) + Send + 'static) -> Self {
        let (tx, rx) = mpsc::channel();
        let worker_tx = tx.clone();
        let worker = thread::spawn(move || supervise(worker_tx, rx, push));
        Self {
            tx,
            thread: Mutex::new(Some(worker)),
        }
    }

    pub async fn request(&self, op: String, args: Value) -> Result<Value, String> {
        let (tx, rx) = oneshot::channel();
        self.tx
            .send(Mail::Invoke(op, args, tx))
            .map_err(|_| "连接已关闭")?;
        rx.await.map_err(|_| "PowerPoint 服务已退出")?
    }

    pub fn close(&self) {
        if let Ok(mut lock) = self.thread.lock() {
            if let Some(worker) = lock.take() {
                let _ = self.tx.send(Mail::Quit);
                let _ = worker.join();
            }
        }
    }
}

impl Drop for Bridge {
    fn drop(&mut self) {
        self.close();
    }
}

fn bridge_path() -> Result<PathBuf, String> {
    #[cfg(test)]
    if let Some(override_path) = std::env::var_os("POWERPOINT_LIVE_TEST_BRIDGE") {
        return Ok(override_path.into());
    }
    let exe = "PowerPointComBridge.exe";
    let path = std::env::current_exe()
        .map_err(|e| e.to_string())?
        .with_file_name(exe);
    if path.is_file() {
        return Ok(path);
    }
    #[cfg(debug_assertions)]
    {
        if let Some(override_path) = std::env::var_os("POWERPOINT_LIVE_BRIDGE") {
            return Ok(override_path.into());
        }
        let local = PathBuf::from(env!("CARGO_MANIFEST_DIR"))
            .join("../bridge-win/publish")
            .join(exe);
        if local.is_file() {
            return Ok(local);
        }
    }
    Err(format!("找不到 {exe}，请完整解压运行包。"))
}

struct Session {
    child: Child,
    pipe: ChildStdin,
}

fn launch(tx: mpsc::Sender<Mail>, epoch: u64) -> Result<Session, String> {
    let mut cmd = Command::new(bridge_path()?);
    #[cfg(windows)]
    {
        use std::os::windows::process::CommandExt;
        cmd.creation_flags(0x08000000); // CREATE_NO_WINDOW
    }
    let mut child = cmd
        .arg("--host")
        .stdin(Stdio::piped())
        .stdout(Stdio::piped())
        .stderr(Stdio::null())
        .spawn()
        .map_err(|e| format!("启动 PowerPoint 服务失败（{e}）"))?;
    let stdout = child.stdout.take().expect("stdout piped");
    let pipe = child.stdin.take().expect("stdin piped");
    thread::spawn(move || {
        for line in BufReader::new(stdout).lines() {
            let Ok(line) = line else { break };
            if line.trim().is_empty() {
                continue;
            }
            match serde_json::from_str::<Value>(line.trim_start_matches('\u{feff}')) {
                Ok(value) => {
                    if tx.send(Mail::Received(epoch, value)).is_err() {
                        return;
                    }
                }
                Err(_) => {
                    let _ = tx.send(Mail::Disconnect(
                        epoch,
                        "PowerPoint 服务返回的数据格式无效".into(),
                    ));
                    return;
                }
            }
        }
        let _ = tx.send(Mail::Disconnect(
            epoch,
            "PowerPoint 服务已断开。下一次操作时会重新连接，请先核对上次修改。".into(),
        ));
    });
    Ok(Session { child, pipe })
}

fn shutdown(Session { mut child, pipe }: Session) {
    // Closing stdin allows the STA to release COM objects on the correct thread.
    drop(pipe);
    let deadline = Instant::now() + Duration::from_millis(2500);
    while Instant::now() < deadline {
        if let Ok(Some(_)) = child.try_wait() {
            return;
        }
        thread::sleep(Duration::from_millis(50));
    }
    // This handle only belongs to our bridge, never to an Office process.
    let _ = child.kill();
    let _ = child.wait();
}

fn resolve(pending: &mut HashMap<String, Reply>, message: Value, push: &impl Fn(Value)) {
    if let Some(id) = message["id"].as_str() {
        if let Some(reply) = pending.remove(id) {
            let result = if message["ok"] == true {
                Ok(message["result"].clone())
            } else {
                Err(message["error"].as_str().unwrap_or("执行失败").to_owned())
            };
            let _ = reply.send(result);
        }
    } else if message["event"].is_string() {
        push(message);
    }
}

fn supervise(tx: mpsc::Sender<Mail>, rx: mpsc::Receiver<Mail>, push: impl Fn(Value)) {
    let mut epoch = 1;
    let mut session = launch(tx.clone(), epoch).ok();
    let mut serial: u64 = 0;
    let mut pending: HashMap<String, Reply> = HashMap::new();
    while let Ok(mail) = rx.recv() {
        let reason = match mail {
            Mail::Quit => break,
            Mail::Invoke(op, args, response) => {
                if session.is_none() {
                    epoch += 1;
                    match launch(tx.clone(), epoch) {
                        Err(e) => {
                            let _ = response.send(Err(e));
                            continue;
                        }
                        Ok(worker) => {
                            session = Some(worker);
                        }
                    }
                }
                serial += 1;
                let id = format!("{epoch}-{serial}");
                let packet = json!({"id":id,"op":op,"args":args});
                pending.insert(id, response);
                let pipe = &mut session.as_mut().unwrap().pipe;
                if writeln!(pipe, "{packet}")
                    .and_then(|_| pipe.flush())
                    .is_ok()
                {
                    continue;
                }
                "PowerPoint 服务写入失败，请核对幻灯片后重试。".to_owned()
            }
            Mail::Received(n, message) if n == epoch => {
                resolve(&mut pending, message, &push);
                continue;
            }
            Mail::Disconnect(n, reason) if n == epoch && session.is_some() => reason,
            _ => continue, // a previous reader is shutting down
        };
        for (_, reply) in pending.drain() {
            let _ = reply.send(Err(reason.clone()));
        }
        push(json!({"event":"disconnect","data":reason}));
        if let Some(worker) = session.take() {
            shutdown(worker);
        }
    }
    if let Some(worker) = session.take() {
        shutdown(worker);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    #[ignore = "set POWERPOINT_LIVE_TEST_BRIDGE to a native PowerPointComBridge binary"]
    fn bridge_process_smoke() {
        let native =
            std::env::var_os("POWERPOINT_LIVE_TEST_BRIDGE").expect("select a native bridge");
        assert!(PathBuf::from(native).is_file());
        let rt = tokio::runtime::Builder::new_current_thread()
            .enable_time()
            .build()
            .unwrap();
        let service = Bridge::start(|_| {});
        rt.block_on(async {
            let ask = |op: &str, args: Value| {
                tokio::time::timeout(
                    Duration::from_secs(10),
                    service.request(op.to_string(), args),
                )
            };
            let result = ask("status", json!({})).await.unwrap().unwrap();
            assert_eq!(result["bound"], false);
            assert!(result["tools"].as_u64().unwrap() > 0);
            let error = ask("chat", json!({"prompt":""}))
                .await
                .unwrap()
                .unwrap_err();
            assert!(error.contains("问题"));
            let cancel = ask("cancel", json!({})).await.unwrap().unwrap();
            assert_eq!(cancel["cancelled"], true);
        });
        service.close();
        assert!(rt
            .block_on(service.request("status".into(), json!({})))
            .is_err());
    }
    #[test]
    fn out_of_order_replies_and_push_are_independent() {
        let (a, mut ar) = oneshot::channel();
        let (b, mut br) = oneshot::channel();
        let mut requests = HashMap::from([("a".into(), a), ("b".into(), b)]);
        let pushes = std::cell::RefCell::new(Vec::new());
        let emit = |msg| pushes.borrow_mut().push(msg);
        resolve(
            &mut requests,
            json!({"event":"selection","data":"中文"}),
            &emit,
        );
        resolve(
            &mut requests,
            json!({"id":"b","ok":false,"error":"只读"}),
            &emit,
        );
        resolve(
            &mut requests,
            json!({"id":"a","ok":true,"result":{"data":42}}),
            &emit,
        );
        resolve(
            &mut requests,
            json!({"id":"a","ok":true,"result":null}),
            &emit,
        );
        assert_eq!(ar.try_recv().unwrap().unwrap()["data"], 42);
        assert_eq!(br.try_recv().unwrap().unwrap_err(), "只读");
        assert_eq!(pushes.borrow().len(), 1);
        assert_eq!(pushes.borrow()[0]["data"], "中文");
        assert!(requests.is_empty());
    }
}
