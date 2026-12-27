//! Runs `sh -c` commands for the Unix backends.

use std::process::Stdio;
use std::sync::{Arc, Mutex};
use std::time::Duration;

use rustix::process::{Pid, Signal, kill_process_group};
use tokio::io::{AsyncRead, AsyncReadExt};
use tokio::process::Command;
use tokio::task::JoinHandle;

use crate::{CuError, CuResult, ExecResult};

/// How long to wait for more output after the shell has ended.
///
/// A program started with `&` keeps the output open for as long as it runs.
const OUTPUT_GRACE: Duration = Duration::from_millis(500);

/// Kills the process group of a shell that has not ended yet.
struct GroupGuard(Option<Pid>);

impl Drop for GroupGuard {
    fn drop(&mut self) {
        if let Some(pgid) = self.0 {
            let _ = kill_process_group(pgid, Signal::KILL);
        }
    }
}

/// Collects one output stream until it closes.
struct Output {
    data: Arc<Mutex<Vec<u8>>>,
    task: JoinHandle<()>,
}

impl Output {
    fn collect(stream: Option<impl AsyncRead + Unpin + Send + 'static>) -> Self {
        let data = Arc::new(Mutex::new(Vec::new()));
        let sink = Arc::clone(&data);
        let task = tokio::spawn(async move {
            let Some(mut stream) = stream else { return };
            let mut buf = [0u8; 8192];
            while let Ok(n @ 1..) = stream.read(&mut buf).await {
                sink.lock()
                    .unwrap_or_else(|e| e.into_inner())
                    .extend_from_slice(&buf[..n]);
            }
        });
        Self { data, task }
    }

    fn text(&self) -> String {
        String::from_utf8_lossy(&self.data.lock().unwrap_or_else(|e| e.into_inner())).into_owned()
    }
}

impl Drop for Output {
    fn drop(&mut self) {
        self.task.abort();
    }
}

/// Runs `command` with `sh -c` and returns its output and exit code.
///
/// After `timeout`, or when the future is dropped, the shell and the processes it started are
/// killed. A program that the shell left in the background when it ended keeps running.
pub async fn run_shell(command: &str, timeout: Duration) -> CuResult<ExecResult> {
    let mut child = Command::new("sh")
        .arg("-c")
        .arg(command)
        .stdin(Stdio::null())
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .process_group(0)
        .kill_on_drop(true)
        .spawn()
        .map_err(|e| CuError::Backend(format!("failed to execute shell command: {e}")))?;
    let mut guard = GroupGuard(
        child
            .id()
            .and_then(|pid| i32::try_from(pid).ok())
            .and_then(Pid::from_raw),
    );
    let mut stdout = Output::collect(child.stdout.take());
    let mut stderr = Output::collect(child.stderr.take());

    let status = tokio::time::timeout(timeout, child.wait())
        .await
        .map_err(|_| {
            CuError::Backend(format!(
                "shell command timed out after {}s",
                timeout.as_secs()
            ))
        })?
        .map_err(|e| CuError::Backend(format!("failed to execute shell command: {e}")))?;
    guard.0 = None;

    let _ = tokio::time::timeout(OUTPUT_GRACE, async {
        let _ = (&mut stdout.task).await;
        let _ = (&mut stderr.task).await;
    })
    .await;

    Ok(ExecResult {
        status: if status.success() { "ok" } else { "error" }.to_string(),
        output: stdout.text(),
        error: stderr.text(),
        returncode: status.code().unwrap_or(-1),
    })
}

#[cfg(test)]
mod tests {
    use std::time::Instant;

    use super::*;

    #[tokio::test]
    async fn returns_output_and_exit_code() {
        let res = run_shell("echo out; echo err >&2; exit 3", Duration::from_secs(30))
            .await
            .expect("runs");
        assert_eq!(
            (res.output.as_str(), res.error.as_str(), res.returncode),
            ("out\n", "err\n", 3)
        );
        assert_eq!(res.status, "error");
    }

    #[tokio::test]
    async fn a_timeout_kills_the_processes_the_shell_started() {
        let pid_file =
            std::env::temp_dir().join(format!("axp-cu-shell-{}.pid", std::process::id()));
        let command = format!("sleep 300 & echo $! > '{}'; wait", pid_file.display());
        run_shell(&command, Duration::from_secs(2))
            .await
            .expect_err("times out");
        let pid = std::fs::read_to_string(&pid_file).expect("pid of the child");
        let _ = std::fs::remove_file(&pid_file);
        let pid = Pid::from_raw(pid.trim().parse().expect("number")).expect("pid");

        let deadline = Instant::now() + Duration::from_secs(10);
        while rustix::process::test_kill_process(pid).is_ok() {
            assert!(Instant::now() < deadline, "the child is still running");
            tokio::time::sleep(Duration::from_millis(20)).await;
        }
    }

    #[tokio::test]
    async fn a_background_program_does_not_block_the_result() {
        let start = Instant::now();
        let res = run_shell("sleep 20 & echo started", Duration::from_secs(60))
            .await
            .expect("runs");
        assert_eq!(res.output, "started\n");
        assert!(start.elapsed() < Duration::from_secs(15));
    }
}
