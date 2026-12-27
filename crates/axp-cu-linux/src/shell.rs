use std::time::Duration;

use axp_cu_core::{CuError, CuResult, ExecResult};

/// Default timeout for local shell command execution.
pub const SHELL_TIMEOUT: Duration = Duration::from_secs(60);

/// Executes `command` locally via `sh -c` with a 60-second timeout.
pub async fn exec_local_shell(command: &str) -> CuResult<ExecResult> {
    if command.trim().is_empty() {
        return Err(CuError::InvalidInput(
            "shell command must not be empty".to_string(),
        ));
    }
    if command.contains('\0') {
        return Err(CuError::InvalidInput(
            "shell command must not contain NUL bytes".to_string(),
        ));
    }

    #[cfg(unix)]
    {
        axp_cu_core::run_shell(command, SHELL_TIMEOUT).await
    }
    #[cfg(not(unix))]
    {
        Err(CuError::Backend("axp-cu-linux requires Linux".into()))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[cfg(unix)]
    #[tokio::test]
    async fn executes_local_shell_command() {
        let res = exec_local_shell("echo axp-linux-ok").await.unwrap();
        assert_eq!(res.status, "ok");
        assert_eq!(res.returncode, 0);
        assert_eq!(res.output.trim(), "axp-linux-ok");
        assert!(res.error.is_empty());
    }

    #[tokio::test]
    async fn rejects_empty_shell_command() {
        assert!(exec_local_shell("   ").await.is_err());
    }
}
