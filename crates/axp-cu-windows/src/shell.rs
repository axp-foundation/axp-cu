use axp_cu_core::{CuError, CuResult, ExecResult};
use base64::Engine as _;

/// PowerShell executable name on Windows.
pub const POWERSHELL_BIN: &str = "powershell";

/// Encodes a PowerShell script as UTF-16LE base64 for `-EncodedCommand`.
#[must_use]
pub(crate) fn encode_utf16le_base64(script: &str) -> String {
    let bytes: Vec<u8> = script.encode_utf16().flat_map(u16::to_le_bytes).collect();
    base64::engine::general_purpose::STANDARD.encode(&bytes)
}

#[cfg(not(target_os = "windows"))]
pub(crate) const WINDOWS_ONLY_ERROR: &str = "axp-cu-windows requires Windows";

#[cfg(target_os = "windows")]
const DEFAULT_POWERSHELL_TIMEOUT_SECS: u64 = 30;

/// Win32 process creation flag that suppresses spawning a console window.
#[cfg(target_os = "windows")]
pub(crate) const CREATE_NO_WINDOW: u32 = 0x0800_0000;

/// Returns the standard non-interactive PowerShell invocation arguments.
#[must_use]
pub fn powershell_args(command: &str) -> [&str; 4] {
    ["-NoProfile", "-NonInteractive", "-Command", command]
}

/// Builds a PowerShell `Command` configured with `CREATE_NO_WINDOW` so spawning
/// never flashes a console window.
#[cfg(target_os = "windows")]
pub(crate) fn powershell_command() -> tokio::process::Command {
    let mut cmd = tokio::process::Command::new(POWERSHELL_BIN);
    cmd.creation_flags(CREATE_NO_WINDOW);
    cmd
}

/// Longest script passed as an argument. A Windows command line holds 32,767 characters.
#[cfg(any(test, target_os = "windows"))]
const MAX_SCRIPT_ARG_CHARS: usize = 32_000;

/// Runs the script that PowerShell receives through its standard input.
#[cfg(target_os = "windows")]
const RUN_SCRIPT_FROM_STDIN: &str = ". ([scriptblock]::Create([Text.Encoding]::UTF8.GetString([Convert]::FromBase64String([Console]::In.ReadToEnd()))))";

/// Returns whether `script` still fits on a command line once quotes and backslashes are escaped.
#[cfg(any(test, target_os = "windows"))]
fn fits_command_line(script: &str) -> bool {
    let escapes = script.matches(['"', '\\']).count();
    script.encode_utf16().count() + escapes <= MAX_SCRIPT_ARG_CHARS
}

#[cfg(target_os = "windows")]
async fn powershell_output(script: &str) -> std::io::Result<std::process::Output> {
    use tokio::io::AsyncWriteExt as _;

    let mut cmd = powershell_command();
    cmd.kill_on_drop(true);
    if fits_command_line(script) {
        return cmd.args(powershell_args(script)).output().await;
    }
    // `-Command` exits with 1 when the last command failed. A script block does not pass that on.
    let input = base64::engine::general_purpose::STANDARD
        .encode(format!("{script}\nif (-not $?) {{ exit 1 }}"));
    let mut child = cmd
        .args(powershell_args(RUN_SCRIPT_FROM_STDIN))
        .stdin(std::process::Stdio::piped())
        .stdout(std::process::Stdio::piped())
        .stderr(std::process::Stdio::piped())
        .spawn()?;
    if let Some(mut stdin) = child.stdin.take() {
        stdin.write_all(input.as_bytes()).await?;
    }
    child.wait_with_output().await
}

#[cfg(target_os = "windows")]
pub(crate) async fn run_powershell(script: &str, timeout_secs: u64) -> CuResult<ExecResult> {
    use std::time::Duration;

    let fut = powershell_output(script);

    let output = tokio::time::timeout(Duration::from_secs(timeout_secs), fut)
        .await
        .map_err(|_| CuError::Backend("powershell command timed out".to_string()))?
        .map_err(|e| CuError::Backend(format!("failed to spawn powershell: {e}")))?;

    let returncode = output.status.code().unwrap_or(-1);
    let status = if returncode == 0 { "ok" } else { "error" };
    Ok(ExecResult {
        status: status.to_string(),
        output: String::from_utf8_lossy(&output.stdout).into_owned(),
        error: String::from_utf8_lossy(&output.stderr).into_owned(),
        returncode,
    })
}

/// Executes a PowerShell command on Windows.
pub async fn exec_shell(command: &str) -> CuResult<ExecResult> {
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

    #[cfg(target_os = "windows")]
    {
        run_powershell(command, DEFAULT_POWERSHELL_TIMEOUT_SECS).await
    }

    #[cfg(not(target_os = "windows"))]
    {
        Err(CuError::Backend(WINDOWS_ONLY_ERROR.to_string()))
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn builds_non_interactive_powershell_args() {
        let args = powershell_args("Get-Date");
        assert_eq!(
            args,
            ["-NoProfile", "-NonInteractive", "-Command", "Get-Date"]
        );
    }

    #[test]
    fn long_scripts_do_not_fit_the_command_line() {
        assert!(fits_command_line(&"a".repeat(MAX_SCRIPT_ARG_CHARS)));
        assert!(!fits_command_line(&"a".repeat(MAX_SCRIPT_ARG_CHARS + 1)));
        assert!(!fits_command_line(&"\"".repeat(20_000)));
        assert!(!fits_command_line(&"\u{1f680}".repeat(20_000)));
    }

    #[cfg(target_os = "windows")]
    #[tokio::test]
    async fn runs_scripts_longer_than_a_command_line() {
        let text = "\u{e9}\u{4f60}\"\\".repeat(25_000);
        let res = exec_shell(&format!("('{text}').Length")).await.unwrap();
        assert_eq!((res.output.trim(), res.returncode), ("100000", 0));
        for (last, code) in [("Get-Item C:/no-such-file", 1), ("exit 3", 3), ("'ok'", 0)] {
            let res = exec_shell(&format!("$null = '{text}'; {last}"))
                .await
                .unwrap();
            assert_eq!(res.returncode, code, "{last}");
        }
    }

    #[tokio::test]
    async fn rejects_empty_shell_command() {
        let err = exec_shell("   ").await.unwrap_err();
        assert!(matches!(err, CuError::InvalidInput(_)));
    }

    #[cfg(not(target_os = "windows"))]
    #[tokio::test]
    async fn non_windows_returns_backend_error() {
        let err = exec_shell("Write-Output ok").await.unwrap_err();
        assert!(matches!(err, CuError::Backend(msg) if msg == WINDOWS_ONLY_ERROR));
    }
}
