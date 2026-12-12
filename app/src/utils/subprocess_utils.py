"""子進程執行工具模組

Subprocess execution utility module.
"""

import os
from pathlib import Path
import subprocess
import threading

from src.utils.background import TaskCancelled
from src.utils.i18n import tr
from src.utils.logger_utils import get_logger

logger = get_logger(__name__)

# 外部工具可用的執行緒數 (cutadapt --cores、blastn -num_threads 共用)。
# 兩者預設都只用單一執行緒; 實測 20 核心的機器上開滿後各快約 4 倍, 輸出逐位元組相同。
WORKER_THREADS = os.cpu_count() or 1


def run_command(
    cmd: list[str] | str,
    cwd: Path | str | None = None,
    check: bool = True,
    capture_output: bool = True,
    cancel: threading.Event | None = None,
) -> subprocess.CompletedProcess[str]:
    """執行外部命令 (處理編碼問題)

    Execute external command with encoding handling.

    Args:
        cmd (list[str] | str): 命令列表或字串 / Command list or string.
        cwd (Path | str | None): 工作目錄 / Working directory.
        check (bool): 是否在命令失敗時拋出異常 / Whether to raise exception on command failure.
        capture_output (bool): 是否捕獲輸出 / Whether to capture output.
        cancel (threading.Event | None): 給了就會邊等邊檢查, 被 set 時終止子進程並丟出 TaskCancelled;
            不給則與原本相同 (等到命令結束) / When set during the run, kill the process and raise TaskCancelled.

    Returns:
        subprocess.CompletedProcess[str]: 命令執行結果 / Command execution result.

    Raises:
        subprocess.CalledProcessError: 當 check=True 且命令失敗時 / When check=True and command fails.
        TaskCancelled: cancel 在命令執行中被 set / cancel was set while the command was running.
    """
    env = os.environ.copy()
    env["PYTHONIOENCODING"] = "utf-8"
    env["PYTHONUTF8"] = "1"

    if isinstance(cwd, Path):
        cwd = str(cwd)

    try:
        if cancel is None:
            return subprocess.run(
                cmd,
                check=check,
                capture_output=capture_output,
                text=True,
                encoding="utf-8",
                errors="replace",
                cwd=cwd,
                env=env,
            )
        return _run_cancellable(cmd, cwd, check, capture_output, env, cancel)
    except TaskCancelled:
        raise
    except subprocess.CalledProcessError as e:
        error_msg = e.stderr if hasattr(e, "stderr") and e.stderr else str(e)
        cmd_str = " ".join(cmd) if isinstance(cmd, list) else str(cmd)
        logger.error(tr("命令執行失敗：{command}", command=cmd_str))
        if error_msg:
            logger.error(tr("錯誤訊息：{message}", message=error_msg))
        raise
    except Exception as e:
        logger.error(tr("執行命令時發生未預期錯誤：{error}", error=e))
        raise


def _run_cancellable(
    cmd: list[str] | str,
    cwd: str | None,
    check: bool,
    capture_output: bool,
    env: dict[str, str],
    cancel: threading.Event,
) -> subprocess.CompletedProcess[str]:
    """可取消的 subprocess.run: 每 0.2 秒檢查一次 cancel, 被 set 就終止子進程"""
    pipe = subprocess.PIPE if capture_output else None
    with subprocess.Popen(
        cmd,
        stdout=pipe,
        stderr=pipe,
        text=True,
        encoding="utf-8",
        errors="replace",
        cwd=cwd,
        env=env,
    ) as process:
        while True:
            try:
                stdout, stderr = process.communicate(timeout=0.2)
                break
            except subprocess.TimeoutExpired:
                if cancel.is_set():
                    process.kill()
                    process.communicate()
                    raise TaskCancelled from None
        if check and process.returncode:
            raise subprocess.CalledProcessError(process.returncode, cmd, stdout, stderr)
        return subprocess.CompletedProcess(cmd, process.returncode, stdout, stderr)


def describe_error(error: BaseException) -> str:
    """把例外整理成一行給使用者看的原因

    Summarize an exception in one line for the user.

    外部指令失敗時 str(e) 是一長串命令列 (Command '[...]' returned non-zero exit status 1),
    真正的原因在 stderr 的最後幾行; 這裡取工具名稱、結束碼與 stderr 最後一行非空白內容。
    完整的命令與輸出已由 run_command 寫進 log。
    """
    if isinstance(error, subprocess.CalledProcessError):
        cmd = error.cmd
        tool = Path(cmd[0] if isinstance(cmd, (list, tuple)) else str(cmd).split()[0]).name
        output = f"{error.stderr or ''}\n{error.stdout or ''}"
        lines = [line.strip() for line in output.splitlines() if line.strip()]
        reason = lines[-1][:200] if lines else tr("沒有輸出任何訊息")
        return tr(
            "{tool} 執行失敗（結束碼 {code}）：{reason}",
            tool=tool,
            code=error.returncode,
            reason=reason,
        )
    text = str(error).strip()
    return text.splitlines()[0][:200] if text else type(error).__name__
