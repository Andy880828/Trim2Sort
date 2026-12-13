"""路徑相關工具函式

Path-related utility functions.
"""

import os
from pathlib import Path
import platform
import subprocess
import sys

from src.utils.i18n import tr
from src.utils.logger_utils import get_logger

logger = get_logger(__name__)

# 啟動檔名稱 (在工作區根目錄): 依平台決定, 訊息一律從 get_launcher_name() 取
_LAUNCHERS = {
    "win": "execute(開啟請按我).bat",
    "macos": "execute.command",
    "linux": "execute.sh",
}
_ARCH_ALIASES = {
    "amd64": "x64",
    "x86_64": "x64",
    "arm64": "arm64",
    "aarch64": "arm64",
}


def get_platform_key() -> str:
    """目前平台的代號 (整個程式唯一的平台判斷點): win-x64、linux-x64、linux-arm64、macos-arm64、macos-x64

    Platform key used by tools.toml, the launcher name and the file opener.
    不認得的平台照實回傳 (例如 `freebsd-x64`、`linux-riscv64`), 由呼叫端決定「沒有對應項目」要怎麼說明,
    不在這裡猜成別的平台。
    """
    if sys.platform == "win32":
        os_name = "win"
    elif sys.platform == "darwin":
        os_name = "macos"
    elif sys.platform.startswith("linux"):
        os_name = "linux"
    else:
        os_name = sys.platform
    machine = platform.machine().lower()
    return f"{os_name}-{_ARCH_ALIASES.get(machine, machine)}"


def is_windows() -> bool:
    """目前是否為 Windows (由 get_platform_key() 決定)"""
    return get_platform_key().startswith("win-")


def blast_can_read(database_dir: Path) -> bool:
    """BLAST+ 能否讀這個資料夾裡的資料庫: Windows 上路徑含非 ASCII 字元就不行

    實測 (BLAST+ 2.17.0, Windows 11): 資料庫資料夾的路徑含中文時, blastn 開啟資料庫就失敗
    (LMDB runtime error: mdb_env_open, 訊息是亂碼); 查詢檔與輸出檔的路徑含中文則正常。
    Linux / macOS 沒有實測, 不擋。不解析連結: BLAST 用的是實際傳給它的路徑。
    """
    return not is_windows() or os.path.abspath(database_dir).isascii()


def get_launcher_name() -> str:
    """目前平台的啟動檔名稱 (Windows 是 .bat、macOS 是 .command、Linux 是 .sh); 未知平台用 .sh"""
    return _LAUNCHERS.get(get_platform_key().split("-", 1)[0], _LAUNCHERS["linux"])


def open_with_default_app(path: Path) -> None:
    """用系統預設程式開啟檔案或資料夾 (Windows `os.startfile`、macOS `open`、Linux `xdg-open`)

    Open a file or folder with the OS default application.

    macOS / Linux 以子行程啟動且不等待結束 (xdg-open 可能一直等到程式關閉);
    因此「找不到 open / xdg-open」會丟 OSError, 但開啟後程式自己失敗不會被察覺。

    Raises:
        OSError: 系統無法開啟 (含沒有 open / xdg-open 指令) / The OS cannot open it.
    """
    if is_windows():
        os.startfile(path)  # type: ignore[attr-defined]
        return
    opener = "open" if get_platform_key().startswith("macos-") else "xdg-open"
    subprocess.Popen(
        [opener, str(path)],
        stdin=subprocess.DEVNULL,
        stdout=subprocess.DEVNULL,
        stderr=subprocess.DEVNULL,
        start_new_session=True,
    )


def get_app_root() -> Path:
    """取得程式本體資料夾 (app/: src、static、dependencies、logs、pyproject.toml 所在)

    Get the application folder (app/).

    Returns:
        Path: app 資料夾路徑 / App folder path.
    """
    return Path(__file__).resolve().parent.parent.parent


def get_workspace_root() -> Path:
    """取得工作區 (git 倉庫根目錄): README、ref/、db-12S、db-CO1 與啟動檔所在

    Get the workspace (git repository root).

    Returns:
        Path: 工作區路徑 / Workspace path.
    """
    return get_app_root().parent


def get_log_file() -> Path:
    """取得程式 log 檔路徑 (唯一決定點)

    Get the application log file path.

    Returns:
        Path: log 檔路徑 / Log file path.
    """
    return get_app_root() / "logs" / "trim2sort.log"


def get_logo_path() -> Path:
    """取得側邊欄字標 (SVG) 路徑

    Get the wordmark (SVG) path shown in the sidebar.

    Returns:
        Path: 字標路徑 / Wordmark path.
    """
    return get_app_root() / "static" / "logo.svg"


def get_window_icon_path() -> Path:
    """取得視窗圖示 (.ico) 路徑

    Get the window icon (.ico) path.

    Returns:
        Path: 視窗圖示路徑 / Window icon path.
    """
    return get_app_root() / "static" / "Trim2Sort.ico"


def get_readme_path() -> Path:
    """使用說明 (README.md, 在工作區根目錄)"""
    return get_workspace_root() / "README.md"


def get_changelog_path() -> Path:
    """更新日誌 (app/docs/CHANGELOG.md)"""
    return get_app_root() / "docs" / "CHANGELOG.md"


def get_ref_dir() -> Path:
    """中文名對照表資料夾 (ref/): 內建的 ref_YYYYMMDD.xlsx 與使用者的補充表"""
    return get_workspace_root() / "ref"


def find_latest_ref_file() -> str:
    """尋找最新的 ref_ 開頭的 xlsx 檔案

    Find the latest xlsx file starting with ref_.

    Returns:
        str: 最新 ref 檔案的完整路徑, 若無則回傳空字串 / Full path of the latest ref file, or empty string if none found.
    """
    ref_dir = get_ref_dir()
    ref_files: list[tuple[Path, float]] = []

    if ref_dir.exists():
        for file_path in ref_dir.iterdir():
            if (
                file_path.is_file()
                and file_path.name.startswith("ref_")
                and file_path.suffix == ".xlsx"
            ):
                ref_files.append((file_path, file_path.stat().st_mtime))

    if ref_files:
        ref_files.sort(key=lambda x: x[1], reverse=True)
        logger.info(tr("找到最新的 ref 檔案：{path}", path=ref_files[0][0]))
        return str(ref_files[0][0])

    logger.warning(tr("未找到任何 ref 檔案"))
    return ""


def get_user_ref_path() -> Path:
    """使用者自己的補充表 (ref/custom_ref.xlsx)

    The user's own supplement to the reference table.

    檔名刻意不以 ref_ 開頭: find_latest_ref_file 與更新腳本都只認 ref_*.xlsx,
    補充表不能被當成內建的對照表, 也不進 git (程式更新時才不會被蓋掉或擋住更新)。
    """
    return get_ref_dir() / "custom_ref.xlsx"


def get_primer_path(primer_name: str) -> Path:
    """取得 Primer 檔案路徑

    Get the primer file path.

    Args:
        primer_name (str): Primer 檔案名稱 / Primer file name.

    Returns:
        Path: Primer 檔案路徑 / Primer file path.
    """
    return get_app_root() / "static" / "primers" / primer_name


def get_database_examples_dir() -> Path:
    """資料庫頁的範例檔資料夾 (static/examples/database/): 範例 FASTA、對照表與 accession2taxid 節錄

    Folder with the example files for the database page.
    """
    return get_app_root() / "static" / "examples" / "database"
