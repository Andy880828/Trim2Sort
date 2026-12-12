"""路徑相關工具函式

Path-related utility functions.
"""

from pathlib import Path

from src.utils.i18n import tr
from src.utils.logger_utils import get_logger

logger = get_logger(__name__)


def get_app_root() -> Path:
    """取得程式本體資料夾 (app/: src、static、dependencies、logs、pyproject.toml 所在)

    Get the application folder (app/).

    Returns:
        Path: app 資料夾路徑 / App folder path.
    """
    return Path(__file__).resolve().parent.parent.parent


def get_workspace_root() -> Path:
    """取得工作區 (git 倉庫根目錄): README、ref/、db-12S、db-CO1 與啟動用 .bat 所在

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
    """取得左欄字標 (SVG) 路徑

    Get the wordmark (SVG) path shown in the left rail.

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
        logger.info(tr("找到最新的 ref 檔案: {path}", path=ref_files[0][0]))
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
