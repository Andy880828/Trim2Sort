"""路徑相關工具函式

Path-related utility functions.
"""

from pathlib import Path

from src.utils.i18n import tr
from src.utils.logger_utils import get_logger

logger = get_logger(__name__)


def get_project_root() -> Path:
    """取得專案根目錄

    Get the project root directory.

    Returns:
        Path: 專案根目錄路徑 / Project root directory path.
    """
    current_file = Path(__file__).resolve()
    return current_file.parent.parent.parent


def get_log_file() -> Path:
    """取得程式 log 檔路徑 (唯一決定點)

    Get the application log file path.

    Returns:
        Path: log 檔路徑 / Log file path.
    """
    return get_project_root() / "logs" / "trim2sort.log"


def get_icon_path() -> Path:
    """取得圖示檔案路徑

    Get the icon file path.

    Returns:
        Path: 圖示檔案路徑 / Icon file path.
    """
    return get_project_root() / "static" / "Trim2Sort_icon.png"


def get_window_icon_path() -> Path:
    """取得視窗圖示 (.ico) 路徑

    Get the window icon (.ico) path.

    Returns:
        Path: 視窗圖示路徑 / Window icon path.
    """
    return get_project_root() / "static" / "Trim2Sort.ico"


def find_latest_ref_file() -> str:
    """尋找最新的 ref_ 開頭的 xlsx 檔案

    Find the latest xlsx file starting with ref_.

    Returns:
        str: 最新 ref 檔案的完整路徑, 若無則回傳空字串 / Full path of the latest ref file, or empty string if none found.
    """
    docs_dir = get_project_root() / "docs"
    ref_files: list[tuple[Path, float]] = []

    if docs_dir.exists():
        for file_path in docs_dir.iterdir():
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
    """使用者自己的補充表 (docs/custom_ref.xlsx)

    The user's own supplement to the reference table.

    檔名刻意不以 ref_ 開頭: find_latest_ref_file 與更新腳本都只認 ref_*.xlsx,
    補充表不能被當成內建的對照表, 也不進 git (程式更新時才不會被蓋掉或擋住更新)。
    """
    return get_project_root() / "docs" / "custom_ref.xlsx"


def get_primer_path(primer_name: str) -> Path:
    """取得 Primer 檔案路徑

    Get the primer file path.

    Args:
        primer_name (str): Primer 檔案名稱 / Primer file name.

    Returns:
        Path: Primer 檔案路徑 / Primer file path.
    """
    return get_project_root() / "static" / "primers" / primer_name
