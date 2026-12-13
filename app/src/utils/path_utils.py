"""路徑相關工具函式

Path-related utility functions.
"""

from collections.abc import Generator
from contextlib import contextmanager, suppress
import os
from pathlib import Path
import platform
import subprocess
import sys
import tempfile

from src.utils.i18n import tr
from src.utils.logger_utils import get_logger

logger = get_logger(__name__)

# 啟動檔名稱 (在工作區根目錄): 依平台決定, 訊息一律從 get_launcher_name() 取
_LAUNCHERS = {
    "win": "execute(開啟請按我).bat",
    "macos": "execute.command",
    "linux": "execute.sh",
}
# macOS / Linux 上建庫的備用工作資料夾 (系統暫存資料夾含空白時才用到), 見 blast_work_dir
_POSIX_WORK_DIRS = ("/tmp", "/var/tmp")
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


def blast_path_problem(path: Path, what: str) -> tuple[str, str] | None:
    """BLAST 工具讀不到的路徑 → (標題, 說明), 讀得到回傳 None; 所有「路徑不可有中文」的檢查都經過這裡

    前端 (欄位送出時即時顯示) 與後端 (prepare_* 開始前的檢查) 呼叫同一個函式, 所以判斷與文字不會分岔。
    判斷是 blast_can_read (Windows 才擋)。what 是已翻譯的欄位名稱 (例如「輸出資料夾」), 說明的第一行
    不含路徑 (欄位下方只放得下一行), 路徑放第二行。

    哪些路徑要檢查 (Windows 實測, BLAST+ 2.17.0): BLAST 要「開啟資料庫」的資料夾 —— blastn 讀的資料庫資料夾、
    makeblastdb 的輸出資料夾 (暫存與成品都在那裡)、blastdb_aliastool 的輸出資料夾。
    空白不在這裡擋 (建庫的限制由 blast_work_dir 處理, 其餘實測都正常)。
    不必檢查: 建庫的 FASTA (makeblastdb -in 讀中文路徑正常)、合併的來源資料夾 (用 Python 複製到輸出資料夾,
    別名檔只用檔名指到複製後的檔案)、查詢檔與輸出檔。
    """
    if blast_can_read(path):
        return None
    return (
        tr("路徑含非英文字元"),
        tr(
            "{what}的路徑含中文或其他非英文字元，Windows 上的 BLAST 讀不到。\n"
            "請改用只有英文與數字的路徑：{path}",
            what=what,
            path=path,
        ),
    )


def blast_work_dir(preferred: Path) -> Path:
    """makeblastdb 的工作資料夾 (cwd): 路徑含空白時改用不含空白的位置; 其餘維持 preferred

    實測 (BLAST+ 2.17.0; Windows 11 與 Linux 的 ubuntu:24.04 容器結果相同): makeblastdb 的 -out
    只給名稱時, 它建完庫會用「cwd + 名稱」驗證資料庫, 這個路徑在空白處被切開, 以結束碼 2 失敗
    (檔案其實已產生, 但不能當成功); -out 給含空白的完整路徑 (有無引號) 則直接被拒 (Windows 實測)。
    所以建庫一律在不含空白的資料夾進行, 完成後再搬到輸出資料夾。
    blastdb_aliastool 與 blastn 以 cwd + 名稱呼叫則不受影響 (實測), 不必經過這裡。
    候選順序: preferred 本身、系統暫存資料夾, 接著 Windows 是 %PUBLIC%、%ProgramData%、系統磁碟
    根目錄, 其他系統是 _POSIX_WORK_DIRS; 選第一個不含空白、BLAST 讀得到 (blast_can_read) 的。
    回傳的是已存在的資料夾。
    曾經只在 Windows 處理: Linux 的 BLAST+ 2.12.0 在含空白的 cwd 可以建庫, 當時據此推定 2.17.0
    也可以; 2026-12-13 用官方 2.17.0 在容器複驗, 結果和 Windows 一樣失敗。macOS 沒有實測, 比照處理。

    Raises:
        OSError: 所有候選都含空白或不能寫入 (呼叫端的錯誤訊息要列出 preferred)。
    """
    if " " not in os.path.abspath(preferred):
        return preferred
    if is_windows():
        fallbacks = [
            os.environ.get("PUBLIC", ""),
            os.environ.get("PROGRAMDATA", ""),
            os.environ.get("SYSTEMDRIVE", "C:") + "\\",
        ]
    else:
        fallbacks = list(_POSIX_WORK_DIRS)
    for candidate in [tempfile.gettempdir(), *fallbacks]:
        if (
            candidate
            and " " not in candidate
            and blast_can_read(Path(candidate))
            and os.access(candidate, os.W_OK)
        ):
            return Path(candidate)
    raise OSError(
        tr(
            "輸出資料夾的路徑含空白，BLAST 無法在那裡建庫，而且找不到不含空白的暫存位置：{path}",
            path=preferred,
        )
    )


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

    logger.warning(tr("找不到任何 ref 檔案"))
    return ""


def get_user_ref_path() -> Path:
    """使用者自己的補充表 (ref/custom_ref.xlsx)

    The user's own supplement to the reference table.

    檔名刻意不以 ref_ 開頭: find_latest_ref_file 與更新腳本都只認 ref_*.xlsx,
    補充表不能被當成內建的對照表, 也不進 git (程式更新時才不會被蓋掉或擋住更新)。
    """
    return get_ref_dir() / "custom_ref.xlsx"


def get_custom_primers_path() -> Path:
    """使用者自訂的 Primer 組合 (ref/custom_primers.json; 讀寫見 src/primers.py)

    放在 ref/ 與補充表同一個地方: 不進 git、程式更新不會蓋掉, 使用者看得到, 可以複製到另一台電腦。
    """
    return get_ref_dir() / "custom_primers.json"


def get_database_examples_dir() -> Path:
    """資料庫頁的範例檔資料夾 (static/examples/database/): 範例 FASTA、對照表與 accession2taxid 節錄

    Folder with the example files for the database page.
    """
    return get_app_root() / "static" / "examples" / "database"


@contextmanager
def atomic_target(path: Path) -> Generator[Path]:
    """寫輸出檔用: 先寫到同資料夾的暫存檔, 區塊正常結束才換成正式檔名

    寫到一半失敗 (磁碟滿、內容寫不進去、被中斷) 時刪掉暫存檔並把例外丟出去, 正式檔名不會出現半個檔:
    使用者會把留在輸出資料夾裡的半成品當成完整的結果。暫存檔與正式檔在同一個資料夾, 換名才是原子的。

        with atomic_target(folder / "report.html") as temp:
            temp.write_text(html, encoding="utf-8")
    """
    temp = path.with_name(path.name + ".tmp")
    try:
        yield temp
        os.replace(temp, path)
    except BaseException:
        with suppress(OSError):
            temp.unlink(missing_ok=True)
        raise
