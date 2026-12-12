"""記住使用者上次在視窗選的資料夾與選項

Remember the folders and options the user chose last time.

存在 logs/ui_state.json (logs/ 已被 gitignore)。這只是方便功能: 讀不到、檔案壞掉、欄位型別不對
一律當作「沒有記錄」並寫 log, 不可讓視窗開不起來; 已不存在的資料夾也不填回去。
"""

from collections.abc import Mapping, Sequence
import json
import os
from pathlib import Path

from src.utils.i18n import DEFAULT_LANGUAGE, LANGUAGES, set_language, tr
from src.utils.logger_utils import get_logger
from src.utils.path_utils import get_project_root

logger = get_logger(__name__)

# 測試與驗證腳本會替換這個路徑; 函式內每次都重新讀取
STATE_FILE = get_project_root() / "logs" / "ui_state.json"

# 各視窗要記的欄位 (唯一決定點): 資料夾欄位還原前會檢查資料夾是否還在, 文字欄位原樣還原
NGS_SECTION = "ngs"
NGS_FOLDER_KEYS = ("database_path", "samples_path", "outputs_path")
NGS_TEXT_KEYS = ("database_selector",)
SANGER_SECTION = "sanger"
SANGER_FOLDER_KEYS = ("samples_path", "outputs_path")
SANGER_TEXT_KEYS = ("database",)
# 語言是整個程式共用的設定, 直接放在最上層
LANGUAGE_KEY = "language"
# 上次停留的類型 (值是上面的 section 名稱) 與視窗位置大小, 同樣放在最上層
MODES = (NGS_SECTION, SANGER_SECTION)
MODE_KEY = "mode"
WINDOW_KEY = "window"
WINDOW_FIELDS = ("x", "y", "width", "height")


def _read_all() -> dict[str, object]:
    """讀整個狀態檔; 不存在、讀不到或內容不是 JSON 物件時回傳空 dict (後兩者會寫 log)"""
    try:
        text = STATE_FILE.read_text(encoding="utf-8")
    except FileNotFoundError:
        return {}
    except OSError as e:
        logger.warning(tr("讀不到介面記錄 {path}, 以空白開始: {error}", path=STATE_FILE, error=e))
        return {}
    try:
        data = json.loads(text)
    except ValueError as e:
        logger.warning(
            tr("介面記錄 {path} 不是有效的 JSON, 以空白開始: {error}", path=STATE_FILE, error=e)
        )
        return {}
    if not isinstance(data, dict):
        logger.warning(
            tr(
                "介面記錄 {path} 的內容不是物件 ({type_name}), 以空白開始",
                path=STATE_FILE,
                type_name=type(data).__name__,
            )
        )
        return {}
    return data


def load_state(
    section: str, folder_keys: Sequence[str], text_keys: Sequence[str]
) -> dict[str, str]:
    """讀取某個視窗上次的選擇; 只回傳「有記錄、型別正確 (字串)、資料夾仍存在」的欄位

    Load the last choices of one window; unusable fields are left out.
    """
    stored = _read_all().get(section, {})
    if not isinstance(stored, dict):
        logger.warning(tr("介面記錄的 {section!r} 不是物件, 略過", section=section))
        return {}

    result: dict[str, str] = {}
    for key in (*folder_keys, *text_keys):
        if key not in stored:
            continue
        value = stored[key]
        if not isinstance(value, str) or not value:
            logger.warning(
                tr(
                    "介面記錄的 {section}.{key} 不是非空字串 ({value!r}), 略過",
                    section=section,
                    key=key,
                    value=value,
                )
            )
            continue
        if key in folder_keys and not Path(value).is_dir():
            logger.info(
                tr(
                    "介面記錄的 {section}.{key} 資料夾已不存在, 不填回去: {value}",
                    section=section,
                    key=key,
                    value=value,
                )
            )
            continue
        result[key] = value
    return result


def save_state(section: str, values: Mapping[str, str]) -> None:
    """儲存某個視窗目前的選擇 (只更新該 section, 其他視窗的記錄保留); 失敗只寫 log

    Save the current choices of one window. Failures are logged, never raised:
    losing a convenience record must not interrupt the user's work.
    """
    data = _read_all()
    data[section] = dict(values)
    _write_all(data)


def _write_all(data: Mapping[str, object]) -> None:
    """寫回整個狀態檔 (先寫暫存檔再取代, 避免留下寫到一半的檔案); 失敗只寫 log"""
    temp_file = STATE_FILE.with_name(STATE_FILE.name + ".tmp")
    try:
        STATE_FILE.parent.mkdir(parents=True, exist_ok=True)
        temp_file.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        os.replace(temp_file, STATE_FILE)
    except OSError as e:
        logger.warning(tr("無法儲存介面記錄 {path}: {error}", path=STATE_FILE, error=e))


def load_language() -> str:
    """讀取上次選的語言; 沒有記錄或值不認得時回傳預設語言

    Load the saved language, falling back to the default.
    """
    value = _read_all().get(LANGUAGE_KEY)
    return value if isinstance(value, str) and value in LANGUAGES else DEFAULT_LANGUAGE


def save_language(language: str) -> None:
    """儲存語言選擇 (其他記錄保留)

    Save the language choice, keeping the other records.
    """
    data = _read_all()
    data[LANGUAGE_KEY] = language
    _write_all(data)


def apply_saved_language() -> str:
    """把語言設成上次選的那一個, 並回傳它

    Switch to the saved language and return it.

    主程式、工具檢查 (python -m src.utils.tools) 與建庫腳本啟動時都先呼叫,
    主控台輸出才會跟著使用者在介面上選的語言。
    """
    language = load_language()
    set_language(language)
    return language


def load_mode() -> str | None:
    """讀取上次停留的類型 (MODES 之一); 沒有記錄或值不認得時回傳 None

    Load the last selected mode, or None.
    """
    value = _read_all().get(MODE_KEY)
    return value if isinstance(value, str) and value in MODES else None


def save_mode(mode: str) -> None:
    """儲存目前停留的類型 (其他記錄保留)

    Save the current mode, keeping the other records.
    """
    if mode not in MODES:
        raise ValueError(f"unsupported mode: {mode!r}")
    data = _read_all()
    data[MODE_KEY] = mode
    _write_all(data)


def load_window() -> dict[str, int] | None:
    """讀取上次的視窗位置與大小 (x, y, width, height); 缺欄位或型別不對時回傳 None

    Load the last window geometry, or None when unusable.
    """
    stored = _read_all().get(WINDOW_KEY)
    if not isinstance(stored, dict):
        return None
    result: dict[str, int] = {}
    for key in WINDOW_FIELDS:
        value = stored.get(key)
        if not isinstance(value, int) or isinstance(value, bool):
            logger.warning(tr("介面記錄的視窗位置不完整或型別不對, 略過: {value!r}", value=stored))
            return None
        result[key] = value
    return result


def save_window(x: int, y: int, width: int, height: int) -> None:
    """儲存視窗位置與大小 (其他記錄保留)

    Save the window geometry, keeping the other records.
    """
    data = _read_all()
    data[WINDOW_KEY] = {"x": x, "y": y, "width": width, "height": height}
    _write_all(data)
