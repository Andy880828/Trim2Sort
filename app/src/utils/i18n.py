"""介面與訊息的語言切換 (中文 / English)

Language switching for the interface and messages.

原始碼裡給使用者看的文字一律寫中文, 並經過 tr():
    tr("找到 {count} 個樣本", count=3)
中文模式直接使用原文; 英文模式到 translations/ 的對照表查英文。不可用 f-string 組訊息
(查表需要固定的原文), 變動的部分用 {名稱} 佔位, 以關鍵字參數傳入。

定義在模組或類別層級、之後才顯示的常數 (列舉值、按鈕文字) 用 N_() 標記, 顯示時再 tr(常數):
    ANALYSE = N_("開始分析")   ...   button.configure(text=tr(TEXT.ANALYSE))

tests/test_i18n.py 會掃描原始碼: 有中文字串沒經過 tr() / N_()、或缺英文翻譯, 測試就會失敗。
"""

from collections.abc import Iterable
import logging

from src.utils.translations import EN

logger = logging.getLogger(__name__)

# 語言代碼 → 在切換按鈕上顯示的名稱 (名稱本身不翻譯: 要讓看不懂目前語言的人也認得)
LANGUAGES = {"zh": "中文", "en": "English"}
DEFAULT_LANGUAGE = "zh"

_language = DEFAULT_LANGUAGE
_reported_missing: set[str] = set()


def N_(text: str) -> str:
    """標記一段之後才會交給 tr() 的文字; 本身不做任何事"""
    return text


def join_items(items: Iterable[str]) -> str:
    """把清單項目串成一句 (中文用「、」, 英文用逗號); 全專案組清單文字只走這一個決定點"""
    return ("、" if _language == "zh" else ", ").join(items)


def get_language() -> str:
    """目前的語言代碼"""
    return _language


def set_language(language: str) -> None:
    """切換語言; 之後所有 tr() 的結果都跟著改變

    Raises:
        ValueError: 不支援的語言代碼 / Unsupported language code.
    """
    global _language
    if language not in LANGUAGES:
        raise ValueError(f"unsupported language: {language!r}")
    _language = language


def tr(text: str, /, **values: object) -> str:
    """把中文原文轉成目前語言的文字, 並填入 {名稱} 佔位

    Translate a Chinese source string into the current language and fill its placeholders.

    英文模式下查不到翻譯時回傳中文原文並記一次警告: 寧可讓使用者看到中文,
    也不要顯示空白或讓程式出錯。
    """
    return tr_in(_language, text, **values)


def tr_in(language: str, text: str, /, **values: object) -> str:
    """指定語言的 tr(): 同一份檔案要同時放中文與英文時用 (例如彙整表的方法段落)

    原文要先用 N_() 標記 (靜態稽核只認得 tr() 與 N_())。不支援的語言代碼視同中文。
    """
    template = text
    if language == "en":
        translated = EN.get(text)
        if translated is None:
            if text not in _reported_missing:
                _reported_missing.add(text)
                logger.warning("missing English translation: %r", text)
        else:
            template = translated
    return template.format(**values) if values else template
