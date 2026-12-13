"""中文原文 → 英文的對照表

Chinese source string → English translation.

依來源分成幾個模組, 這裡合併成 EN。同一句話出現在多個模組時翻譯必須相同
(tests/test_i18n.py 會檢查)。
"""

from src.utils.translations.app import APP
from src.utils.translations.blastdb import BLASTDB
from src.utils.translations.core import CORE
from src.utils.translations.fish import FISH
from src.utils.translations.help import HELP
from src.utils.translations.ngs import NGS
from src.utils.translations.pages import PAGES
from src.utils.translations.report import REPORT
from src.utils.translations.results import RESULTS
from src.utils.translations.summary import SUMMARY
from src.utils.translations.ui import UI

MODULES: dict[str, dict[str, str]] = {
    "core": CORE,
    "ngs": NGS,
    "ui": UI,
    "app": APP,
    "pages": PAGES,
    "results": RESULTS,
    "fish": FISH,
    "blastdb": BLASTDB,
    "help": HELP,
    "summary": SUMMARY,
    "report": REPORT,
}

EN: dict[str, str] = {}
for _table in MODULES.values():
    EN.update(_table)
