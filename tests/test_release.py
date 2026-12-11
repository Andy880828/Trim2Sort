"""版本號與更新日誌的一致性

版本號的唯一來源是 pyproject.toml; 使用者回報問題時靠它對照更新日誌,
兩邊對不上的話, 「這個問題在哪一版修掉」就查不出來。
"""

import re
import tomllib

from src.utils.path_utils import get_project_root
from src.utils.tools import read_project_version

_ENTRY = re.compile(r"^## v(\d+\.\d+\.\d+) - (\d{4}-\d{2}-\d{2})$", re.MULTILINE)


def _changelog_entries() -> list[tuple[str, str]]:
    text = (get_project_root() / "docs" / "CHANGELOG.md").read_text(encoding="utf-8")
    return _ENTRY.findall(text)


def test_version_is_semantic() -> None:
    version = read_project_version()
    assert version is not None
    assert re.fullmatch(r"\d+\.\d+\.\d+", version), version


def test_latest_changelog_entry_matches_project_version() -> None:
    entries = _changelog_entries()
    assert entries, "docs/CHANGELOG.md 找不到任何 `## vX.Y.Z - YYYY-MM-DD` 標題"
    assert entries[0][0] == read_project_version(), "改了版本號要在更新日誌最上面加一段, 反之亦然"


def test_changelog_versions_are_newest_first() -> None:
    versions = [tuple(map(int, version.split("."))) for version, _date in _changelog_entries()]
    assert versions == sorted(versions, reverse=True)
    assert len(versions) == len(set(versions))


def test_lock_file_records_the_same_version() -> None:
    """忘了在改版本號後執行 uv lock 的話, 下一次 uv sync 會改動 uv.lock, 擋住使用者的自動更新"""
    with (get_project_root() / "uv.lock").open("rb") as f:
        packages = tomllib.load(f)["package"]
    locked = next(p["version"] for p in packages if p["name"] == "trim2sort")
    assert locked == read_project_version()
