"""外部工具管理: 查找、自動下載、啟動前檢查、版本記錄

External tool management: lookup, auto-download, preflight checks and version records.

工具清單 (版本 / 下載網址 / sha256 / 查找方式) 的唯一來源是 dependencies/tools.toml,
本模組只負責讀它並執行, 不在程式裡另外寫死路徑或版本。

查找順序 (resolve_tool):
    GUI 指定 → 環境變數 → dependencies/ (或 venv) → 系統 PATH

命令列:
    uv run python -m src.utils.tools            下載缺少的工具並列出狀態
    uv run python -m src.utils.tools --check    只檢查, 不下載
"""

import argparse
from collections.abc import Iterable, Mapping
from dataclasses import dataclass, replace
from datetime import datetime
from enum import StrEnum
from functools import lru_cache
import hashlib
import http.client
import os
from pathlib import Path
import platform
import re
import shutil
import subprocess
import sys
import tarfile
import time
import tomllib
from typing import IO, Any
import urllib.error
import urllib.request
import zipfile

from src.utils.i18n import DEFAULT_LANGUAGE, N_, get_language, join_items, tr
from src.utils.logger_utils import get_logger, init_logger
from src.utils.path_utils import (
    get_app_root,
    get_launcher_name,
    get_log_file,
    get_platform_key,
    get_workspace_root,
    is_windows,
)

logger = get_logger(__name__)

# 版本指令的逾時秒數: 正常都在 1 秒內回應, 超過代表執行檔卡住 (例如被防毒軟體攔截)
VERSION_TIMEOUT_SECONDS = 30
# 下載連線逾時秒數 (單次 socket 讀取, 不是整個下載的總時間)
DOWNLOAD_TIMEOUT_SECONDS = 60
# 斷線後續傳的最多嘗試次數, 以及每次重試前的等待秒數 (乘上第幾次)
DOWNLOAD_ATTEMPTS = 5
DOWNLOAD_RETRY_WAIT_SECONDS = 3
# 連續幾次完全沒收到資料就放棄 (視為連不上, 而不是傳輸中斷)
DOWNLOAD_MAX_STALLED = 2
_CHUNK_SIZE = 1024 * 1024
# 套件檔案需要處理的原因 (顯示時用 tr())
_REASON_MISSING = N_("缺少")
_REASON_HASH_MISMATCH = N_("雜湊與 tools.toml 不符")


class ToolSource(StrEnum):
    """工具的取得方式 (對應 tools.toml 的 source 欄位)"""

    DOWNLOAD = "download"
    VENV = "venv"


class ToolOrigin(StrEnum):
    """實際找到工具的位置, 值即為顯示在 log / versions.txt 的文字"""

    # 顯示時要用 tr(str(origin)) 轉成目前語言
    GUI = N_("GUI 指定")
    ENV = N_("環境變數")
    BUNDLED = N_("dependencies/")
    VENV = N_("Python 虛擬環境")
    PATH = N_("系統 PATH")


class ToolError(Exception):
    """工具相關錯誤的基底類別, 訊息為可直接顯示給使用者的中文"""


class ToolNotFoundError(ToolError):
    """找不到工具執行檔"""


class ToolDownloadError(ToolError):
    """下載或驗證工具失敗"""


class ToolRegistryError(ToolError):
    """dependencies/tools.toml 無法讀取或內容有誤 (沒有清單, 任何工具都找不到)"""


@dataclass(frozen=True)
class PackageFile:
    """下載套件中要安裝的單一檔案"""

    member: str  # 封存檔內的路徑
    dest: str  # 安裝位置, 相對於 dependencies/
    sha256: str
    tool: str | None = None  # 這個檔案是哪個工具的執行檔 (tools.toml 的工具名稱); None 表示附屬檔案


@dataclass(frozen=True)
class Package:
    """一個下載單位 (一個網址)"""

    name: str
    version: str
    url: str
    sha256: str
    format: str  # "tar.gz" 或 "zip"
    files: tuple[PackageFile, ...]


@dataclass(frozen=True)
class ToolSpec:
    """一個可執行工具的查找與版本查詢方式"""

    name: str
    source: ToolSource
    names: tuple[str, ...]  # 在 PATH / venv 中尋找時使用的執行檔名稱
    version_args: tuple[str, ...]
    version_regex: str
    env: str | None = None
    package: str | None = None
    # 目前平台下相對於 dependencies/ 的執行檔路徑 (source=download 才有);
    # None 代表這個平台沒有下載包, 要自行安裝
    path: str | None = None
    install_hint: str = ""


@dataclass(frozen=True)
class Registry:
    """tools.toml 的解析結果"""

    tools: Mapping[str, ToolSpec]
    # 只含目前平台有下載包的套件
    packages: Mapping[str, Package]
    platform: str = ""
    # 目前平台沒有下載包的套件名稱 (要自行安裝, 以環境變數或 PATH 指定)
    unavailable: frozenset[str] = frozenset()


@dataclass(frozen=True)
class ToolStatus:
    """單一工具的檢查結果

    problem 為 None 代表「找得到且能執行」; 否則是給使用者看的中文說明。
    version 為 None 代表「沒有取得版本」, 不代表沒有版本 —— 原因寫在 problem。
    """

    name: str
    path: Path | None
    origin: ToolOrigin | None
    version: str | None
    problem: str | None

    @property
    def ok(self) -> bool:
        """工具是否可用"""
        return self.problem is None


@dataclass(frozen=True)
class AppVersion:
    """Trim2Sort 本身的版本狀態 (來自 git)

    commit / behind 為 None 代表「查不到」(不是 git 倉庫、沒裝 git、沒有上游分支),
    與 behind == 0 (確認是最新) 是不同的狀態。
    behind 依據最後一次 fetch 的結果, 沒連網時可能低估。
    """

    commit: str | None
    branch: str | None
    behind: int | None
    modified_files: tuple[str, ...]
    # 版本號, 唯一來源是 pyproject.toml 的 [project].version; None 代表讀不到
    version: str | None = None

    @property
    def is_outdated(self) -> bool:
        """是否確認落後遠端 (查不到時回傳 False)"""
        return self.behind is not None and self.behind > 0

    @property
    def label(self) -> str:
        """給人看的完整版本標示, 例如 `v4.0.0 (6ec4520)` 或 `v4.0.0（6ec4520、本機有修改、落後 2 個更新）`

        版本號說明是哪一版的功能, commit 指出確切的程式碼; 兩者加上「是否被改過、是否落後」
        才足以判斷使用者回報的問題是不是已經修掉。視窗標題、錯誤對話框、versions.txt 與 log 都用它。
        """
        details = [self.commit or tr("commit 查不到")]
        if self.modified_files:
            details.append(tr("本機有修改"))
        if self.is_outdated:
            details.append(tr("落後 {count} 個更新", count=self.behind))
        version = f"v{self.version}" if self.version else tr("版本號查不到")
        if any(ord(ch) > 0x2E80 for part in details for ch in part):
            return tr("{version}（{details}）", version=version, details=join_items(details))
        return f"{version} ({', '.join(details)})"  # 只有 commit: 維持維護者熟悉的寫法


def get_dependencies_dir() -> Path:
    """取得 dependencies 資料夾路徑"""
    return get_app_root() / "dependencies"


def get_registry_path() -> Path:
    """取得 tools.toml 路徑"""
    return get_dependencies_dir() / "tools.toml"


def _parse_package_platform(name: str, platform_key: str, raw: Mapping[str, Any]) -> Package:
    """解析 [packages.<名稱>.platforms.<平台>] 一個平台的下載包"""
    label = f"{name}.platforms.{platform_key}"
    url = raw["url"]
    if not url.startswith("https://"):
        raise ValueError(
            tr("tools.toml：packages.{name}.url 必須是 https 網址：{url}", name=label, url=url)
        )
    if raw["format"] not in ("tar.gz", "zip"):
        raise ValueError(
            tr(
                "tools.toml：packages.{name}.format 不支援：{format}",
                name=label,
                format=raw["format"],
            )
        )
    files = tuple(
        PackageFile(
            member=f["member"],
            dest=f["dest"],
            sha256=f["sha256"].lower(),
            tool=f.get("tool"),
        )
        for f in raw["files"]
    )
    if not files:
        raise ValueError(tr("tools.toml：packages.{name}.files 不可為空", name=label))
    return Package(
        name=name,
        version=raw["version"],
        url=url,
        sha256=raw["sha256"].lower(),
        format=raw["format"],
        files=files,
    )


def parse_registry(data: Mapping[str, Any], platform_key: str | None = None) -> Registry:
    """把 tools.toml 的內容轉成 Registry, 並檢查欄位是否自洽

    設定寫錯要在這裡就失敗, 不要等到使用者按下分析才發現。
    所有平台的下載包都會檢查 (不只目前這台), 在任何平台上改壞別的平台的設定都會被擋下;
    Registry 只收錄目前平台 (platform_key, 預設 get_platform_key()) 的下載包。
    """
    platform_key = platform_key or get_platform_key()
    packages: dict[str, Package] = {}
    unavailable: set[str] = set()
    all_platform_files: dict[str, list[tuple[str, Package]]] = {}
    for name, raw in data.get("packages", {}).items():
        per_platform = raw["platforms"]
        if not per_platform:
            raise ValueError(tr("tools.toml：packages.{name}.platforms 不可為空", name=name))
        for key, platform_raw in per_platform.items():
            pkg = _parse_package_platform(name, key, {"version": raw["version"], **platform_raw})
            all_platform_files.setdefault(name, []).append((key, pkg))
            if key == platform_key:
                packages[name] = pkg
        if name not in packages:
            unavailable.add(name)

    tools: dict[str, ToolSpec] = {}
    for name, raw in data.get("tools", {}).items():
        spec = ToolSpec(
            name=name,
            source=ToolSource(raw["source"]),
            names=tuple(raw["names"]),
            version_args=tuple(raw["version_args"]),
            version_regex=raw["version_regex"],
            env=raw.get("env"),
            package=raw.get("package"),
            install_hint=raw.get("install_hint", ""),
        )
        if spec.source is ToolSource.DOWNLOAD:
            if spec.package not in all_platform_files:
                raise ValueError(
                    tr(
                        "tools.toml：tools.{name}.package 指向不存在的套件：{package}",
                        name=name,
                        package=spec.package,
                    )
                )
            # 每個平台的下載包都要有這個工具的執行檔, 否則該平台會「有下載包卻沒有工具」
            for key, pkg in all_platform_files[spec.package]:
                if not any(f.tool == name for f in pkg.files):
                    raise ValueError(
                        tr(
                            "tools.toml：tools.{name} 的執行檔不在 packages.{package}.platforms.{platform}.files 內"
                            '（要在該檔案加上 tool = "{name}"）',
                            name=name,
                            package=spec.package,
                            platform=key,
                        )
                    )
            current = packages.get(spec.package or "")
            if current is not None:
                dest = next(f.dest for f in current.files if f.tool == name)
                spec = replace(spec, path=dest)
        tools[name] = spec

    return Registry(
        tools=tools, packages=packages, platform=platform_key, unavailable=frozenset(unavailable)
    )


@lru_cache(maxsize=1)
def load_registry() -> Registry:
    """讀取 dependencies/tools.toml

    Raises:
        ToolRegistryError: 檔案不存在、TOML 語法錯誤或欄位有誤 / Missing, malformed or invalid.
    """
    path = get_registry_path()
    try:
        with path.open("rb") as f:
            return parse_registry(tomllib.load(f))
    except (OSError, ValueError, KeyError, TypeError, AttributeError) as e:
        # TOMLDecodeError 是 ValueError 的子類別; 缺欄位是 KeyError
        raise ToolRegistryError(
            tr(
                "工具清單無法讀取或內容有誤：{path}\n原始錯誤：{error}\n"
                "請還原這個檔案（例如 git checkout -- app/dependencies/tools.toml）後重新開啟程式。",
                path=path,
                error=f"{type(e).__name__}: {e}",
            )
        ) from e


def _clean_path_text(value: str | None) -> str:
    """整理使用者輸入的路徑文字: 去掉前後空白與「複製為路徑」帶上的引號

    GUI 欄位與環境變數共用同一套規則, 避免一邊認得、另一邊當成沒設定。
    """
    return (value or "").strip().strip('"').strip()


def _get_spec(name: str) -> ToolSpec:
    registry = load_registry()
    if name not in registry.tools:
        raise KeyError(tr("tools.toml 沒有定義工具：{name}", name=name))
    return registry.tools[name]


def sha256_of(path: Path) -> str:
    """計算檔案的 sha256 (小寫十六進位)"""
    digest = hashlib.sha256()
    with path.open("rb") as f:
        while chunk := f.read(_CHUNK_SIZE):
            digest.update(chunk)
    return digest.hexdigest()


def _find_default(spec: ToolSpec) -> tuple[Path, ToolOrigin] | None:
    """不含 GUI 指定的查找: 環境變數 → dependencies/ (或 venv) → 系統 PATH

    環境變數有設定但指到不存在的檔案時直接報錯, 不往下找 ——
    使用者明確指定了卻悄悄換成另一個執行檔, 會讓分析結果的工具版本與他以為的不同。
    """
    if spec.env:
        env_value = _clean_path_text(os.environ.get(spec.env))
        if env_value:
            env_path = Path(env_value)
            if not env_path.is_file():
                raise ToolNotFoundError(
                    tr(
                        "環境變數 {env} 指定的 {name} 不存在：{value}\n請修正或移除這個環境變數。",
                        env=spec.env,
                        name=spec.name,
                        value=env_value,
                    )
                )
            return env_path, ToolOrigin.ENV

    if spec.source is ToolSource.DOWNLOAD and spec.path:
        bundled = get_dependencies_dir() / spec.path
        if bundled.is_file():
            return bundled, ToolOrigin.BUNDLED

    if spec.source is ToolSource.VENV:
        venv_bin_dir = str(Path(sys.executable).parent)
        for exe_name in spec.names:
            found = shutil.which(exe_name, path=venv_bin_dir)
            if found:
                return Path(found), ToolOrigin.VENV

    for exe_name in spec.names:
        found = shutil.which(exe_name)
        if found:
            return Path(found), ToolOrigin.PATH

    return None


def resolve_tool(name: str, explicit: str | None = None) -> tuple[Path, ToolOrigin]:
    """依查找順序找出工具執行檔

    Resolve a tool executable: GUI → environment variable → dependencies/ → PATH.

    Args:
        name (str): tools.toml 中的工具名稱 / Tool name in tools.toml.
        explicit (str | None): GUI 欄位填入的路徑, 空字串或 None 表示未指定 / Path given in the GUI.

    Returns:
        tuple[Path, ToolOrigin]: 執行檔路徑與來源 / Executable path and where it was found.

    Raises:
        ToolNotFoundError: 找不到, 或明確指定的路徑不存在 / Not found, or an explicit path does not exist.
    """
    spec = _get_spec(name)

    explicit_text = _clean_path_text(explicit)
    if explicit_text:
        explicit_path = Path(explicit_text)
        if not explicit_path.is_file():
            raise ToolNotFoundError(
                tr("指定的 {name} 路徑不存在：{path}", name=name, path=explicit_path)
            )
        # GUI 欄位會被自動偵測的結果預先填入; 兩者相同時回報真正的來源, 而不是一律寫成 GUI 指定
        try:
            default = _find_default(spec)
        except ToolNotFoundError:
            default = None
        if default is not None and default[0].resolve() == explicit_path.resolve():
            return default
        return explicit_path, ToolOrigin.GUI

    found = _find_default(spec)
    if found is None:
        raise ToolNotFoundError(tr("找不到 {name}。{hint}", name=name, hint=_install_hint(spec)))
    return found


def _install_hint(spec: ToolSpec) -> str:
    """找不到工具時的補充說明 (含開頭換行); 這個平台沒有下載包時明講要自行安裝"""
    registry = load_registry()
    if spec.package in registry.unavailable:
        return "\n" + tr(
            "這個平台（{platform}）沒有提供 {name} 的自動下載，請自行安裝，"
            "並用環境變數 {env} 或系統 PATH 指定。",
            platform=registry.platform,
            name=spec.name,
            env=spec.env or tr("無"),
        )
    return f"\n{tr(spec.install_hint)}" if spec.install_hint else ""


def find_tool(name: str) -> Path | None:
    """找出工具路徑, 找不到時回傳 None (供 GUI 自動填入欄位使用)

    這裡把「找不到」降成 None 是因為呼叫端只是要預填欄位;
    真正的錯誤訊息由 check_tools() 在啟動時與分析前顯示。
    """
    try:
        return resolve_tool(name)[0]
    except ToolNotFoundError as e:
        logger.warning(tr("自動偵測 {name} 失敗：{error}", name=name, error=e))
        return None


def read_tool_version(path: Path, spec: ToolSpec) -> str:
    """執行版本指令並解析版本字串

    Raises:
        ToolError: 無法執行、逾時、非零結束碼, 或輸出中找不到版本 / Cannot run or parse.
    """
    cmd = [str(path), *spec.version_args]
    try:
        result = subprocess.run(
            cmd,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=VERSION_TIMEOUT_SECONDS,
            check=False,
            stdin=subprocess.DEVNULL,
        )
    except subprocess.TimeoutExpired as e:
        raise ToolError(
            tr(
                "{name} 沒有回應（超過 {seconds} 秒）：{command}",
                name=spec.name,
                seconds=VERSION_TIMEOUT_SECONDS,
                command=" ".join(cmd),
            )
        ) from e
    except OSError as e:
        raise ToolError(
            tr("{name} 無法執行：{path}\n原始錯誤：{error}", name=spec.name, path=path, error=e)
        ) from e

    output = f"{result.stdout}\n{result.stderr}".strip()
    if result.returncode != 0:
        raise ToolError(
            tr(
                "{name} 執行失敗（結束碼 {code}）：{command}\n輸出：{output}",
                name=spec.name,
                code=result.returncode,
                command=" ".join(cmd),
                output=output[:500] or tr("（無輸出）"),
            )
        )
    match = re.search(spec.version_regex, output)
    if match is None:
        raise ToolError(
            tr(
                "{name} 的版本輸出無法辨識：{command}\n輸出：{output}",
                name=spec.name,
                command=" ".join(cmd),
                output=output[:500] or tr("（無輸出）"),
            )
        )
    return match.group(1).strip()


def inspect_tool(name: str, explicit: str | None = None) -> ToolStatus:
    """檢查單一工具是否存在且能執行, 並取得版本"""
    spec = _get_spec(name)
    try:
        path, origin = resolve_tool(name, explicit)
    except ToolNotFoundError as e:
        return ToolStatus(name=name, path=None, origin=None, version=None, problem=str(e))
    try:
        version = read_tool_version(path, spec)
    except ToolError as e:
        return ToolStatus(name=name, path=path, origin=origin, version=None, problem=str(e))
    return ToolStatus(name=name, path=path, origin=origin, version=version, problem=None)


def check_tools(
    names: Iterable[str], explicit: Mapping[str, str] | None = None
) -> list[ToolStatus]:
    """啟動前檢查: 逐一確認工具存在且能執行, 結果同時寫進 log

    Preflight check for the given tools; results are logged.

    Args:
        names (Iterable[str]): 要檢查的工具名稱 / Tool names to check.
        explicit (Mapping[str, str] | None): GUI 指定的路徑 (工具名稱 → 路徑) / Paths given in the GUI.

    Returns:
        list[ToolStatus]: 每個工具的檢查結果 / One status per tool.
    """
    explicit = explicit or {}
    statuses = [inspect_tool(name, explicit.get(name)) for name in names]
    for status in statuses:
        if status.ok:
            logger.info(
                tr(
                    "工具檢查通過：{name} {version} | {origin} | {path}",
                    name=status.name,
                    version=status.version,
                    origin=tr(str(status.origin)),
                    path=status.path,
                )
            )
        else:
            logger.error(
                tr("工具檢查失敗：{name} | {problem}", name=status.name, problem=status.problem)
            )
    return statuses


def tool_paths(statuses: Iterable[ToolStatus]) -> dict[str, Path]:
    """取出檢查通過的工具路徑 (工具名稱 → 執行檔路徑)

    Raises:
        ToolError: 有工具未通過檢查 —— 呼叫端應先用 format_problems() 擋下, 走到這裡代表流程寫錯。
    """
    paths: dict[str, Path] = {}
    for status in statuses:
        if status.path is None or not status.ok:
            raise ToolError(
                tr(
                    "{name} 未通過檢查，不可用於分析：{problem}",
                    name=status.name,
                    problem=status.problem,
                )
            )
        paths[status.name] = status.path
    return paths


def _launcher_label() -> str:
    """訊息裡指啟動檔的寫法: 中文介面寫實際檔名; 其他語言只寫副檔名 (檔名含中文, 英文介面不放中文)"""
    name = get_launcher_name()
    if get_language() == DEFAULT_LANGUAGE:
        return name
    return tr("{suffix} 啟動檔", suffix=Path(name).suffix)


def format_problems(statuses: Iterable[ToolStatus]) -> str:
    """把檢查失敗的工具整理成給使用者看的中文訊息; 全部通過時回傳空字串"""
    failed = [s for s in statuses if not s.ok]
    if not failed:
        return ""
    lines = [tr("以下工具無法使用，請先排除後再執行分析："), ""]
    for status in failed:
        lines.append(f"● {status.name}")
        lines.extend(f"    {line}" for line in str(status.problem).splitlines())
        lines.append("")
    lines.append(
        tr(
            "可下載的工具請重新執行「{launcher}」，或在 app 資料夾執行：",
            launcher=_launcher_label(),
        )
    )
    lines.append("    uv run python -m src.utils.tools")
    return "\n".join(lines)


def _fetch(url: str, target: Path) -> None:
    """下載 (或續傳) 一次: target 已有部分內容時用 Range 從中斷處接續

    Raises:
        OSError: 連線失敗或中途斷線 (含 urllib 的 URLError) / Connection failed or dropped.
    """
    offset = target.stat().st_size if target.exists() else 0
    request = urllib.request.Request(url)
    if offset:
        request.add_header("Range", f"bytes={offset}-")
    try:
        response = urllib.request.urlopen(request, timeout=DOWNLOAD_TIMEOUT_SECONDS)
    except urllib.error.HTTPError as e:
        # 416: 要求的起點已在檔尾, 代表上次其實已下載完整, 交給後面的 sha256 驗證
        if e.code == 416 and offset:
            return
        raise
    with response:
        if offset and response.status != 206:
            offset = 0  # 伺服器不支援續傳, 從頭下載
        remaining = int(response.headers.get("Content-Length") or 0)
        total = offset + remaining
        received = offset
        next_report = (received / total if total else 0) + 0.2
        with target.open("ab" if offset else "wb") as f:
            while chunk := response.read(_CHUNK_SIZE):
                f.write(chunk)
                received += len(chunk)
                if total and received / total >= next_report:
                    logger.info(
                        tr(
                            "下載進度：{percent:.0%} ({received:.1f}/{total:.1f} MB)",
                            percent=received / total,
                            received=received / 1048576,
                            total=total / 1048576,
                        )
                    )
                    next_report += 0.2
    # 連線被對方提前關閉時 read() 只會回傳空資料而不會丟例外, 必須自己比對長度
    if total and received < total:
        raise OSError(
            tr("連線中斷：只收到 {received}/{total} bytes", received=received, total=total)
        )


def _download(url: str, target: Path, expected_sha256: str) -> None:
    """下載檔案到 target 並驗證 sha256

    斷線時自動續傳重試 (NCBI 的大檔在慢速網路上常中途斷線);
    重試用盡時保留已下載的部分, 下次執行可接續。sha256 不符時刪除下載檔。

    Raises:
        ToolDownloadError: 重試用盡仍無法完成, 或 sha256 不符 / Retries exhausted or hash mismatch.
    """
    if not url.startswith("https://"):
        raise ToolDownloadError(tr("拒絕下載非 https 網址：{url}", url=url))
    logger.info(tr("開始下載：{url}", url=url))

    def size() -> int:
        return target.stat().st_size if target.exists() else 0

    last_error: Exception | None = None
    stalled = 0  # 連續幾次連一個 byte 都沒收到
    attempt = 0
    for attempt in range(1, DOWNLOAD_ATTEMPTS + 1):
        before = size()
        try:
            _fetch(url, target)
            last_error = None
            break
        except (OSError, http.client.HTTPException) as e:
            last_error = e
            stalled = stalled + 1 if size() == before else 0
            logger.warning(
                tr(
                    "下載中斷（第 {attempt}/{attempts} 次，已收到 {size} MB）：{error}",
                    attempt=attempt,
                    attempts=DOWNLOAD_ATTEMPTS,
                    size=size() // 1048576,
                    error=e,
                )
            )
            # 完全連不上 (離線、被防火牆擋) 時重試沒有意義, 只會讓程式啟動前多等半分鐘;
            # 有收到資料才是「傳到一半斷線」, 值得續傳。
            if stalled >= DOWNLOAD_MAX_STALLED or attempt == DOWNLOAD_ATTEMPTS:
                break
            time.sleep(DOWNLOAD_RETRY_WAIT_SECONDS * attempt)
    if last_error is not None:
        raise ToolDownloadError(
            tr(
                "下載失敗（已嘗試 {attempt} 次）：{url}\n原始錯誤：{error}\n"
                "已下載的部分會保留，下次執行時接續。"
                "請確認這台電腦連得到上述網址（防火牆 / Proxy），或改用環境變數指定已安裝的執行檔。",
                attempt=attempt,
                url=url,
                error=last_error,
            )
        ) from last_error

    actual = sha256_of(target)
    if actual != expected_sha256:
        target.unlink(missing_ok=True)
        raise ToolDownloadError(
            tr(
                "下載檔 sha256 不符，已刪除：{url}\n預期：{expected}\n實際：{actual}\n"
                "可能是下載不完整、來源檔案被更換，或 tools.toml 的雜湊需要更新。",
                url=url,
                expected=expected_sha256,
                actual=actual,
            )
        )
    logger.info(tr("下載完成且 sha256 相符 ({size} MB)", size=target.stat().st_size // 1048576))


def _install_file(
    source_stream: IO[bytes],
    dest: Path,
    expected_sha256: str,
    label: str,
    executable: bool = False,
) -> None:
    """把資料流寫成 dest: 先寫 .part 並驗證雜湊, 通過才取代正式檔 (避免留下半個執行檔)

    executable 為 True 且不是 Windows 時補上執行權限: 從封存檔以串流寫出的檔案不會保留 mode。
    """
    dest.parent.mkdir(parents=True, exist_ok=True)
    part = dest.with_name(dest.name + ".part")
    with part.open("wb") as f:
        shutil.copyfileobj(source_stream, f, _CHUNK_SIZE)
    actual = sha256_of(part)
    if actual != expected_sha256:
        part.unlink(missing_ok=True)
        raise ToolDownloadError(
            tr(
                "{label} 解出的檔案 sha256 不符：{name}\n預期：{expected}\n實際：{actual}",
                label=label,
                name=dest.name,
                expected=expected_sha256,
                actual=actual,
            )
        )
    if executable and not is_windows():
        part.chmod(part.stat().st_mode | 0o111)
    try:
        part.replace(dest)
    except PermissionError as e:
        part.unlink(missing_ok=True)
        raise ToolDownloadError(
            tr(
                "無法寫入 {path}（檔案可能正在執行中，請關閉 Trim2Sort 後重試）\n原始錯誤：{error}",
                path=dest,
                error=e,
            )
        ) from e


def _safe_dest(dest: str) -> Path:
    """把 tools.toml 的 dest 轉成絕對路徑, 並確保沒有跑出 dependencies/"""
    deps_dir = get_dependencies_dir().resolve()
    target = (deps_dir / dest).resolve()
    if not target.is_relative_to(deps_dir):
        raise ValueError(tr("tools.toml：dest 不可指到 dependencies/ 之外：{dest}", dest=dest))
    return target


def _package_state(package: Package) -> dict[str, str]:
    """回傳套件中需要處理的檔案 (dest → 原因); 空字典代表全部就緒"""
    pending: dict[str, str] = {}
    for file in package.files:
        target = _safe_dest(file.dest)
        if not target.is_file():
            pending[file.dest] = _REASON_MISSING
        elif sha256_of(target) != file.sha256:
            pending[file.dest] = _REASON_HASH_MISMATCH
    return pending


def ensure_package(package: Package) -> bool:
    """確保套件的檔案都存在且雜湊相符, 必要時下載

    Returns:
        bool: 有實際下載回傳 True, 本來就齊全回傳 False / True if a download happened.

    Raises:
        ToolDownloadError: 下載或驗證失敗 / Download or verification failed.
    """
    pending = _package_state(package)
    if not pending:
        return False

    for dest, reason in pending.items():
        logger.info(
            tr(
                "{name} {version}：{dest} {reason}，準備下載",
                name=package.name,
                version=package.version,
                dest=dest,
                reason=tr(reason),
            )
        )

    # dependencies/ 內雜湊不符的既有檔案先備份再覆蓋 (可能是使用者自行放入的其他版本)。
    # 想固定使用自備的執行檔, 應以環境變數或 GUI 指定, 而不是放進 dependencies/。
    for dest, reason in pending.items():
        target = _safe_dest(dest)
        if reason != _REASON_MISSING:
            backup = target.with_name(target.name + ".bak")
            shutil.copy2(target, backup)
            logger.warning(
                tr(
                    "{dest} 與 tools.toml 不符，將以清單版本取代；原檔已備份為 {backup}",
                    dest=dest,
                    backup=backup.name,
                )
            )

    # 下載失敗時 .download/ 內的部分檔案會留著供下次續傳; 安裝階段結束後才整個清掉
    download_dir = get_dependencies_dir() / ".download"
    download_dir.mkdir(parents=True, exist_ok=True)
    # 檔名帶上雜湊前綴: tools.toml 換版本後, 上一版殘留的部分檔不會被當成新版的續傳起點
    archive = download_dir / f"{package.sha256[:12]}-{package.url.rsplit('/', 1)[-1]}"
    _download(package.url, archive, package.sha256)
    try:
        wanted = [f for f in package.files if f.dest in pending]
        if package.format == "zip":
            with zipfile.ZipFile(archive) as zf:
                for file in wanted:
                    try:
                        stream = zf.open(file.member)
                    except KeyError as e:
                        raise ToolDownloadError(
                            tr(
                                "{name} 封存檔內找不到：{member}",
                                name=package.name,
                                member=file.member,
                            )
                        ) from e
                    with stream:
                        _install_file(
                            stream,
                            _safe_dest(file.dest),
                            file.sha256,
                            package.name,
                            executable=file.tool is not None,
                        )
        else:
            # 只掃一遍封存檔: gz 無法隨機存取, 逐檔 extractfile 會讓每個檔案都從頭解壓一次
            remaining = {f.member: f for f in wanted}
            with tarfile.open(archive, "r:gz") as tar:
                for member in tar:
                    file = remaining.pop(member.name, None)
                    if file is None:
                        continue
                    stream = tar.extractfile(member)
                    if stream is None:
                        raise ToolDownloadError(
                            tr(
                                "{name} 封存檔內的 {member} 不是檔案",
                                name=package.name,
                                member=file.member,
                            )
                        )
                    with stream:
                        _install_file(
                            stream,
                            _safe_dest(file.dest),
                            file.sha256,
                            package.name,
                            executable=file.tool is not None,
                        )
                    if not remaining:
                        break
            if remaining:
                raise ToolDownloadError(
                    tr(
                        "{name} 封存檔內找不到：{member}",
                        name=package.name,
                        member=join_items(remaining),
                    )
                )
    finally:
        shutil.rmtree(download_dir, ignore_errors=True)

    logger.info(tr("{name} {version} 安裝完成", name=package.name, version=package.version))
    return True


def ensure_tools() -> list[str]:
    """下載所有缺少的可下載工具 (第一次執行時使用)

    Download every missing downloadable tool.

    已經能由環境變數或 dependencies/ 找到的工具不會觸發下載。
    單一套件失敗不會中斷其他套件; 失敗訊息集中回傳, 由呼叫端決定如何呈現。

    Returns:
        list[str]: 失敗訊息 (中文), 空串列代表全部就緒 / Error messages; empty means all ready.
    """
    registry = load_registry()
    errors: list[str] = []
    for name in sorted(registry.unavailable):
        # 不算錯誤: 使用者可能已用環境變數或 PATH 提供; 真的找不到時由 check_tools 的說明回報
        logger.warning(
            tr(
                "{name}：這個平台（{platform}）沒有提供自動下載，請自行安裝並用環境變數或系統 PATH 指定",
                name=name,
                platform=registry.platform,
            )
        )
    for package in registry.packages.values():
        specs = [s for s in registry.tools.values() if s.package == package.name]
        # 該套件的工具全都由環境變數指定時, 使用者已自備執行檔, 不需要下載
        if specs and all(s.env and _clean_path_text(os.environ.get(s.env)) for s in specs):
            logger.info(tr("{name}：已由環境變數指定，略過下載", name=package.name))
            continue
        try:
            ensure_package(package)
        except ToolError as e:
            logger.error(tr("{name} 準備失敗：{error}", name=package.name, error=e))
            errors.append(f"{package.name}: {e}")
        except (OSError, tarfile.TarError, zipfile.BadZipFile, ValueError) as e:
            # 磁碟已滿、沒有寫入權限、封存檔損壞等: 同樣回報給呼叫端, 不能讓程式在視窗出現前就崩潰
            logger.exception(tr("{name} 安裝失敗", name=package.name))
            errors.append(
                tr(
                    "{name}：安裝失敗 ({error})",
                    name=package.name,
                    error=f"{type(e).__name__}: {e}",
                )
            )
    return errors


def _git(*args: str) -> str | None:
    """執行 git 指令; 失敗 (沒裝 git、不是倉庫、沒有上游) 時回傳 None"""
    try:
        result = subprocess.run(
            ["git", *args],
            cwd=get_workspace_root(),
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=VERSION_TIMEOUT_SECONDS,
            check=False,
            stdin=subprocess.DEVNULL,
        )
    except (OSError, subprocess.TimeoutExpired):
        return None
    if result.returncode != 0:
        return None
    return result.stdout


def _parse_porcelain_z(output: str) -> tuple[str, ...]:
    """解析 `git status --porcelain -z` 的輸出, 回傳有變動的檔案路徑

    用 -z 是因為預設格式會把中文檔名轉成八進位跳脫並加上引號。
    每筆為 "XY 路徑", 以 NUL 分隔; 改名/複製的項目後面會多跟一筆原始路徑, 要跳過。
    """
    paths: list[str] = []
    entries = iter(output.split("\0"))
    for entry in entries:
        if len(entry) <= 3:
            continue
        paths.append(entry[3:])
        if entry[0] in "RC":
            next(entries, None)
    return tuple(paths)


def get_app_version() -> AppVersion:
    """取得 Trim2Sort 本身的 git 版本狀態

    啟動檔的 git pull 失敗時程式仍會以舊版啟動; 這裡提供的資訊讓啟動畫面與
    versions.txt 能明確指出「現在跑的是哪一版、是否落後」, 而不是靜靜地跑舊程式。
    """
    commit = _git("rev-parse", "--short", "HEAD")
    branch = _git("rev-parse", "--abbrev-ref", "HEAD")
    behind_text = _git("rev-list", "--count", "HEAD..@{upstream}")
    behind = int(behind_text) if behind_text is not None and behind_text.strip().isdigit() else None
    status = _git("status", "--porcelain", "-z", "--untracked-files=no")
    return AppVersion(
        commit=commit.strip() if commit else None,
        branch=branch.strip() if branch else None,
        behind=behind,
        modified_files=_parse_porcelain_z(status) if status else (),
        version=read_project_version(),
    )


def read_project_version() -> str | None:
    """讀取 pyproject.toml 的版本號 (版本號的唯一來源); 讀不到時回傳 None"""
    try:
        with (get_app_root() / "pyproject.toml").open("rb") as f:
            return str(tomllib.load(f)["project"]["version"])
    except (OSError, ValueError, KeyError) as e:
        logger.warning(tr("讀不到 pyproject.toml 的版本號：{error}", error=e))
        return None


@lru_cache(maxsize=1)
def get_version_label() -> str:
    """這次執行的版本標示 (整個程式執行期間不會變, 只查一次)"""
    return get_app_version().label


def get_window_title(name: str) -> str:
    """視窗標題: 名稱加上版本號 (只有 vX.Y.Z, 不含 commit); 讀不到版本號時只回傳名稱"""
    version = get_version_number()
    return f"{name} v{version}" if version else name


@lru_cache(maxsize=1)
def get_version_number() -> str | None:
    """pyproject.toml 的版本號 (執行期間不會變, 只讀一次)"""
    return read_project_version()


def format_outdated_warning(app: AppVersion) -> str:
    """程式落後遠端時給使用者的中文說明; 沒有落後 (或查不到) 時回傳空字串"""
    if not app.is_outdated:
        return ""
    lines = [
        tr(
            "目前執行的不是最新版本（落後 {count} 個更新，目前版本 {label}）。",
            count=app.behind,
            label=app.label,
        ),
        tr("自動更新 (git pull) 沒有成功，新版的修正尚未生效。"),
    ]
    if app.modified_files:
        lines.append("")
        lines.append(tr("以下檔案有本機修改，這通常就是更新被擋下的原因："))
        lines.extend(f"    {name}" for name in app.modified_files)
        lines.append(
            tr("請先還原或另存這些修改，再重新執行 {launcher}。", launcher=_launcher_label())
        )
    else:
        lines.append(
            tr(
                "請確認網路連線後重新執行 {launcher}，並留意視窗中 git 的錯誤訊息。",
                launcher=_launcher_label(),
            )
        )
    return "\n".join(lines)


def _program_lines(app: AppVersion) -> list[str]:
    """[Trim2Sort] 區段: 程式版本、git 狀態、Python 與作業系統 (versions.txt 與診斷資訊共用)"""
    behind = tr("查不到") if app.behind is None else str(app.behind)
    return [
        "[Trim2Sort]",
        tr("版本：{label}", label=app.label),
        tr("commit: {commit}", commit=app.commit or tr("查不到（非 git 倉庫或未安裝 git）")),
        tr("branch: {branch}", branch=app.branch or tr("查不到")),
        tr("落後遠端的更新數：{count}", count=behind),
        tr("本機修改的檔案：{files}", files=", ".join(app.modified_files) or tr("無")),
        f"Python: {platform.python_version()}",
        tr("作業系統：{os}", os=platform.platform()),
    ]


def _tool_lines(statuses: Iterable[ToolStatus]) -> list[str]:
    """[工具] 區段: 每個工具的版本、來源、路徑與問題 (versions.txt 與診斷資訊共用)"""
    lines = [tr("[工具]")]
    for status in statuses:
        version = status.version or tr("未取得版本")
        lines.append(tr("{name}：{version}", name=status.name, version=version))
        origin = tr(str(status.origin)) if status.origin else tr("找不到")
        lines.append(tr("    來源：{origin}", origin=origin))
        lines.append(tr("    路徑：{path}", path=status.path or tr("找不到")))
        if status.problem:
            lines.append(tr("    問題：{problem}", problem=status.problem.splitlines()[0]))
    return lines


def format_diagnostics(statuses: Iterable[ToolStatus]) -> str:
    """組成「貼給維護者」用的診斷文字: 程式版本、環境、各工具狀態與 log 檔位置

    Build the diagnostics text a user can paste to the maintainer.
    """
    lines = [
        *_program_lines(get_app_version()),
        "",
        *_tool_lines(statuses),
        "",
        tr("log 檔：{path}", path=get_log_file()),
    ]
    return "\n".join(lines) + "\n"


def append_version(message: str) -> str:
    """在錯誤 / 警告訊息最後加上版本標示, 讓使用者截圖回報時帶著版本"""
    return f"{message}\n\n{tr('版本：{label}', label=get_version_label())}"


def write_versions_file(
    output_file: Path,
    statuses: Iterable[ToolStatus],
    parameters: Mapping[str, object] | None = None,
) -> Path:
    """把本次分析使用的程式與工具版本寫成文字檔

    Write the program and tool versions used for this analysis.

    Args:
        output_file (Path): 輸出檔路徑 / Output file path.
        statuses (Iterable[ToolStatus]): check_tools() 的結果 / Result of check_tools().
        parameters (Mapping[str, object] | None): 這次分析的參數 (Primer、門檻、資料庫等) / Analysis parameters.

    Returns:
        Path: 寫入的檔案路徑 / The written file path.
    """
    lines = [
        tr("記錄時間：{time}", time=datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
        "",
        *_program_lines(get_app_version()),
        "",
        *_tool_lines(statuses),
    ]
    if parameters:
        lines += ["", tr("[分析參數]")]
        lines.extend(f"{key}: {value}" for key, value in parameters.items())
    output_file.write_text("\n".join(lines) + "\n", encoding="utf-8")
    logger.info(tr("已寫入版本記錄：{path}", path=output_file))
    return output_file


def main() -> int:
    """命令列入口: 下載缺少的工具並列出所有工具狀態

    Returns:
        int: 0 表示全部工具就緒, 1 表示有工具無法使用 / 0 if all tools are ready, else 1.
    """
    # 延後 import: ui_state 之後可能 import tools, 放在模組層級會有循環 import 的風險
    from src.utils.ui_state import apply_saved_language

    apply_saved_language()  # 在輸出任何訊息前套用使用者上次選的語言
    parser = argparse.ArgumentParser(description=tr("Trim2Sort 外部工具下載與檢查"))
    parser.add_argument("--check", action="store_true", help=tr("只檢查，不下載"))
    args = parser.parse_args()

    init_logger(level="INFO", log_file=get_log_file())

    try:
        registry = load_registry()
    except ToolRegistryError as e:
        logger.error(str(e))
        return 1
    errors: list[str] = [] if args.check else ensure_tools()
    statuses = check_tools(registry.tools)

    for message in errors:
        logger.error(message)
    failed = [s for s in statuses if not s.ok]
    if failed:
        logger.error(
            tr(
                "{count} 個工具無法使用：{names}",
                count=len(failed),
                names=join_items(s.name for s in failed),
            )
        )
        return 1
    logger.info(tr("工具全部就緒（{count} 個）", count=len(statuses)))
    return 0


if __name__ == "__main__":
    sys.exit(main())
