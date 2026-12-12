"""src/utils/tools.py 的測試

重點放在「出錯時會不會被擋下來」: 雜湊不符、明確指定卻不存在、斷線續傳、查找順序。
另含診斷資訊、versions.txt 與視窗標題的版本標示 (介面與流程共用的同一組函式)。
"""

import hashlib
import io
from pathlib import Path
import re
import subprocess
import sys
import tarfile

import pytest

from src.utils import tools
from src.utils.path_utils import get_log_file

# 假清單用的平台代號 (與真實平台無關, 讓這些測試在 Windows / Linux / macOS 上行為相同)
TEST_PLATFORM = "test-x64"


def _sha(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def _registry(deps_dir: Path, exe_bytes: bytes = b"exe") -> tools.Registry:
    """建立只含一個可下載工具 demo 的假清單"""
    return tools.parse_registry(
        {
            "tools": {
                "demo": {
                    "source": "download",
                    "package": "demo",
                    "env": "TRIM2SORT_TEST_DEMO",
                    "names": ["trim2sort-demo-not-on-path"],
                    "version_args": ["--version"],
                    "version_regex": r"(\S+)",
                }
            },
            "packages": {
                "demo": {
                    "version": "1.0",
                    "platforms": {
                        TEST_PLATFORM: {
                            "url": "https://example.invalid/demo.tar.gz",
                            "sha256": "0" * 64,
                            "format": "tar.gz",
                            "files": [
                                {
                                    "member": "pkg/bin/demo.exe",
                                    "dest": "bin/demo.exe",
                                    "sha256": _sha(exe_bytes),
                                    "tool": "demo",
                                }
                            ],
                        }
                    },
                }
            },
        },
        TEST_PLATFORM,
    )


@pytest.fixture
def deps(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> Path:
    """把 dependencies/ 與工具清單換成暫存的假環境"""
    deps_dir = tmp_path / "dependencies"
    deps_dir.mkdir()
    monkeypatch.setattr(tools, "get_dependencies_dir", lambda: deps_dir)
    monkeypatch.setattr(tools, "load_registry", lambda: _registry(deps_dir))
    monkeypatch.delenv("TRIM2SORT_TEST_DEMO", raising=False)
    return deps_dir


def _make_tar(path: Path, member: str, data: bytes) -> None:
    with tarfile.open(path, "w:gz") as tar:
        info = tarfile.TarInfo(member)
        info.size = len(data)
        tar.addfile(info, io.BytesIO(data))


# ---------- 真實清單 ----------


def test_real_registry_is_consistent() -> None:
    """dependencies/tools.toml 能被解析, 且每個下載工具都指向存在的套件檔案"""
    tools.load_registry.cache_clear()
    registry = tools.load_registry()
    assert set(registry.tools) == {
        "cutadapt",
        "vsearch",
        "blastn",
        "makeblastdb",
        "blastdb_aliastool",
    }
    for package in registry.packages.values():
        assert package.url.startswith("https://")
        assert len(package.sha256) == 64
        for file in package.files:
            assert len(file.sha256) == 64


SUPPORTED_PLATFORMS = {"win-x64", "linux-x64", "linux-arm64", "macos-arm64", "macos-x64"}


def test_real_registry_covers_every_supported_platform() -> None:
    """真實的 tools.toml: 每個列出的平台代號都是已知的, 且每個套件都有該平台的下載包"""
    import tomllib

    with tools.get_registry_path().open("rb") as f:
        data = tomllib.load(f)
    assert data["packages"], "空跑防護: tools.toml 應該有套件"
    for name, package in data["packages"].items():
        assert set(package["platforms"]) <= SUPPORTED_PLATFORMS, name
        assert set(package["platforms"]) == SUPPORTED_PLATFORMS, name
    for platform_key in SUPPORTED_PLATFORMS:
        registry = tools.parse_registry(data, platform_key)
        assert registry.platform == platform_key
        assert not registry.unavailable
        for spec in registry.tools.values():
            if spec.source is tools.ToolSource.DOWNLOAD:
                assert spec.path, (platform_key, spec.name)
        for package in registry.packages.values():
            assert package.url.startswith("https://")


def test_real_registry_windows_keeps_exe_paths() -> None:
    import tomllib

    with tools.get_registry_path().open("rb") as f:
        registry = tools.parse_registry(tomllib.load(f), "win-x64")
    assert registry.tools["vsearch"].path == "vsearch/vsearch.exe"
    assert registry.tools["blastn"].path == "blast+/bin/blastn.exe"
    assert registry.tools["blastdb_aliastool"].path == "blast+/bin/blastdb_aliastool.exe"


# ---------- 平台選擇 ----------


@pytest.mark.parametrize(
    ("sys_platform", "machine", "expected", "launcher"),
    [
        ("win32", "AMD64", "win-x64", "execute(開啟請按我).bat"),
        ("linux", "x86_64", "linux-x64", "execute.sh"),
        ("linux", "aarch64", "linux-arm64", "execute.sh"),
        ("darwin", "arm64", "macos-arm64", "execute(開啟請按我).command"),
        ("darwin", "x86_64", "macos-x64", "execute(開啟請按我).command"),
        ("freebsd14", "amd64", "freebsd14-x64", "execute.sh"),
        ("linux", "riscv64", "linux-riscv64", "execute.sh"),
    ],
)
def test_platform_key_and_launcher_name(
    monkeypatch: pytest.MonkeyPatch, sys_platform: str, machine: str, expected: str, launcher: str
) -> None:
    from src.utils import path_utils

    monkeypatch.setattr(path_utils.sys, "platform", sys_platform)
    monkeypatch.setattr(path_utils.platform, "machine", lambda: machine)
    assert path_utils.get_platform_key() == expected
    assert path_utils.get_launcher_name() == launcher
    assert path_utils.is_windows() == (sys_platform == "win32")


@pytest.mark.parametrize(
    ("platform_key", "vsearch_path", "blastn_path"),
    [
        ("win-x64", "vsearch/vsearch.exe", "blast+/bin/blastn.exe"),
        ("linux-x64", "vsearch/vsearch", "blast+/bin/blastn"),
        ("linux-arm64", "vsearch/vsearch", "blast+/bin/blastn"),
        ("macos-arm64", "vsearch/vsearch", "blast+/bin/blastn"),
        ("macos-x64", "vsearch/vsearch", "blast+/bin/blastn"),
    ],
)
def test_real_registry_selects_package_for_platform(
    monkeypatch: pytest.MonkeyPatch, platform_key: str, vsearch_path: str, blastn_path: str
) -> None:
    """模擬各平台: load_registry 依 get_platform_key() 選下載包, 網址帶有對應的平台字樣"""
    monkeypatch.setattr(tools, "get_platform_key", lambda: platform_key)
    tools.load_registry.cache_clear()
    try:
        registry = tools.load_registry()
    finally:
        tools.load_registry.cache_clear()
    assert registry.platform == platform_key
    assert registry.tools["vsearch"].path == vsearch_path
    assert registry.tools["blastn"].path == blastn_path
    markers = {
        "win-x64": ("win",),
        "linux-x64": ("linux",),
        "linux-arm64": ("linux", "aarch64"),
        "macos-arm64": ("macos", "aarch64"),
        "macos-x64": ("macos", "x64", "x86_64"),
    }[platform_key]
    for package in registry.packages.values():
        assert any(m in package.url for m in markers), package.url


def test_unsupported_platform_says_to_install_it_yourself(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """沒有下載包的平台: 不下載、不當成錯誤, 但找不到時明講要自行安裝並指出環境變數"""
    real_registry_path = tools.get_registry_path()
    monkeypatch.setattr(tools, "get_platform_key", lambda: "linux-riscv64")
    monkeypatch.setattr(tools, "get_registry_path", lambda: real_registry_path)
    monkeypatch.setattr(tools, "get_dependencies_dir", lambda: tmp_path)
    monkeypatch.setenv("PATH", str(tmp_path))
    for var in ("TRIM2SORT_VSEARCH", "TRIM2SORT_BLASTN", "TRIM2SORT_MAKEBLASTDB"):
        monkeypatch.delenv(var, raising=False)
    tools.load_registry.cache_clear()
    try:
        assert tools.ensure_tools() == []  # 沒有可下載的套件, 也不算失敗
        status = tools.inspect_tool("vsearch")
    finally:
        tools.load_registry.cache_clear()
    assert not status.ok
    assert status.problem is not None
    assert "linux-riscv64" in status.problem
    assert "TRIM2SORT_VSEARCH" in status.problem
    assert "自行安裝" in status.problem


@pytest.mark.skipif(sys.platform == "win32", reason="POSIX 才有執行權限位元")
def test_installed_tool_executable_gets_exec_bit(deps: Path, tmp_path: Path) -> None:
    """tar 以串流寫出的檔案沒有 mode: 工具的執行檔要補上 x, 附屬檔案不補"""
    stream = io.BytesIO(b"exe")
    tools._install_file(stream, deps / "bin" / "demo", _sha(b"exe"), "demo", executable=True)
    tools._install_file(io.BytesIO(b"exe"), deps / "bin" / "data", _sha(b"exe"), "demo")
    assert (deps / "bin" / "demo").stat().st_mode & 0o111 == 0o111
    assert (deps / "bin" / "data").stat().st_mode & 0o111 == 0


@pytest.mark.parametrize(
    ("sys_platform", "expected"),
    [("linux", ["xdg-open"]), ("darwin", ["open"])],
)
def test_open_with_default_app_uses_platform_opener(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path, sys_platform: str, expected: list[str]
) -> None:
    from src.utils import path_utils

    calls: list[list[str]] = []
    monkeypatch.setattr(path_utils.sys, "platform", sys_platform)
    monkeypatch.setattr(path_utils.platform, "machine", lambda: "x86_64")
    monkeypatch.setattr(path_utils.subprocess, "Popen", lambda cmd, **_kw: calls.append(cmd))
    path_utils.open_with_default_app(tmp_path)
    assert calls == [[*expected, str(tmp_path)]]


def test_open_with_default_app_on_windows_uses_startfile(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    from src.utils import path_utils

    opened: list[Path] = []
    monkeypatch.setattr(path_utils.sys, "platform", "win32")
    monkeypatch.setattr(path_utils.platform, "machine", lambda: "AMD64")
    monkeypatch.setattr(path_utils.os, "startfile", opened.append, raising=False)
    path_utils.open_with_default_app(tmp_path)
    assert opened == [tmp_path]


def test_open_with_default_app_missing_opener_is_oserror(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """沒有 xdg-open 時要丟 OSError (呼叫端會顯示錯誤), 不可靜靜沒反應"""
    from src.utils import path_utils

    def missing(*_a: object, **_k: object) -> None:
        raise FileNotFoundError("xdg-open")

    monkeypatch.setattr(path_utils.sys, "platform", "linux")
    monkeypatch.setattr(path_utils.platform, "machine", lambda: "x86_64")
    monkeypatch.setattr(path_utils.subprocess, "Popen", missing)
    with pytest.raises(OSError, match="xdg-open"):
        path_utils.open_with_default_app(tmp_path)


def test_registry_rejects_non_https_url(tmp_path: Path) -> None:
    data = {
        "packages": {
            "p": {
                "version": "1",
                "platforms": {
                    TEST_PLATFORM: {
                        "url": "http://example.invalid/x",
                        "sha256": "0" * 64,
                        "format": "zip",
                        "files": [{"member": "x.exe", "dest": "x.exe", "sha256": "0" * 64}],
                    }
                },
            }
        }
    }
    with pytest.raises(ValueError, match="https"):
        tools.parse_registry(data, TEST_PLATFORM)


def _one_tool_data(platforms: dict) -> dict:
    """一個工具 t、一個套件 p 的清單資料; platforms 是 packages.p.platforms 的內容"""
    return {
        "tools": {
            "t": {
                "source": "download",
                "package": "p",
                "names": ["t"],
                "version_args": [],
                "version_regex": "(.*)",
            }
        },
        "packages": {"p": {"version": "1", "platforms": platforms}},
    }


def _platform_entry(tool: str | None = "t") -> dict:
    file: dict = {"member": "x", "dest": "bin/x", "sha256": "0" * 64}
    if tool:
        file["tool"] = tool
    return {
        "url": "https://example.invalid/x",
        "sha256": "0" * 64,
        "format": "zip",
        "files": [file],
    }


def test_registry_rejects_platform_without_the_tool_executable() -> None:
    """任一平台的下載包少了工具的執行檔都要擋下 (即使不是目前這個平台)"""
    data = _one_tool_data({"linux-x64": _platform_entry(), "macos-arm64": _platform_entry(None)})
    with pytest.raises(ValueError, match=r"macos-arm64"):
        tools.parse_registry(data, "linux-x64")


def test_registry_picks_only_the_current_platform() -> None:
    data = _one_tool_data({"linux-x64": _platform_entry(), "macos-arm64": _platform_entry()})
    registry = tools.parse_registry(data, "macos-arm64")
    assert registry.platform == "macos-arm64"
    assert set(registry.packages) == {"p"}
    assert registry.tools["t"].path == "bin/x"
    assert not registry.unavailable


def test_registry_marks_platform_without_download_as_unavailable() -> None:
    """這個平台沒有下載包: 不收錄套件、工具沒有 path, 並列入 unavailable"""
    data = _one_tool_data({"linux-x64": _platform_entry()})
    registry = tools.parse_registry(data, "linux-riscv64")
    assert not registry.packages
    assert registry.unavailable == {"p"}
    assert registry.tools["t"].path is None


# ---------- 查找順序 ----------


def test_resolve_order_gui_env_bundled(
    deps: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    bundled = deps / "bin" / "demo.exe"
    bundled.parent.mkdir()
    bundled.write_bytes(b"exe")
    env_exe = tmp_path / "env_demo.exe"
    env_exe.write_bytes(b"env")
    gui_exe = tmp_path / "gui_demo.exe"
    gui_exe.write_bytes(b"gui")

    assert tools.resolve_tool("demo") == (bundled, tools.ToolOrigin.BUNDLED)

    monkeypatch.setenv("TRIM2SORT_TEST_DEMO", str(env_exe))
    assert tools.resolve_tool("demo") == (env_exe, tools.ToolOrigin.ENV)

    assert tools.resolve_tool("demo", str(gui_exe)) == (gui_exe, tools.ToolOrigin.GUI)


def test_gui_path_equal_to_default_reports_real_origin(deps: Path) -> None:
    """GUI 欄位是自動填入的路徑時, 來源應回報真正的出處而不是 GUI 指定"""
    bundled = deps / "bin" / "demo.exe"
    bundled.parent.mkdir()
    bundled.write_bytes(b"exe")
    assert tools.resolve_tool("demo", str(bundled))[1] is tools.ToolOrigin.BUNDLED


def test_env_pointing_to_missing_file_does_not_fall_back(
    deps: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """環境變數指錯時要報錯, 不可悄悄改用 dependencies/ 裡的另一個版本"""
    bundled = deps / "bin" / "demo.exe"
    bundled.parent.mkdir()
    bundled.write_bytes(b"exe")
    monkeypatch.setenv("TRIM2SORT_TEST_DEMO", str(tmp_path / "missing.exe"))
    with pytest.raises(tools.ToolNotFoundError, match="TRIM2SORT_TEST_DEMO"):
        tools.resolve_tool("demo")


def test_missing_gui_path_is_an_error(deps: Path, tmp_path: Path) -> None:
    with pytest.raises(tools.ToolNotFoundError, match="不存在"):
        tools.resolve_tool("demo", str(tmp_path / "nope.exe"))


def test_missing_tool_reports_problem_not_crash(deps: Path) -> None:
    status = tools.inspect_tool("demo")
    assert not status.ok
    assert status.path is None
    assert "找不到 demo" in str(status.problem)
    assert "demo" in tools.format_problems([status])


# ---------- 版本 ----------


def _python_spec(regex: str) -> tools.ToolSpec:
    return tools.ToolSpec(
        name="python",
        source=tools.ToolSource.VENV,
        names=("python",),
        version_args=("--version",),
        version_regex=regex,
    )


def test_read_tool_version_parses_output() -> None:
    version = tools.read_tool_version(Path(sys.executable), _python_spec(r"Python (\S+)"))
    assert version.startswith(f"{sys.version_info.major}.{sys.version_info.minor}")


def test_read_tool_version_unrecognized_output_is_error() -> None:
    with pytest.raises(tools.ToolError, match="無法辨識"):
        tools.read_tool_version(Path(sys.executable), _python_spec(r"NoSuchTool (\S+)"))


def test_read_tool_version_nonzero_exit_is_error() -> None:
    spec = tools.ToolSpec(
        name="python",
        source=tools.ToolSource.VENV,
        names=("python",),
        version_args=("-c", "import sys; sys.exit(3)"),
        version_regex=r"(\S+)",
    )
    with pytest.raises(tools.ToolError, match="結束碼 3"):
        tools.read_tool_version(Path(sys.executable), spec)


# ---------- 下載與驗證 ----------


class _FakeResponse(io.BytesIO):
    """模擬 urlopen 的回應; cut 可讓連線在指定位元組數後提前結束"""

    def __init__(self, data: bytes, status: int, declared_length: int) -> None:
        super().__init__(data)
        self.status = status
        self.headers = {"Content-Length": str(declared_length)}


class _FakeUrlopen:
    """假的 urlopen: 依 drop_after 依序決定每次連線送出多少 bytes 後斷線 (空串列 = 不斷線)

    calls 記錄每次連線要求的起始位置, 用來確認是不是從中斷處續傳。
    """

    def __init__(self, payload: bytes, drop_after: list[int]) -> None:
        self.payload = payload
        self.drop_after = drop_after
        self.calls: list[int] = []

    def __call__(self, request, timeout: float = 0) -> _FakeResponse:
        range_header = request.get_header("Range")
        offset = int(range_header.removeprefix("bytes=").rstrip("-")) if range_header else 0
        self.calls.append(offset)
        rest = self.payload[offset:]
        sent = rest[: self.drop_after.pop(0)] if self.drop_after else rest
        return _FakeResponse(sent, 206 if offset else 200, len(rest))


def test_download_verifies_sha256(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    payload = b"hello tools" * 1000
    monkeypatch.setattr(tools.urllib.request, "urlopen", _FakeUrlopen(payload, []))
    target = tmp_path / "ok.bin"
    tools._download("https://example.invalid/ok.bin", target, _sha(payload))
    assert target.read_bytes() == payload


def test_download_hash_mismatch_deletes_file(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    payload = b"tampered"
    monkeypatch.setattr(tools.urllib.request, "urlopen", _FakeUrlopen(payload, []))
    target = tmp_path / "bad.bin"
    with pytest.raises(tools.ToolDownloadError, match="sha256 不符"):
        tools._download("https://example.invalid/bad.bin", target, "0" * 64)
    assert not target.exists()


def test_download_resumes_after_dropped_connection(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """連線中途被切斷 (read 回傳空資料而非例外) 時要從中斷處續傳, 最後雜湊仍須相符"""
    payload = bytes(range(256)) * 400
    urlopen = _FakeUrlopen(payload, [1000, 5000])
    monkeypatch.setattr(tools.urllib.request, "urlopen", urlopen)
    monkeypatch.setattr(tools, "DOWNLOAD_RETRY_WAIT_SECONDS", 0)
    target = tmp_path / "resume.bin"
    tools._download("https://example.invalid/resume.bin", target, _sha(payload))
    assert target.read_bytes() == payload
    assert urlopen.calls == [0, 1000, 6000]


def test_download_gives_up_and_keeps_partial(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    payload = b"x" * 10_000
    monkeypatch.setattr(tools.urllib.request, "urlopen", _FakeUrlopen(payload, [10] * 99))
    monkeypatch.setattr(tools, "DOWNLOAD_RETRY_WAIT_SECONDS", 0)
    target = tmp_path / "partial.bin"
    with pytest.raises(tools.ToolDownloadError, match="已嘗試 5 次"):
        tools._download("https://example.invalid/partial.bin", target, _sha(payload))
    assert target.stat().st_size == 10 * tools.DOWNLOAD_ATTEMPTS


def test_download_rejects_non_https(tmp_path: Path) -> None:
    with pytest.raises(tools.ToolDownloadError, match="https"):
        tools._download("http://example.invalid/x", tmp_path / "x", "0" * 64)


def _stub_download(archive_source: Path):
    def download(url: str, target: Path, expected_sha256: str) -> None:
        target.write_bytes(archive_source.read_bytes())

    return download


def test_ensure_package_extracts_and_verifies(
    deps: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    archive = tmp_path / "demo.tar.gz"
    _make_tar(archive, "pkg/bin/demo.exe", b"exe")
    monkeypatch.setattr(tools, "_download", _stub_download(archive))
    package = tools.load_registry().packages["demo"]

    assert tools.ensure_package(package) is True
    assert (deps / "bin" / "demo.exe").read_bytes() == b"exe"
    assert not (deps / ".download").exists()
    # 第二次已齊全, 不應再下載
    assert tools.ensure_package(package) is False


def test_ensure_package_rejects_wrong_member_hash(
    deps: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """封存檔內的執行檔與清單雜湊不符時不可安裝, 也不可留下半成品"""
    archive = tmp_path / "demo.tar.gz"
    _make_tar(archive, "pkg/bin/demo.exe", b"not the expected exe")
    monkeypatch.setattr(tools, "_download", _stub_download(archive))
    package = tools.load_registry().packages["demo"]

    with pytest.raises(tools.ToolDownloadError, match="sha256 不符"):
        tools.ensure_package(package)
    assert not (deps / "bin" / "demo.exe").exists()
    assert not list((deps / "bin").glob("*.part"))


def test_ensure_package_reports_missing_archive_member(
    deps: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    archive = tmp_path / "demo.tar.gz"
    _make_tar(archive, "pkg/bin/renamed.exe", b"exe")
    monkeypatch.setattr(tools, "_download", _stub_download(archive))

    with pytest.raises(tools.ToolDownloadError, match="找不到"):
        tools.ensure_package(tools.load_registry().packages["demo"])
    assert not (deps / "bin" / "demo.exe").exists()


def test_ensure_package_backs_up_mismatched_existing_file(
    deps: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    existing = deps / "bin" / "demo.exe"
    existing.parent.mkdir()
    existing.write_bytes(b"someone else's build")
    archive = tmp_path / "demo.tar.gz"
    _make_tar(archive, "pkg/bin/demo.exe", b"exe")
    monkeypatch.setattr(tools, "_download", _stub_download(archive))

    tools.ensure_package(tools.load_registry().packages["demo"])
    assert existing.read_bytes() == b"exe"
    assert (deps / "bin" / "demo.exe.bak").read_bytes() == b"someone else's build"


def test_ensure_tools_collects_errors_instead_of_raising(
    deps: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    def failing_download(url: str, target: Path, expected_sha256: str) -> None:
        raise tools.ToolDownloadError("下載失敗：模擬離線")

    monkeypatch.setattr(tools, "_download", failing_download)
    errors = tools.ensure_tools()
    assert len(errors) == 1
    assert "模擬離線" in errors[0]


def test_ensure_tools_skips_package_provided_by_env(
    deps: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    own = tmp_path / "own.exe"
    own.write_bytes(b"own")
    monkeypatch.setenv("TRIM2SORT_TEST_DEMO", str(own))

    def must_not_download(url: str, target: Path, expected_sha256: str) -> None:
        raise AssertionError("已由環境變數指定，不應下載")

    monkeypatch.setattr(tools, "_download", must_not_download)
    assert tools.ensure_tools() == []


# ---------- 版本狀態訊息 ----------


def test_outdated_warning_names_modified_files() -> None:
    app = tools.AppVersion(
        commit="abc1234", branch="main", behind=1, modified_files=("scripts/x.py",)
    )
    message = tools.format_outdated_warning(app)
    assert "落後 1 個更新" in message
    assert "scripts/x.py" in message


def test_unknown_behind_is_not_reported_as_up_to_date_or_outdated() -> None:
    """查不到落後數 (None) 不等於 0: 不警告, 但 versions.txt 要寫「查不到」而不是 0"""
    app = tools.AppVersion(commit=None, branch=None, behind=None, modified_files=())
    assert tools.format_outdated_warning(app) == ""
    assert not app.is_outdated


def test_versions_file_records_missing_tool(deps: Path, tmp_path: Path) -> None:
    status = tools.inspect_tool("demo")
    output = tools.write_versions_file(tmp_path / "versions.txt", [status])
    text = output.read_text(encoding="utf-8")
    assert "demo：未取得版本" in text
    assert "落後遠端的更新數" in text


def _run_git(cwd: Path, *args: str) -> None:
    subprocess.run(
        ["git", "-c", "user.name=test", "-c", "user.email=test@example.invalid", *args],
        cwd=cwd,
        check=True,
        capture_output=True,
    )


def test_app_version_detects_blocked_update(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """重現實際發生過的狀況: 遠端有新 commit, 本機同一支檔案有未提交修改 → pull 被擋, 程式跑舊版

    程式必須看得出「落後 1 個更新」以及是哪個檔案的修改擋住更新 (含中文檔名)。
    """
    upstream = tmp_path / "upstream"
    upstream.mkdir()
    _run_git(upstream, "init", "-q", "-b", "main")
    (upstream / "建庫腳本.py").write_text("v1\n", encoding="utf-8")
    _run_git(upstream, "add", ".")
    _run_git(upstream, "commit", "-q", "-m", "v1")

    clone = tmp_path / "clone"
    _run_git(tmp_path, "clone", "-q", str(upstream), str(clone))

    (upstream / "建庫腳本.py").write_text("v2\n", encoding="utf-8")
    _run_git(upstream, "commit", "-q", "-am", "v2")
    (clone / "建庫腳本.py").write_text("local edit\n", encoding="utf-8")
    _run_git(clone, "fetch", "-q")

    monkeypatch.setattr(tools, "get_workspace_root", lambda: clone)
    app = tools.get_app_version()

    assert app.behind == 1
    assert app.modified_files == ("建庫腳本.py",)
    assert app.is_outdated
    assert "建庫腳本.py" in tools.format_outdated_warning(app)


def test_app_version_outside_git_repo_is_unknown(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(tools, "get_workspace_root", lambda: tmp_path)
    monkeypatch.setenv("GIT_CEILING_DIRECTORIES", str(tmp_path.parent))
    app = tools.get_app_version()
    assert app.commit is None
    assert app.behind is None


def test_parse_porcelain_handles_rename_and_non_ascii() -> None:
    """改名項目後面跟著的原始路徑不可被當成另一個修改過的檔案"""
    output = "R  new.py\0old.py\0 M 建庫腳本.py\0"
    assert tools._parse_porcelain_z(output) == ("new.py", "建庫腳本.py")


# ---------- 審查後補上的錯誤路徑 ----------


def test_broken_registry_raises_registry_error(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """tools.toml 壞掉時要丟出可顯示的 ToolRegistryError, 而不是讓程式在視窗出現前崩潰"""
    deps_dir = tmp_path / "dependencies"
    deps_dir.mkdir()
    monkeypatch.setattr(tools, "get_dependencies_dir", lambda: deps_dir)
    cases = {
        "語法錯誤": "[tools.vsearch\nsource = ",
        "缺欄位": '[tools.x]\nsource = "venv"\n',
        "未知 source": '[tools.x]\nsource = "nope"\nnames = []\nversion_args = []\nversion_regex = ""\n',
    }
    for label, text in cases.items():
        (deps_dir / "tools.toml").write_text(text, encoding="utf-8")
        tools.load_registry.cache_clear()
        with pytest.raises(tools.ToolRegistryError, match="工具清單"):
            tools.load_registry()
        assert label  # 讓失敗訊息看得出是哪個案例

    (deps_dir / "tools.toml").unlink()
    tools.load_registry.cache_clear()
    with pytest.raises(tools.ToolRegistryError):
        tools.load_registry()
    tools.load_registry.cache_clear()


def test_quoted_paths_are_accepted(
    deps: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """從檔案總管「複製為路徑」會帶引號: GUI 欄位與環境變數都要認得"""
    own = tmp_path / "own demo.exe"
    own.write_bytes(b"own")
    assert tools.resolve_tool("demo", f'  "{own}" ') == (own, tools.ToolOrigin.GUI)
    monkeypatch.setenv("TRIM2SORT_TEST_DEMO", f'"{own}"')
    assert tools.resolve_tool("demo") == (own, tools.ToolOrigin.ENV)


def test_empty_quoted_env_is_treated_as_unset_everywhere(
    deps: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """環境變數只有一對引號時, 查找與「是否略過下載」的判斷必須一致 (都視為沒設定)"""
    monkeypatch.setenv("TRIM2SORT_TEST_DEMO", '""')
    archive = tmp_path / "demo.tar.gz"
    _make_tar(archive, "pkg/bin/demo.exe", b"exe")
    monkeypatch.setattr(tools, "_download", _stub_download(archive))

    assert tools.ensure_tools() == []
    assert tools.resolve_tool("demo")[1] is tools.ToolOrigin.BUNDLED


def test_download_fails_fast_when_nothing_is_received(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """完全連不上時不要把重試次數用完 (離線啟動會因此多等很久)"""
    calls: list[int] = []

    def refused(request, timeout: float = 0):
        calls.append(1)
        raise tools.urllib.error.URLError("connection refused")

    monkeypatch.setattr(tools.urllib.request, "urlopen", refused)
    monkeypatch.setattr(tools, "DOWNLOAD_RETRY_WAIT_SECONDS", 0)
    with pytest.raises(tools.ToolDownloadError, match="已嘗試 2 次"):
        tools._download("https://example.invalid/x", tmp_path / "x", "0" * 64)
    assert len(calls) == tools.DOWNLOAD_MAX_STALLED


def test_ensure_tools_reports_install_os_errors(
    deps: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """安裝階段的 OSError (磁碟滿、沒權限) 與損壞的封存檔都要變成回報訊息, 不可往外丟"""
    broken = tmp_path / "not_a_tar.tar.gz"
    broken.write_bytes(b"this is not a tar archive")
    monkeypatch.setattr(tools, "_download", _stub_download(broken))
    errors = tools.ensure_tools()
    assert len(errors) == 1 and "demo" in errors[0]

    def no_space(url: str, target: Path, expected_sha256: str) -> None:
        raise OSError(28, "No space left on device")

    monkeypatch.setattr(tools, "_download", no_space)
    errors = tools.ensure_tools()
    assert len(errors) == 1 and "No space left" in errors[0]


def test_stale_partial_download_of_other_version_is_not_resumed(
    deps: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """.download/ 裡同檔名但屬於另一個版本的殘留檔, 不可被當成這一版的續傳起點"""
    stale = deps / ".download" / "demo.tar.gz"
    stale.parent.mkdir()
    stale.write_bytes(b"leftover of an older version")
    seen: list[Path] = []
    archive = tmp_path / "demo.tar.gz"
    _make_tar(archive, "pkg/bin/demo.exe", b"exe")

    def download(url: str, target: Path, expected_sha256: str) -> None:
        seen.append(target)
        assert not target.exists()
        target.write_bytes(archive.read_bytes())

    monkeypatch.setattr(tools, "_download", download)
    tools.ensure_package(tools.load_registry().packages["demo"])
    assert seen and seen[0].name != "demo.tar.gz"


def test_ensure_package_extracts_from_zip(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    import zipfile

    deps_dir = tmp_path / "dependencies"
    deps_dir.mkdir()
    archive = tmp_path / "demo.zip"
    with zipfile.ZipFile(archive, "w") as zf:
        zf.writestr("pkg/bin/demo.exe", b"exe")
        zf.writestr("pkg/bin/unused.dll", b"dll")
    package = tools.Package(
        name="demo",
        version="1.0",
        url="https://example.invalid/demo.zip",
        sha256="0" * 64,
        format="zip",
        files=(tools.PackageFile("pkg/bin/demo.exe", "bin/demo.exe", _sha(b"exe")),),
    )
    monkeypatch.setattr(tools, "get_dependencies_dir", lambda: deps_dir)
    monkeypatch.setattr(tools, "_download", _stub_download(archive))

    assert tools.ensure_package(package) is True
    assert (deps_dir / "bin" / "demo.exe").read_bytes() == b"exe"
    # 只安裝清單列出的檔案
    assert not (deps_dir / "bin" / "unused.dll").exists()


def test_ensure_tools_reports_corrupt_zip(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    """損壞的 zip 要變成回報訊息, 不可往外丟 (BadZipFile 不是 OSError)"""
    deps_dir = tmp_path / "dependencies"
    deps_dir.mkdir()
    broken = tmp_path / "broken.zip"
    broken.write_bytes(b"not a zip")
    package = tools.Package(
        name="demo",
        version="1.0",
        url="https://example.invalid/demo.zip",
        sha256="0" * 64,
        format="zip",
        files=(tools.PackageFile("demo.exe", "bin/demo.exe", "0" * 64),),
    )
    registry = tools.Registry(tools={}, packages={"demo": package})
    monkeypatch.setattr(tools, "get_dependencies_dir", lambda: deps_dir)
    monkeypatch.setattr(tools, "load_registry", lambda: registry)
    monkeypatch.setattr(tools, "_download", _stub_download(broken))

    errors = tools.ensure_tools()
    assert len(errors) == 1 and "BadZipFile" in errors[0]


# ---------- 版本號 ----------


def test_version_label_carries_everything_needed_to_identify_a_build() -> None:
    clean = tools.AppVersion("6ec4520", "main", 0, (), version="4.0.0")
    assert clean.label == "v4.0.0 (6ec4520)"
    messy = tools.AppVersion("6ec4520", "main", 2, ("src/ngs.py",), version="4.0.0")
    assert messy.label == "v4.0.0（6ec4520、本機有修改、落後 2 個更新）"
    # 查不到不可以顯示成空白或 0: 要看得出是查不到
    unknown = tools.AppVersion(None, None, None, ())
    assert unknown.label == "版本號查不到（commit 查不到）"


def test_project_version_comes_from_pyproject(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    (tmp_path / "pyproject.toml").write_text('[project]\nname = "x"\nversion = "9.8.7"\n')
    monkeypatch.setattr(tools, "get_app_root", lambda: tmp_path)
    assert tools.read_project_version() == "9.8.7"
    (tmp_path / "pyproject.toml").unlink()
    assert tools.read_project_version() is None


def test_versions_file_starts_with_the_version_label(
    deps: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    app = tools.AppVersion("abc1234", "main", 0, (), version="4.0.0")
    monkeypatch.setattr(tools, "get_app_version", lambda: app)
    text = tools.write_versions_file(tmp_path / "versions.txt", []).read_text(encoding="utf-8")
    assert "版本：v4.0.0 (abc1234)" in text


# ---------- 診斷資訊與版本標示 ----------


def _fake_version(monkeypatch: pytest.MonkeyPatch) -> tools.AppVersion:
    app = tools.AppVersion(
        commit="abc1234", branch="main", behind=0, modified_files=(), version="9.9.9"
    )
    monkeypatch.setattr(tools, "get_app_version", lambda: app)
    monkeypatch.setattr(tools, "get_version_label", lambda: app.label)
    return app


def _statuses() -> list[tools.ToolStatus]:
    return [
        tools.ToolStatus(
            name="cutadapt",
            path=Path("C:/tools/cutadapt.exe"),
            origin=tools.ToolOrigin.VENV,
            version="5.1",
            problem=None,
        ),
        tools.ToolStatus(
            name="blastn", path=None, origin=None, version=None, problem="找不到 blastn\n第二行"
        ),
    ]


def test_diagnostics_contains_version_environment_tools_and_log(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    app = _fake_version(monkeypatch)

    text = tools.format_diagnostics(_statuses())

    assert f"版本：{app.label}" in text
    assert "Python:" in text and "作業系統：" in text
    assert "cutadapt：5.1" in text
    assert "C:\\tools\\cutadapt.exe" in text or "C:/tools/cutadapt.exe" in text
    assert "blastn：未取得版本" in text
    assert "問題：找不到 blastn" in text and "第二行" not in text
    assert f"log 檔：{get_log_file()}" in text


def test_versions_file_and_diagnostics_share_the_same_lines(
    monkeypatch: pytest.MonkeyPatch, tmp_path: Path
) -> None:
    """兩處的程式與工具區段由同一組函式產生, 不可各寫一份而漸漸不一致"""
    _fake_version(monkeypatch)
    statuses = _statuses()
    versions = tools.write_versions_file(tmp_path / "versions.txt", statuses).read_text(
        encoding="utf-8"
    )

    diagnostics = tools.format_diagnostics(statuses)

    shared = [*tools._program_lines(tools.get_app_version()), *tools._tool_lines(statuses)]
    assert all(line in versions for line in shared)
    assert all(line in diagnostics for line in shared)


def test_append_version_puts_the_version_label_last(monkeypatch: pytest.MonkeyPatch) -> None:
    app = _fake_version(monkeypatch)

    result = tools.append_version("出錯了")

    assert result.startswith("出錯了")
    assert result.splitlines()[-1] == f"版本：{app.label}"


def test_window_title_has_version_number_without_commit() -> None:
    title = tools.get_window_title("Trim2Sort")

    assert re.fullmatch(r"Trim2Sort v\d+\.\d+\.\d+\S*", title), title
