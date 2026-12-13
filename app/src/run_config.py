"""run.json: 一次分析的全部設定, 可載入回介面重跑

The settings of one analysis run, written next to versions.txt and loadable back into the page.

責任: 定義「一次執行用了什麼設定」(RunSettings, 唯一的資料來源) 以及它的檔案格式。
versions.txt 的參數與 run.json 都由同一個 RunSettings 產生 (ngs.versions_parameters 與這裡的
write_run_file), 不各自再組一遍。載入的套用邏輯 (欄位、Primer 組合、工具) 在各頁面, 這裡只負責讀檔與驗證。

格式版本 (FORMAT_VERSION): 欄位只增不改時維持原版本號 (舊程式讀新檔會忽略不認得的欄位);
改了既有欄位的意義或刪欄位時加一。檔案版本比程式認得的新就整份不載入 (不可載入一半)。
"""

from collections.abc import Mapping
from dataclasses import dataclass, field
from datetime import datetime
import json
import os
from pathlib import Path

from src.primers import FORWARD_LABEL, REVERSE_LABEL, PrimerSet, normalize_sequence
from src.utils.i18n import join_items, tr
from src.utils.logger_utils import get_logger
from src.utils.path_utils import atomic_target
from src.utils.tools import get_app_version

logger = get_logger(__name__)

RUN_FILE = "run.json"
FORMAT_VERSION = 1
ANALYSIS_NGS = "ngs"


class RunFileError(Exception):
    """run.json 不能載入 (讀不到、不是 JSON、版本不認得、缺欄位); 訊息可直接顯示給使用者"""


@dataclass(frozen=True)
class RecordedSample:
    """記下的一個樣本: 名稱與 R1 / R2 檔名 (只用來日後核對是不是同一批, 不含內容)"""

    name: str
    r1: str
    r2: str


@dataclass(frozen=True)
class RunSettings:
    """一次 NGS 分析用的全部設定 (versions.txt 與 run.json 的唯一來源)

    tools 只放使用者手動指定的工具路徑 (自動偵測到的不算); ref_path 為 None 代表沒有對照表。
    """

    database_dir: str
    database_selector: str  # 下拉選單顯示的名稱, 例如 "(Combined) Mix_Osteichthyes_12S"
    samples_dir: str
    outputs_dir: str
    primer_set: PrimerSet
    quality_threshold: int
    length_threshold: int
    tools: Mapping[str, str] = field(default_factory=dict)
    ref_path: str | None = None
    samples: tuple[RecordedSample, ...] = ()
    sample_info_path: str | None = None  # 樣本資訊表 (src/sample_info.py); None = 沒有使用


@dataclass(frozen=True)
class RunFile:
    """讀進來的 run.json: 設定加上寫入時的資訊 (載入後的訊息要寫明是哪一次)"""

    settings: RunSettings
    written_at: datetime
    app_version: str | None


def absolute(path: str | Path) -> str:
    """絕對路徑 (不解析 symlink, 照使用者選的樣子記)"""
    return os.path.abspath(path)


def run_file_path(outputs_dir: Path | str) -> Path:
    return Path(outputs_dir) / RUN_FILE


def to_json(settings: RunSettings, written_at: datetime | None = None) -> dict[str, object]:
    """RunSettings → 檔案內容 (鍵用英文; 寫入時間含時區)"""
    app = get_app_version()
    primer = settings.primer_set
    return {
        "format_version": FORMAT_VERSION,
        "app_version": app.version,
        "app_commit": app.commit,
        "written_at": (written_at or datetime.now().astimezone()).isoformat(timespec="seconds"),
        "analysis": ANALYSIS_NGS,
        "inputs": {
            "database_dir": settings.database_dir,
            "database": settings.database_selector,
            "samples_dir": settings.samples_dir,
            "outputs_dir": settings.outputs_dir,
        },
        "parameters": {
            "primer_set": {
                "name": primer.name or None,  # None = 未儲存的自訂組合
                "forward": primer.forward,
                "reverse": primer.reverse,
                "builtin": primer.builtin,
            },
            "quality_threshold": settings.quality_threshold,
            "length_threshold": settings.length_threshold,
            "tools": dict(settings.tools),
            "reference_table": settings.ref_path,
            "sample_info": settings.sample_info_path,
        },
        "samples": [{"name": s.name, "r1": s.r1, "r2": s.r2} for s in settings.samples],
    }


def write_run_file(settings: RunSettings) -> Path:
    """寫到 <輸出資料夾>/run.json (UTF-8、縮排)

    Raises:
        OSError: 寫不進去 / Cannot write.
    """
    path = run_file_path(settings.outputs_dir)
    text = json.dumps(to_json(settings), ensure_ascii=False, indent=2) + "\n"
    with atomic_target(path) as temp:  # 寫到一半失敗時不留壞檔, 上一次的 run.json 也不動
        temp.write_text(text, encoding="utf-8")
    logger.info(tr("已寫入設定紀錄：{path}", path=path))
    return path


# --- 讀檔與驗證 ---


def _need(data: Mapping[str, object], key: str, kind: type, where: str) -> object:
    """取必要欄位並檢查型別; 缺或型別錯就丟 RunFileError 並指出是哪一欄 (bool 不算整數)"""
    if key not in data:
        raise RunFileError(tr("缺少欄位：{field}", field=f"{where}{key}"))
    value = data[key]
    if not isinstance(value, kind) or (kind is int and isinstance(value, bool)):
        raise RunFileError(tr("欄位的內容不對：{field}", field=f"{where}{key}"))
    return value


def _section(data: Mapping[str, object], key: str) -> Mapping[str, object]:
    section = _need(data, key, dict, "")
    assert isinstance(section, dict)
    return section


def _text(data: Mapping[str, object], key: str, where: str) -> str:
    value = _need(data, key, str, where)
    assert isinstance(value, str)
    return value


def _count(data: Mapping[str, object], key: str, where: str) -> int:
    value = _need(data, key, int, where)
    assert isinstance(value, int)
    return value


def read_run_file(path: Path) -> RunFile:
    """讀並驗證 run.json; 任何一處有問題就整份不載入 (RunFileError), 不回傳一半的設定

    Raises:
        RunFileError: 讀不到、不是 JSON、不是 NGS 的檔案、版本比程式新、缺欄位或內容不對。
    """
    try:
        text = path.read_text(encoding="utf-8")
    except (OSError, UnicodeDecodeError) as e:
        raise RunFileError(tr("讀不到檔案：{error}", error=e)) from e
    try:
        data = json.loads(text)
    except ValueError as e:
        raise RunFileError(tr("不是有效的 JSON：{error}", error=e)) from e
    if not isinstance(data, dict):
        raise RunFileError(tr("內容不是 JSON 物件"))
    version = _count(data, "format_version", "")
    if version > FORMAT_VERSION:
        raise RunFileError(
            tr(
                "檔案格式版本 {version} 比這個程式認得的 {expected} 新，請更新程式",
                version=version,
                expected=FORMAT_VERSION,
            )
        )
    if version < 1:
        raise RunFileError(tr("檔案格式版本不對：{version}", version=version))
    analysis = _text(data, "analysis", "")
    if analysis != ANALYSIS_NGS:
        raise RunFileError(tr("不是 NGS 分析的設定（分析類型：{kind}）", kind=analysis))
    try:
        written_at = datetime.fromisoformat(_text(data, "written_at", ""))
    except ValueError as e:
        raise RunFileError(tr("欄位的內容不對：{field}", field="written_at")) from e

    inputs = _section(data, "inputs")
    parameters = _section(data, "parameters")
    primer = _need(parameters, "primer_set", dict, "parameters.")
    assert isinstance(primer, dict)
    name = primer.get("name")
    if name is not None and not isinstance(name, str):
        raise RunFileError(tr("欄位的內容不對：{field}", field="parameters.primer_set.name"))
    try:
        forward = normalize_sequence(
            FORWARD_LABEL, _text(primer, "forward", "parameters.primer_set.")
        )
        reverse = normalize_sequence(
            REVERSE_LABEL, _text(primer, "reverse", "parameters.primer_set.")
        )
    except ValueError as e:
        raise RunFileError(tr("Primer 序列不能用：{reason}", reason=e)) from e
    builtin = primer.get("builtin", False)
    if not isinstance(builtin, bool):
        raise RunFileError(tr("欄位的內容不對：{field}", field="parameters.primer_set.builtin"))
    # 門檻的允許範圍只有一個決定點 (設定對話框也用它); ngs 匯入本模組, 所以在這裡才匯入
    from src.ngs import parse_threshold

    thresholds: dict[str, int] = {}
    for key in ("quality_threshold", "length_threshold"):
        try:
            thresholds[key] = parse_threshold(key, str(_count(parameters, key, "parameters.")))
        except ValueError as e:
            raise RunFileError(tr("欄位的內容不對：{field}", field=f"parameters.{key}")) from e
    tools = _need(parameters, "tools", dict, "parameters.")
    assert isinstance(tools, dict)
    if not all(isinstance(k, str) and isinstance(v, str) for k, v in tools.items()):
        raise RunFileError(tr("欄位的內容不對：{field}", field="parameters.tools"))
    ref = parameters.get("reference_table")
    if ref is not None and not isinstance(ref, str):
        raise RunFileError(tr("欄位的內容不對：{field}", field="parameters.reference_table"))
    # 後來才加的欄位 (只增不改, 格式版本不變): 舊檔沒有它, 視為沒有使用
    info = parameters.get("sample_info")
    if info is not None and (not isinstance(info, str) or not info.strip()):
        raise RunFileError(tr("欄位的內容不對：{field}", field="parameters.sample_info"))
    raw_samples = _need(data, "samples", list, "")
    assert isinstance(raw_samples, list)
    samples: list[RecordedSample] = []
    for index, item in enumerate(raw_samples):
        where = f"samples[{index}]."
        if not isinstance(item, dict):
            raise RunFileError(tr("欄位的內容不對：{field}", field=f"samples[{index}]"))
        samples.append(
            RecordedSample(
                _text(item, "name", where), _text(item, "r1", where), _text(item, "r2", where)
            )
        )

    app_version = data.get("app_version")
    settings = RunSettings(
        database_dir=_text(inputs, "database_dir", "inputs."),
        database_selector=_text(inputs, "database", "inputs."),
        samples_dir=_text(inputs, "samples_dir", "inputs."),
        outputs_dir=_text(inputs, "outputs_dir", "inputs."),
        primer_set=PrimerSet(name or "", forward, reverse, builtin=builtin is True),
        quality_threshold=thresholds["quality_threshold"],
        length_threshold=thresholds["length_threshold"],
        tools=dict(tools),
        ref_path=ref,
        samples=tuple(samples),
        sample_info_path=info,
    )
    return RunFile(settings, written_at, app_version if isinstance(app_version, str) else None)


def compare_samples(
    recorded: tuple[RecordedSample, ...], current: tuple[RecordedSample, ...]
) -> str:
    """記下的樣本清單與目前樣本資料夾的差異; 完全相同回傳空字串

    比的是名稱與 R1 / R2 檔名 (不比內容): 同名不同內容看不出來, 回報裡不可寫成「確認是同一批」。
    """
    old, new = {s.name: s for s in recorded}, {s.name: s for s in current}
    missing = [name for name in old if name not in new]
    extra = [name for name in new if name not in old]
    renamed = [name for name in old if name in new and old[name] != new[name]]
    parts: list[str] = []
    if missing:
        parts.append(tr("少了 {count} 個（{names}）", count=len(missing), names=_names(missing)))
    if extra:
        parts.append(tr("多了 {count} 個（{names}）", count=len(extra), names=_names(extra)))
    if renamed:
        parts.append(
            tr("檔名不同 {count} 個（{names}）", count=len(renamed), names=_names(renamed))
        )
    return join_items(parts)


def _names(names: list[str], limit: int = 3) -> str:
    return join_items(names[:limit]) + ("…" if len(names) > limit else "")
