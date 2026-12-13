"""樣本資訊表: 使用者自備的一張表 (.xlsx 或 .csv), 每個樣本一列, 欄位原樣跟著樣本帶進彙整表與報告

Optional per-sample metadata table supplied by the user.

責任: 讀檔、檢查、對樣本名、產生範本。這裡是「樣本資訊表的欄位與規則」的唯一決定點;
介面 (NGS 頁) 與 prepare_ngs_run 都呼叫 load_sample_info(), 同一份檢查; 彙整表與報告只讀
Summary 帶著的 SampleInfo, 不再讀檔。

程式不依任何欄位的值做任何事 (不扣除陰性對照、不畫地圖、不做統計): 欄位只是跟著樣本走。

錯誤與提醒的分界:
- 錯誤 (SampleInfo.errors): 表本身不能用 (讀不到、沒有 sample 欄、樣本名重複、格式或範圍不對、欄名衝突),
  擋開始, 直到修好或移除這張表。
- 提醒 (SampleInfo.warnings): 表可以用, 但跟樣本資料夾對不上; 不擋, 逐一列出。
缺值一律是空白 (None), 不是 0、不是「—」。
"""

from collections.abc import Mapping, Sequence
import csv
from dataclasses import dataclass
from datetime import date, datetime
from enum import StrEnum
import io
import math
from pathlib import Path
import re

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter

from src.utils.i18n import N_, join_items, tr
from src.utils.logger_utils import get_logger

logger = get_logger(__name__)

SAMPLE_COLUMN = "sample"
TEMPLATE_FILENAME = "sample_info.xlsx"
SUFFIXES = (".xlsx", ".csv")
DATE_FORMAT = "%Y-%m-%d"
# 文字的日期: 年在最前面 (不會有月日順序的歧義), 分隔可以是 - 或 / (Excel 存成 CSV 時常是 2024/5/3)
_DATE_TEXT = re.compile(r"(\d{4})[-/](\d{1,2})[-/](\d{1,2})")
# 一列的值: 文字、數字或空白 (None)
Cell = str | int | float | None


class Kind(StrEnum):
    TEXT = "text"
    DATE = "date"
    NUMBER = "number"


@dataclass(frozen=True)
class ColumnSpec:
    """認得的選填欄: 名稱 (輸出檔的欄名, 不翻譯)、型別、規則 (N_) 與說明 (N_)

    low / high 只用在數字欄: low_open 為真代表「大於 low」 (不含 low)。
    """

    name: str
    kind: Kind
    rule: str
    note: str
    low: float | None = None
    high: float | None = None
    low_open: bool = False


# 認得的欄位 (唯一決定點): 順序 = 輸出欄序; 範本與「說明」工作表也由這裡產生
COLUMNS = (
    ColumnSpec("station", Kind.TEXT, N_("文字"), N_("採樣點的名稱或代號。")),
    ColumnSpec(
        "date",
        Kind.DATE,
        N_("日期：寫成 YYYY-MM-DD 或 YYYY/M/D，或用 Excel 的日期格"),
        N_("採樣日期；輸出一律寫成 YYYY-MM-DD。"),
    ),
    ColumnSpec(
        "latitude",
        Kind.NUMBER,
        N_("介於 -90 到 90 的數字"),
        N_("緯度，十進位度（例如 25.0478）。"),
        low=-90,
        high=90,
    ),
    ColumnSpec(
        "longitude",
        Kind.NUMBER,
        N_("介於 -180 到 180 的數字"),
        N_("經度，十進位度（例如 121.5319）。"),
        low=-180,
        high=180,
    ),
    ColumnSpec(
        "volume_ml",
        Kind.NUMBER,
        N_("大於 0 的數字"),
        N_("過濾或採集的水量，單位 mL。"),
        low=0,
        low_open=True,
    ),
    ColumnSpec("replicate", Kind.TEXT, N_("文字"), N_("重複編號（例如 R1、R2）。")),
    ColumnSpec(
        "sample_type",
        Kind.TEXT,
        N_("文字，不限定值"),
        N_("樣本類型；程式不依它做任何事。"),
    ),
    ColumnSpec("notes", Kind.TEXT, N_("文字"), N_("備註。")),
)
SPEC_BY_NAME = {spec.name: spec for spec in COLUMNS}


class SampleInfoReadError(Exception):
    """表讀不進來 (檔案打不開、格式不支援、CSV 編碼不對); 訊息可直接顯示給使用者"""


@dataclass(frozen=True)
class SampleInfo:
    """檢查過的樣本資訊表 (Summary 帶著這一份, 彙整表與報告都從這裡取值)

    columns: 輸出欄序 (不含 sample): 認得的欄依 COLUMNS 的順序在前, 其他欄依表裡的順序在後。
    values: 樣本名 → 各欄的值 (與 columns 對齊; 空白是 None); 只含表裡有的列, 含樣本資料夾沒有的樣本。
    row_numbers: 樣本名 → 表裡的列號 (第一列欄名是 1)。
    sample_names: 檢查時的樣本資料夾樣本 (流程順序); errors 有內容時 columns 與 values 可能是空的。
    """

    path: str
    sample_names: tuple[str, ...]
    columns: tuple[str, ...] = ()
    values: Mapping[str, tuple[Cell, ...]] | None = None
    row_numbers: Mapping[str, int] | None = None
    errors: tuple[str, ...] = ()

    @property
    def _values(self) -> Mapping[str, tuple[Cell, ...]]:
        return self.values or {}

    @property
    def filename(self) -> str:
        return Path(self.path).name

    @property
    def matched(self) -> tuple[str, ...]:
        """表裡有資料的樣本 (流程順序)"""
        return tuple(name for name in self.sample_names if name in self._values)

    @property
    def unmatched_rows(self) -> tuple[tuple[str, int], ...]:
        """表裡有、樣本資料夾沒有的列: (樣本名, 列號)"""
        known = set(self.sample_names)
        rows = self.row_numbers or {}
        return tuple((name, rows[name]) for name in self._values if name not in known)

    @property
    def missing(self) -> tuple[str, ...]:
        """樣本資料夾有、表裡沒有的樣本 (流程順序)"""
        return tuple(name for name in self.sample_names if name not in self._values)

    @property
    def warnings(self) -> tuple[str, ...]:
        """提醒 (不擋開始): 逐一列出兩種對不上的樣本; 錯誤存在時不列 (表還不能用)"""
        if self.errors:
            return ()
        found = [
            tr(
                "表裡第 {row} 列的 {name} 不在樣本資料夾裡，這一列不會出現在輸出",
                row=row,
                name=name,
            )
            for name, row in self.unmatched_rows
        ]
        found += [
            tr("樣本資料夾裡的 {name} 在表裡沒有，它的樣本資訊是空白", name=name)
            for name in self.missing
        ]
        return tuple(found)

    def row_for(self, name: str) -> tuple[Cell, ...]:
        """某個樣本的值 (與 columns 對齊); 表裡沒有這個樣本時全是空白"""
        return self._values.get(name, (None,) * len(self.columns))

    def status_text(self) -> str:
        """一句話的狀態 (介面與彙整表的說明共用)"""
        if self.errors:
            return tr("有 {count} 個問題，不能開始", count=len(self.errors))
        text = tr("{count} 個樣本對上", count=len(self.matched))
        if self.warnings:
            text = tr("{text}，{extra} 個提醒", text=text, extra=len(self.warnings))
        return text


# ---------- 讀檔 ----------


def read_rows(path: Path) -> list[tuple[object, ...]]:
    """讀成「列」的清單 (第一個元素是第一列); 檔案格式依副檔名: .xlsx 讀第一張工作表, .csv 讀 UTF-8

    Raises:
        SampleInfoReadError: 讀不到、格式不支援、CSV 不是 UTF-8。
    """
    suffix = path.suffix.lower()
    if suffix == ".csv":
        return _read_csv(path)
    if suffix == ".xlsx":
        return _read_xlsx(path)
    raise SampleInfoReadError(tr("只支援 .xlsx 或 .csv：{name}", name=path.name))


def _read_csv(path: Path) -> list[tuple[object, ...]]:
    try:
        raw = path.read_bytes()
    except OSError as e:
        raise SampleInfoReadError(tr("讀不到檔案：{error}", error=e)) from e
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError as e:
        raise SampleInfoReadError(
            tr(
                "CSV 不是 UTF-8 編碼，讀不了（第 {pos} 個位元組）。"
                "請在 Excel 另存為「CSV UTF-8（逗號分隔）」，或改用 .xlsx",
                pos=e.start + 1,
            )
        ) from e
    return [tuple(record) for record in csv.reader(io.StringIO(text, newline=""))]


def _read_xlsx(path: Path) -> list[tuple[object, ...]]:
    try:
        workbook = load_workbook(path, data_only=True)
    except PermissionError as e:
        raise SampleInfoReadError(
            tr("沒有權限讀這個檔案（可能在 Excel 開著）：{error}", error=e)
        ) from e
    except Exception as e:  # 壞檔、不是 xlsx、檔案不存在: openpyxl 丟的例外種類很多
        raise SampleInfoReadError(tr("讀不到檔案：{error}", error=e)) from e
    try:
        return [tuple(row) for row in workbook.worksheets[0].iter_rows(min_row=1, values_only=True)]
    finally:
        workbook.close()


# ---------- 檢查 ----------


def _text(value: object) -> str:
    """格子的文字 (去頭尾空白); 空白是 ''。整數值的小數 (5.0) 寫成 5"""
    if value is None:
        return ""
    if isinstance(value, datetime):
        return _date_text(value)
    if isinstance(value, date):
        return value.strftime(DATE_FORMAT)
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def _date_text(value: datetime) -> str:
    """Excel 的日期時間格; 有時間的部分原樣保留 (不無聲丟掉)"""
    if value.time() == datetime.min.time():
        return value.strftime(DATE_FORMAT)
    return value.isoformat(sep=" ")


def _has_control(value: object) -> bool:
    """文字裡有 xlsx 不允許的控制字元 (openpyxl 的同一條規則)"""
    return isinstance(value, str) and ILLEGAL_CHARACTERS_RE.search(value) is not None


def _is_blank(value: object) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def _number(value: object) -> float | None:
    """格子的數字; 不是數字 (文字、布林、NaN、無限大) 回傳 None"""
    if isinstance(value, bool):
        return None
    if isinstance(value, int | float):
        number = float(value)
    elif isinstance(value, str):
        try:
            number = float(value.strip())
        except ValueError:
            return None
    else:
        return None
    return number if math.isfinite(number) else None


def _plain(number: float) -> int | float:
    """整數值寫成整數 (500 不是 500.0)"""
    return int(number) if number.is_integer() else number


def _problem(row: int, column: str, value: object, rule: str) -> str:
    return tr(
        "第 {row} 列的 {column}：填了「{value}」，需要{rule}",
        row=row,
        column=column,
        value=_text(value),
        rule=tr(rule),
    )


def _convert(spec: ColumnSpec, value: object, row: int) -> tuple[Cell, str | None]:
    """認得的欄的值 → (整理後的值, 問題); 空白是 (None, None)"""
    if _is_blank(value):
        return None, None
    if spec.kind is Kind.TEXT:
        return _text(value), None
    if spec.kind is Kind.DATE:
        if isinstance(value, datetime):
            # 有時間的部分不能無聲丟掉: 當成格式不對
            if value.time() == datetime.min.time():
                return value.strftime(DATE_FORMAT), None
        elif isinstance(value, date):
            return value.strftime(DATE_FORMAT), None
        elif isinstance(value, str) and (found := _DATE_TEXT.fullmatch(value.strip())):
            try:
                parsed = date(*(int(part) for part in found.groups()))
            except ValueError:  # 2024-13-40 這種不存在的日期
                pass
            else:
                return parsed.strftime(DATE_FORMAT), None
        return None, _problem(row, spec.name, value, spec.rule)
    number = _number(value)
    if number is None:
        return None, _problem(row, spec.name, value, spec.rule)
    too_low = spec.low is not None and (number <= spec.low if spec.low_open else number < spec.low)
    if too_low or (spec.high is not None and number > spec.high):
        return None, _problem(row, spec.name, value, spec.rule)
    return _plain(number), None


def _other(value: object) -> Cell:
    """其他欄: 原樣帶過 (數字仍是數字, 日期寫成 YYYY-MM-DD, 其餘是文字)"""
    if _is_blank(value):
        return None
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, int | float):
        number = float(value)
        return _plain(number) if math.isfinite(number) else str(value)
    return _text(value)


def reserved_columns() -> frozenset[str]:
    """不可當自訂欄名的名稱 (小寫): 長表既有的欄 (含有對照表時加的欄); 不含 sample (那是樣本名欄)"""
    # 延後 import: summary 模組要用本模組的資料結構
    from src.summary import LONG_COLUMNS, REFERENCE_COLUMNS

    return frozenset(name.lower() for name in (*LONG_COLUMNS, *REFERENCE_COLUMNS)) - {SAMPLE_COLUMN}


def check_sample_info(
    rows: Sequence[Sequence[object]], sample_names: Sequence[str], path: str = ""
) -> SampleInfo:
    """檢查整張表並對樣本名 (純函式, 不讀檔): rows 的第一列是欄名

    錯誤與提醒的分界見模組說明; 回傳的 SampleInfo.errors 有內容時表不能用。
    列號是表裡的列號 (欄名那列是 1)。整列空白的列略過。
    """
    names = tuple(sample_names)
    if not rows or all(_is_blank(cell) for cell in rows[0]):
        return SampleInfo(path, names, errors=(tr("表是空的，或第一列沒有欄名；第一列要放欄名"),))
    errors: list[str] = []
    header = list(rows[0])
    width = max(len(row) for row in rows)
    header += [None] * (width - len(header))

    # 欄名: 去頭尾空白、不分大小寫比對
    first_seen: dict[str, int] = {}
    # 欄位索引 → (輸出名稱)
    named: dict[int, str] = {}
    reserved = reserved_columns()
    for index, cell in enumerate(header):
        title = _text(cell)
        if _has_control(title):
            errors.append(
                tr("第 {column} 欄的欄名含有不能寫進 Excel 的控制字元，請刪掉", column=index + 1)
            )
            continue
        if not title:
            if any(not _is_blank(row[index]) for row in rows[1:] if index < len(row)):
                errors.append(tr("第 {column} 欄有資料但沒有欄名", column=index + 1))
            continue
        key = title.lower()
        if key in first_seen:
            errors.append(
                tr(
                    "欄名重複：{name}（第 {first} 欄與第 {second} 欄；欄名不分大小寫）",
                    name=title,
                    first=first_seen[key] + 1,
                    second=index + 1,
                )
            )
            continue
        first_seen[key] = index
        if key == SAMPLE_COLUMN or key in SPEC_BY_NAME:
            named[index] = key
        elif key in reserved:
            errors.append(
                tr(
                    "欄名 {name} 與彙整長表的欄位相同（第 {column} 欄），請改名",
                    name=title,
                    column=index + 1,
                )
            )
        else:
            named[index] = title

    sample_index = first_seen.get(SAMPLE_COLUMN)
    if sample_index is None:
        shown = join_items(_text(cell) for cell in header if _text(cell))
        errors.append(
            tr(
                "沒有 sample 欄（樣本名）。第一列的欄名是：{columns}",
                columns=shown,
            )
        )
        return SampleInfo(path, names, errors=tuple(errors))

    recognized = [name for name in SPEC_BY_NAME if name in first_seen and first_seen[name] in named]
    others = [
        (index, title)
        for index, title in named.items()
        if title != SAMPLE_COLUMN and title not in SPEC_BY_NAME
    ]
    others.sort()
    columns = (*recognized, *(title for _index, title in others))
    source = [first_seen[name] for name in recognized] + [index for index, _title in others]

    values: dict[str, tuple[Cell, ...]] = {}
    row_numbers: dict[str, int] = {}
    duplicates: dict[str, list[int]] = {}
    for number, row in enumerate(rows[1:], start=2):
        cells = list(row) + [None] * (width - len(row))
        if all(_is_blank(cell) for cell in cells):
            continue
        name = _text(cells[sample_index])
        if not name:
            errors.append(tr("第 {row} 列的 sample 是空白，但其他欄有資料", row=number))
            continue
        converted: list[Cell] = []
        # 控制字元寫不進 xlsx (openpyxl 會丟例外, 整份彙整表與報告都產生不了): 在這裡就擋下並指出位置
        checked = [(SAMPLE_COLUMN, sample_index), *zip(columns, source, strict=True)]
        for column, index in checked:
            if _has_control(cells[index]):
                errors.append(
                    tr(
                        "第 {row} 列的 {column}：含有不能寫進 Excel 的控制字元，請刪掉",
                        row=number,
                        column=column,
                    )
                )
        for column, index in zip(columns, source, strict=True):
            spec = SPEC_BY_NAME.get(column)
            if spec is None:
                converted.append(_other(cells[index]))
                continue
            value, problem = _convert(spec, cells[index], number)
            if problem:
                errors.append(problem)
            converted.append(value)
        if name in values:
            duplicates.setdefault(name, [row_numbers[name]]).append(number)
            continue
        values[name] = tuple(converted)
        row_numbers[name] = number
    for name, numbers in duplicates.items():
        errors.append(
            tr(
                "樣本名重複：{name}（第 {rows} 列）",
                name=name,
                rows=join_items(str(n) for n in numbers),
            )
        )
    if errors:
        return SampleInfo(path, names, errors=tuple(errors))
    return SampleInfo(path, names, columns, values, row_numbers)


def load_sample_info(path: str | Path, sample_names: Sequence[str]) -> SampleInfo:
    """讀檔並檢查 (介面與 prepare_ngs_run 共用的入口); 讀不到也回傳 SampleInfo (errors 說明原因)"""
    file = Path(path)
    absolute = str(file.absolute())
    try:
        rows = read_rows(file)
    except SampleInfoReadError as e:
        logger.warning(tr("樣本資訊表讀不進來 {path}：{error}", path=absolute, error=e))
        return SampleInfo(absolute, tuple(sample_names), errors=(str(e),))
    return check_sample_info(rows, sample_names, absolute)


# ---------- 範本 ----------

_SHEET_TEMPLATE = "sample_info"
_SHEET_HELP = N_("說明")
_HELP_HEADER = (N_("欄名"), N_("必填"), N_("格式"), N_("說明"))
_REQUIRED = N_("必填")
_OPTIONAL = N_("選填")
_SAMPLE_RULE = N_("文字，與彙整表的樣本名完全相同")
_SAMPLE_NOTE = N_("樣本名；已依目前的樣本資料夾填好，不要改。")
_GENERAL_NOTES = (
    N_("第一列是欄名，不分大小寫；整列空白的列會略過。"),
    N_("其他欄名也可以加，內容原樣帶進彙整表與報告；欄名不可與彙整長表的欄位相同。"),
    N_("沒有填的格子是空白，程式不會當成 0。"),
    N_("表裡有、樣本資料夾裡沒有的樣本，以及樣本資料夾裡有、表裡沒有的樣本，都會列為提醒。"),
)


def write_template(path: Path, sample_names: Sequence[str]) -> Path:
    """寫範本: 第一張工作表是欄名加上每個樣本一列 (只填 sample, 其餘空白; 不放示範資料),
    第二張「說明」逐欄寫格式。檔案內的說明依目前介面語言

    Raises:
        OSError: 寫不進去 / Cannot write.
    """
    workbook = Workbook()
    sheet = workbook.active
    assert sheet is not None
    sheet.title = _SHEET_TEMPLATE
    sheet.append([SAMPLE_COLUMN, *(spec.name for spec in COLUMNS)])
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    for name in sample_names:
        sheet.append([name])
    date_column = 2 + [spec.name for spec in COLUMNS].index("date")
    for row in range(2, len(sample_names) + 2):
        sheet.cell(row=row, column=date_column).number_format = "yyyy-mm-dd"
    sheet.freeze_panes = "B2"
    for index in range(1, len(COLUMNS) + 2):
        sheet.column_dimensions[get_column_letter(index)].width = 16
    sheet.column_dimensions["A"].width = max([16, *(len(name) + 2 for name in sample_names)])

    notes = workbook.create_sheet(tr(_SHEET_HELP))
    notes.append([tr(title) for title in _HELP_HEADER])
    for cell in notes[1]:
        cell.font = Font(bold=True)
    notes.append([SAMPLE_COLUMN, tr(_REQUIRED), tr(_SAMPLE_RULE), tr(_SAMPLE_NOTE)])
    for spec in COLUMNS:
        notes.append([spec.name, tr(_OPTIONAL), tr(spec.rule), tr(spec.note)])
    notes.append([])
    for text in _GENERAL_NOTES:
        notes.append([tr(text)])
    for letter, width in zip("ABCD", (16, 8, 40, 60), strict=True):
        notes.column_dimensions[letter].width = width
    for row in notes.iter_rows(min_row=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical="top")
    workbook.save(path)
    logger.info(tr("已輸出樣本資訊表範本：{path}", path=path))
    return path
