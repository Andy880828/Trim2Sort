"""NGS 設定對話框: Primer 組合與門檻、工具路徑

NGS settings dialog: primer sets, thresholds and tool paths.

門檻與工具只在這次執行有效; Primer 組合可以命名存檔 (ref/custom_primers.json, 讀寫在 src/primers.py),
頁面記住上次選的組合名稱。對話框不直接改 NGSConfig, 確定後由頁面讀 values() 套用;
「儲存」「刪除」則當下就寫檔 (按「取消」也不會復原)。
驗證沿用 ngs.validate_config_values, 輸入時即時檢查, 錯誤顯示在對應欄位下方, 有錯時「確定」停用。
外觀: 深色、無框、分組面板; 高度不超過舊螢幕可用高度 (SIZE["dialog_max_h"])。
"""

from collections.abc import Mapping
from dataclasses import dataclass, field
from pathlib import Path

from PySide6.QtCore import QDir, QRect, QRectF, Qt
from PySide6.QtGui import QColor, QKeyEvent, QMouseEvent, QPainter, QPaintEvent, QPen, QShowEvent
from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QScrollArea,
    QVBoxLayout,
    QWidget,
)

from src.ngs import NGS_TOOLS, NGSConfig, validate_config_values
from src.primers import (
    BUILTIN_SETS,
    CustomPrimers,
    PrimerSet,
    check_name,
    find_builtin,
    load_custom_primers,
    name_key,
    normalize_sequence,
    save_custom_primers,
)
from src.ui import icons, paint, tokens
from src.ui.tokens import RADIUS, SIZE, SPACE
from src.ui.widgets import (
    Button,
    ButtonKind,
    GroupCard,
    IconButton,
    PathField,
    SectionHeader,
    set_prop,
    set_role,
)
from src.utils.i18n import N_, tr
from src.utils.logger_utils import get_logger

logger = get_logger(__name__)

# 序列欄下方的填法說明 (只在可以編輯時顯示)
FILL_HINT = N_(
    "正反向都照訂購或文獻上的 5'→3' 序列填，反向互補由程式處理；可含簡併鹼基（如 R、Y、N）。"
)
NEW_ITEM = N_("新增自訂…")  # 「Primer 組合」下拉的最後一項
# 檔案有問題時最多逐筆列出幾筆 (其餘寫「另有 n 筆」, 完整原因都在 log)
MAX_PROBLEM_LINES = 3
# 工具狀態
TOOL_AUTO = "auto"
TOOL_MANUAL = "manual"
TOOL_MISSING = "missing"
B = SIZE["border"]


@dataclass(frozen=True)
class SettingsValues:
    """對話框的值 (門檻已轉成整數); primer_set 的 name 為空表示未儲存的自訂組合; tool_overrides 只含手動指定的工具"""

    primer_set: PrimerSet
    quality_threshold: int
    length_threshold: int
    tool_overrides: Mapping[str, str] = field(default_factory=dict)


def default_values() -> SettingsValues:
    """預設設定 (NGSConfig 的預設值, 唯一決定點)"""
    config = NGSConfig()
    return SettingsValues(config.primer_set, config.quality_threshold, config.length_threshold)


def values_from_config(config: NGSConfig, tool_overrides: Mapping[str, str]) -> SettingsValues:
    return SettingsValues(
        config.primer_set,
        config.quality_threshold,
        config.length_threshold,
        dict(tool_overrides),
    )


def tool_state(text: str, auto_path: str) -> str:
    """工具路徑欄的狀態: 空白 → 用自動偵測 (沒有就是找不到); 與自動偵測相同 → 自動; 否則手動 (檔案不在則找不到)"""
    text, auto_path = QDir.toNativeSeparators(text), QDir.toNativeSeparators(auto_path)
    if not text:
        return TOOL_AUTO if auto_path else TOOL_MISSING
    if text == auto_path:
        return TOOL_AUTO
    return TOOL_MANUAL if Path(text).is_file() else TOOL_MISSING


class _Scrim(QWidget):
    """對話框開著時蓋在主視窗上的半透明遮罩 (SCRIM)"""

    def __init__(self, window: QWidget) -> None:
        super().__init__(window)
        self.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents, False)
        self.setGeometry(window.rect())

    def paintEvent(self, event: QPaintEvent) -> None:
        QPainter(self).fillRect(self.rect(), paint.color(tokens.SCRIM, tokens.SCRIM_ALPHA))


class _ErrorLine(QWidget):
    """欄位下方的錯誤: 紅色叉圖示加一行文字 (沒有錯誤時整列隱藏)"""

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        layout = QHBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(SPACE["sm"])
        self.icon_label = QLabel()
        self.icon_label.setPixmap(icons.pixmap("xcircle", tokens.ERROR))
        self.icon_label.setFixedSize(SIZE["icon"], SIZE["icon"])
        self.text_label = QLabel()
        set_role(self.text_label, "error")
        layout.addWidget(self.icon_label)
        layout.addWidget(self.text_label, 1)
        self.setFixedHeight(SIZE["dialog_error_h"])
        self.hide()

    def set_text(self, text: str, warning: bool = False) -> None:
        """warning: 不是錯誤、只是要注意 (例如「會取代既有的…」), 用警告色與警告圖示"""
        self.icon_label.setPixmap(
            icons.pixmap("warn", tokens.WARNING)
            if warning
            else icons.pixmap("xcircle", tokens.ERROR)
        )
        set_role(self.text_label, "warning" if warning else "error")
        self.text_label.setText(text)
        self.setVisible(bool(text))

    def text(self) -> str:
        return self.text_label.text()


class _FieldRow(QWidget):
    """面板裡的一列: 左側標題 (x 14)、控制項 (x 140 起)、可選的提示、欄位下方的錯誤"""

    def __init__(self, title: str, control: QWidget, hint: str = "") -> None:
        super().__init__()
        outer = QVBoxLayout(self)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)
        top = QWidget()
        top.setFixedHeight(SIZE["dialog_row_h"])
        row = QHBoxLayout(top)
        row.setContentsMargins(SIZE["dialog_label_x"], 0, SIZE["dialog_label_x"], 0)
        row.setSpacing(0)
        name = QLabel(title)
        name.setFixedWidth(SIZE["dialog_control_x"] - SIZE["dialog_label_x"] - B)
        row.addWidget(name)
        row.addWidget(control)
        if hint:
            note = QLabel(hint)
            set_role(note, "meta")
            note.setStyleSheet(f"color: {tokens.TEXT_FAINT};")
            row.addSpacing(SPACE["md"])
            row.addWidget(note, 1)
        outer.addWidget(top)
        self.error = _ErrorLine()
        holder = QWidget()
        holder_layout = QHBoxLayout(holder)
        holder_layout.setContentsMargins(SIZE["dialog_control_x"] - B, 0, SIZE["dialog_label_x"], 0)
        holder_layout.addWidget(self.error)
        self.error_holder = holder
        holder.setFixedHeight(SIZE["dialog_error_h"])
        holder.hide()
        outer.addWidget(holder)

        # 欄位下方的說明或訊息 (可換行): 與控制項左緣對齊; 高度依文字算好固定, 對話框量高度時才準
        self.note = QLabel()
        self.note.setWordWrap(True)
        note_holder = QWidget()
        note_layout = QHBoxLayout(note_holder)
        note_layout.setContentsMargins(
            SIZE["dialog_control_x"] - B, 0, SIZE["dialog_label_x"], SPACE["sm"]
        )
        note_layout.addWidget(self.note)
        self.note_holder = note_holder
        note_holder.hide()
        outer.addWidget(note_holder)

    def set_error(self, text: str, warning: bool = False) -> None:
        self.error.set_text(text, warning)
        self.error_holder.setVisible(bool(text))

    def set_note(self, text: str, role: str = "meta") -> None:
        """控制項下方的說明 (role: meta 是淡色說明, warning 是要注意的訊息); 空字串則隱藏"""
        set_role(self.note, role)
        if role == "meta":
            self.note.setStyleSheet(f"color: {tokens.TEXT_FAINT};")
        else:
            self.note.setStyleSheet("")
        self.note.setText(text)
        if text:
            self.note.ensurePolished()
            width = (
                SIZE["dialog_w"] - 2 * SIZE["dialog_pad"] - 2 * B
                - (SIZE["dialog_control_x"] - B) - SIZE["dialog_label_x"]
                - SIZE["scrollbar_w"]  # 內容區捲動時捲軸佔掉的寬度: 寧可多留一行空白也不截字
            )  # fmt: skip
            rect = self.note.fontMetrics().boundingRect(
                QRect(0, 0, width, 10_000), Qt.TextFlag.TextWordWrap, text
            )
            self.note.setFixedHeight(rect.height())
        self.note_holder.setVisible(bool(text))


class SettingsDialog(QDialog):
    """NGS 設定 (Primer 組合與門檻、工具); 輸入時驗證, 有錯「確定」停用且錯誤顯示在欄位下方

    「Primer 組合」下拉: 內建組合、已儲存的自訂組合、最後一項「新增自訂…」。
    - 內建: 序列唯讀 (只是文字)。
    - 已儲存的自訂: 可改名稱與序列;「儲存」寫回 (名稱改成另一個自訂組合的名稱時, 先在名稱下方顯示
      「會取代既有的…」再取代), 「刪除」按一次變成「確定刪除？」, 再按才刪; 刪除後欄位保留原值、
      切到「新增自訂…」, 直接按「儲存」就能復原。
    - 新增自訂: 名稱與序列;「儲存」後出現在清單。不儲存直接按「確定」也可以, 只用在這一次執行。
    """

    def __init__(
        self,
        current: SettingsValues,
        auto_tools: Mapping[str, str],
        parent: QWidget | None = None,
        notice: str = "",
    ) -> None:
        super().__init__(parent)
        self.setObjectName("SettingsDialog")
        self.setWindowTitle(tr("NGS 設定"))
        self.setModal(True)
        self.setWindowFlags(Qt.WindowType.Dialog | Qt.WindowType.FramelessWindowHint)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)
        margin = SIZE["dialog_margin"]
        self.setFixedWidth(SIZE["dialog_w"] + 2 * margin)
        self._auto_tools = dict(auto_tools)
        self._defaults = default_values()
        self._scrim: _Scrim | None = None
        store = load_custom_primers()
        self._custom: list[PrimerSet] = list(store.sets)
        self._needs_backup = store.needs_backup
        self._draft = ("", "", "")  # 「新增自訂…」的名稱與序列: 切到別的組合再切回來時還在
        self._delete_armed = False
        self._last_backup: Path | None = None
        # 檔案的問題一直顯示到下一次存檔 (存檔時原檔會先備份, 問題才算處理掉)
        self._problems = self._problems_text(store) if store.problems else ""
        self._message = (notice, "warning") if notice else self._base_message()

        outer = self._outer = QVBoxLayout(self)
        outer.setContentsMargins(margin, margin, margin, margin)
        outer.setSpacing(0)

        # 標題列
        title_bar = QWidget()
        title_bar.setFixedHeight(SIZE["dialog_title_h"])
        title_row = QHBoxLayout(title_bar)
        title_row.setContentsMargins(SPACE["xl"], 0, SPACE["md"], 0)
        self.title_label = QLabel(tr("NGS 設定"))
        set_role(self.title_label, "title")
        self.close_button = IconButton("x", tr("取消"))
        self.close_button.setToolTip(
            ""
        )  # 關閉鈕不放 tooltip (tooltip 只給被省略的文字與純圖示鈕); 名稱只給無障礙
        self.close_button.setFocusPolicy(Qt.FocusPolicy.NoFocus)  # 鍵盤用 Esc 關閉, 不佔 Tab 順序
        self.close_button.clicked.connect(self.reject)
        title_row.addWidget(self.title_label, 1)
        title_row.addWidget(self.close_button)
        self._title_bar = title_bar
        outer.addWidget(title_bar)

        # 內容 (放不下時只有這裡捲動, 標題與按鈕固定)
        self._scroll = QScrollArea()
        self._scroll.setWidgetResizable(True)
        self._scroll.setFrameShape(QFrame.Shape.NoFrame)
        self._scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        form = QWidget()
        form.setObjectName("WorkArea")
        form.setStyleSheet("#WorkArea { background: transparent; }")
        self._form = form
        root = QVBoxLayout(form)
        pad = SIZE["dialog_pad"]
        root.setContentsMargins(pad, SIZE["dialog_top_pad"], pad, 0)
        root.setSpacing(0)
        self._scroll.setWidget(form)
        outer.addWidget(self._scroll, 1)

        self.mode_combo = QComboBox()
        self.mode_combo.setFixedHeight(SIZE["field_h"])
        self.save_button = Button(tr("儲存"), ButtonKind.SMALL)
        self.save_button.clicked.connect(self.save_primer_set)
        self.delete_button = Button(tr("刪除"), ButtonKind.SMALL)
        self.delete_button.clicked.connect(self.delete_primer_set)
        mode_control = QWidget()
        mode_layout = QHBoxLayout(mode_control)
        mode_layout.setContentsMargins(0, 0, 0, 0)
        mode_layout.setSpacing(SPACE["sm"])
        mode_layout.addWidget(self.mode_combo, 1)
        mode_layout.addWidget(self.save_button)
        mode_layout.addWidget(self.delete_button)
        self.name_edit = QLineEdit()
        self.name_edit.setFixedHeight(SIZE["field_h"])
        self.forward_edit = self._primer_edit()
        self.reverse_edit = self._primer_edit()
        self.quality_edit = self._number_edit()
        self.length_edit = self._number_edit()
        self.rows: dict[str, _FieldRow] = {
            "mode": _FieldRow(tr("Primer 組合"), mode_control),
            "name": _FieldRow(tr("名稱"), self.name_edit),
            "forward": _FieldRow(tr("正向 Primer"), self.forward_edit),
            "reverse": _FieldRow(tr("反向 Primer"), self.reverse_edit),
            "quality": _FieldRow(
                tr("品質門檻"), self.quality_edit, tr("從第一個品質等於或低於此值的鹼基起截斷")
            ),
            "length": _FieldRow(tr("長度門檻"), self.length_edit, tr("bp，較短的序列捨棄")),
        }
        root.addWidget(SectionHeader(tr("Primer 與門檻"), "ngs-primer"))
        root.addSpacing(SIZE["section_gap"])
        card = GroupCard()
        for row in self.rows.values():
            card.add_row(row)
        self._primer_card = card
        root.addWidget(card)
        root.addSpacing(SIZE["dialog_group_gap"])
        root.addWidget(SectionHeader(tr("工具"), "ngs-tools"))
        root.addSpacing(SIZE["section_gap"])
        tools = GroupCard()
        self.tool_fields: dict[str, PathField] = {}
        self.tool_icons: dict[str, QLabel] = {}
        self.tool_buttons: dict[str, Button] = {}
        self._tool_states: dict[str, str] = {}
        for name in NGS_TOOLS:
            tools.add_row(self._tool_row(name, current))
        root.addWidget(tools)
        root.addSpacing(SIZE["dialog_group_gap"])

        # 按鈕列
        footer = QWidget()
        footer.setFixedHeight(SIZE["dialog_footer_h"])
        self._footer = footer
        buttons = QHBoxLayout(footer)
        buttons.setContentsMargins(pad, 0, pad, 0)
        buttons.setSpacing(SPACE["sm"])
        self.restore_button = Button(tr("還原預設"), ButtonKind.GHOST, "reset")
        self.restore_button.clicked.connect(self.restore_defaults)
        self.cancel_button = Button(tr("取消"), ButtonKind.SECONDARY)
        self.cancel_button.clicked.connect(self.reject)
        self.ok_button = Button(tr("確定"), ButtonKind.PRIMARY)
        self.ok_button.on_raised = True
        self.ok_button.clicked.connect(self.accept)
        buttons.addWidget(self.restore_button)
        buttons.addStretch(1)
        buttons.addWidget(self.cancel_button)
        buttons.addWidget(self.ok_button)
        outer.addWidget(footer)

        self.mode_combo.currentIndexChanged.connect(self._on_mode_changed)
        for edit in (
            self.name_edit,
            self.forward_edit,
            self.reverse_edit,
            self.quality_edit,
            self.length_edit,
        ):
            edit.textChanged.connect(lambda _t: self._on_edited())
        self.set_values(current)

    # --- 建構輔助 ---

    def _primer_edit(self) -> QLineEdit:
        edit = QLineEdit()
        set_role(edit, "mono")  # 等寬字型由 QSS 指定 (widget 字型會被 app 樣式表蓋掉)
        edit.setFixedHeight(SIZE["field_h"])
        return edit

    def _number_edit(self) -> QLineEdit:
        edit = QLineEdit()
        edit.setFixedWidth(SIZE["dialog_number_w"])
        edit.setFixedHeight(SIZE["field_h"])
        return edit

    def _tool_row(self, name: str, current: SettingsValues) -> QWidget:
        row = QWidget()
        row.setFixedHeight(SIZE["dialog_row_h"])
        layout = QHBoxLayout(row)
        layout.setContentsMargins(SIZE["dialog_label_x"], 0, SIZE["dialog_label_x"], 0)
        layout.setSpacing(SPACE["md"])
        icon_label = QLabel()
        icon_label.setFixedSize(SIZE["icon"], SIZE["icon"])
        edit = PathField(tr("找不到"))
        edit.setAcceptDrops(False)  # 工具是檔案, 不接受拖資料夾
        edit.elide_mode = Qt.TextElideMode.ElideLeft  # 路徑尾段 (檔名) 最重要
        edit.mono = True
        edit.set_path(current.tool_overrides.get(name) or self._auto_tools.get(name, ""))
        edit.textChanged.connect(lambda _t, n=name: self._update_tool_status(n))
        button = Button(tr("選擇"), ButtonKind.SMALL)
        button.clicked.connect(lambda _c=False, n=name: self._browse_tool(n))
        title = QLabel(name.capitalize())
        title.setFixedWidth(
            SIZE["dialog_control_x"] - SIZE["dialog_label_x"] - 2 * SPACE["md"] - 16
        )
        layout.addWidget(icon_label)
        layout.addWidget(title)
        layout.addWidget(edit, 1)
        layout.addWidget(button)
        self.tool_icons[name] = icon_label
        self.tool_fields[name] = edit
        self.tool_buttons[name] = button
        self._update_tool_status(name)
        return row

    # --- 值 ---

    def set_values(self, values: SettingsValues) -> None:
        """把值放進欄位 (還原預設與初始化共用)"""
        primer = values.primer_set
        if not primer.saved:
            self._draft = ("", primer.forward, primer.reverse)
        self._rebuild_combo(primer)
        self.quality_edit.setText(str(values.quality_threshold))
        self.length_edit.setText(str(values.length_threshold))
        for name in NGS_TOOLS:
            self.tool_fields[name].set_path(
                values.tool_overrides.get(name) or self._auto_tools.get(name, "")
            )
            self._update_tool_status(name)
        self._validate_live()

    def restore_defaults(self) -> None:
        """還原預設 (只改對話框內的欄位, 按確定才生效; 已儲存的自訂組合不受影響)"""
        self.set_values(self._defaults)

    # --- Primer 組合 ---

    def entries(self) -> list[PrimerSet | None]:
        """下拉清單的內容, 與項目一一對應: 內建、已儲存的自訂、None (新增自訂)"""
        return [*BUILTIN_SETS, *self._custom, None]

    def selected(self) -> PrimerSet | None:
        """目前選的組合 (None: 新增自訂)"""
        index = self.mode_combo.currentIndex()
        entries = self.entries()
        return entries[index] if 0 <= index < len(entries) else None

    def custom_sets(self) -> list[PrimerSet]:
        """已儲存的自訂組合 (與檔案內容一致)"""
        return list(self._custom)

    def _rebuild_combo(self, select: PrimerSet | None) -> None:
        """重建下拉並選到 select (依名稱找, 找不到或 None 時選「新增自訂…」)"""
        self.mode_combo.blockSignals(True)
        self.mode_combo.clear()
        for entry in self.entries():
            self.mode_combo.addItem(entry.name if entry is not None else tr(NEW_ITEM))
        index = len(self.entries()) - 1
        if select is not None and select.saved:
            key = name_key(select.name)
            index = next(
                (i for i, e in enumerate(self.entries()) if e and name_key(e.name) == key), index
            )
        self.mode_combo.setCurrentIndex(index)
        self.mode_combo.blockSignals(False)
        self._load_selection()

    def _base_message(self) -> tuple[str, str]:
        return (self._problems, "warning") if self._needs_backup else ("", "")

    def _on_mode_changed(self) -> None:
        self._message = self._base_message()
        self._load_selection()
        self._validate_live()

    def _load_selection(self) -> None:
        """依選到的組合填欄位與決定哪些可編輯"""
        self._disarm_delete()
        entry = self.selected()
        name, forward, reverse = (
            self._draft if entry is None else (entry.name, entry.forward, entry.reverse)
        )
        for edit, text in (
            (self.name_edit, name),
            (self.forward_edit, forward),
            (self.reverse_edit, reverse),
        ):
            edit.blockSignals(True)
            edit.setText(text)
            edit.blockSignals(False)
        locked = entry is not None and entry.builtin
        for edit in (self.forward_edit, self.reverse_edit):
            edit.setReadOnly(locked)
            set_prop(edit, "plain", locked)  # 固定的 Primer 只是文字, 不畫欄位框
            edit.setFocusPolicy(Qt.FocusPolicy.NoFocus if locked else Qt.FocusPolicy.StrongFocus)
        self.rows["name"].setVisible(not locked)
        self.save_button.setVisible(not locked)
        self.delete_button.setVisible(entry is not None and not entry.builtin)
        self.rows["reverse"].set_note("" if locked else tr(FILL_HINT))

    def _on_edited(self) -> None:
        if self.selected() is None:
            self._draft = (
                self.name_edit.text(),
                self.forward_edit.text(),
                self.reverse_edit.text(),
            )
        self._disarm_delete()
        self._validate_live()

    def _disarm_delete(self) -> None:
        self._delete_armed = False
        self.delete_button.setText(tr("刪除"))

    def _edited_set(self) -> PrimerSet | None:
        """欄位上的序列組成的組合 (名稱空白 = 未儲存); 序列無效時 None"""
        try:
            forward = normalize_sequence(N_("正向 Primer"), self.forward_edit.text())
            reverse = normalize_sequence(N_("反向 Primer"), self.reverse_edit.text())
        except ValueError:
            return None
        return PrimerSet("", forward, reverse)

    def primer_set(self) -> PrimerSet | None:
        """按「確定」會用的組合: 內建或與檔案相同的自訂組合原樣回傳, 其餘是未儲存的自訂組合"""
        entry = self.selected()
        if entry is not None and entry.builtin:
            return entry
        edited = self._edited_set()
        if edited is None:
            return None
        if (
            entry is not None
            and (edited.forward, edited.reverse) == (entry.forward, entry.reverse)
            and self.name_edit.text().strip() == entry.name
        ):
            return entry
        return edited

    def _name_problem(self) -> tuple[str, bool]:
        """名稱欄的訊息與是否只是提醒 (會取代既有組合); 名稱空白不算錯 (不存檔也能跑)"""
        entry = self.selected()
        text = self.name_edit.text()
        if (entry is not None and entry.builtin) or not text.strip():
            return "", False  # 內建組合沒有名稱欄
        try:
            name = check_name(text)
        except ValueError as error:
            return str(error), False
        if find_builtin(name) is not None:
            return tr("不可與內建組合同名。"), False
        other = self._other_custom(name)
        if other is not None:
            return tr("會取代既有的「{name}」", name=other.name), True
        return "", False

    def _other_custom(self, name: str) -> PrimerSet | None:
        """名稱相同 (不分大小寫) 的另一個已儲存組合 (不含目前正在編輯的那一個)"""
        current = self.selected()
        key = name_key(name)
        return next((s for s in self._custom if name_key(s.name) == key and s is not current), None)

    def can_save(self) -> bool:
        """「儲存」是否可按: 名稱與序列有效, 而且與已儲存的內容不同"""
        entry = self.selected()
        if entry is not None and entry.builtin:
            return False
        problem, warning = self._name_problem()
        if not self.name_edit.text().strip() or (problem and not warning):
            return False
        edited = self._edited_set()
        if edited is None:
            return False
        if entry is None:
            return True
        return (check_name(self.name_edit.text()), edited.forward, edited.reverse) != (
            entry.name,
            entry.forward,
            entry.reverse,
        )

    def save_primer_set(self) -> None:
        """儲存目前的名稱與序列 (新增、修改、改名; 同名的另一個組合會被取代, 名稱下方已先提醒)"""
        if not self.can_save():
            return
        edited = self._edited_set()
        assert edited is not None
        name = check_name(self.name_edit.text())
        saved = PrimerSet(name, edited.forward, edited.reverse)
        current = self.selected()
        replaced = self._other_custom(name)
        updated: list[PrimerSet] = []
        for s in self._custom:
            if s is current:
                updated.append(saved)
            elif s is not replaced:
                updated.append(s)
            elif current is None:
                updated.append(saved)  # 新增時與既有的同名: 取代在原位置
        if current is None and replaced is None:
            updated.append(saved)
        if not self._write(updated):
            return
        if current is None:
            self._draft = ("", "", "")
        backup = self._last_backup
        self._message = (
            (tr("已儲存「{name}」。", name=name), "meta")
            if backup is None
            else (
                tr("已儲存「{name}」；原檔有問題，已備份為 {file}。", name=name, file=backup.name),
                "warning",
            )
        )
        self._rebuild_combo(saved)
        self._validate_live()

    def delete_primer_set(self) -> None:
        """刪除: 第一次按只把按鈕換成「確定刪除？」, 再按一次才刪; 刪除後可按「儲存」復原"""
        entry = self.selected()
        if entry is None or entry.builtin:
            return
        if not self._delete_armed:
            self._delete_armed = True
            self.delete_button.setText(tr("確定刪除？"))
            return
        if not self._write([s for s in self._custom if s is not entry]):
            return
        self._draft = (entry.name, entry.forward, entry.reverse)  # 欄位留著: 按「儲存」就復原
        self._message = (tr("已刪除「{name}」；要復原，按「儲存」。", name=entry.name), "meta")
        self._rebuild_combo(None)
        self._validate_live()

    def _write(self, sets: list[PrimerSet]) -> bool:
        """寫檔; 失敗時把原因顯示在組合下方並回傳 False (清單不變)"""
        self._last_backup = None
        try:
            self._last_backup = save_custom_primers(sets, backup_first=self._needs_backup)
        except OSError as error:
            logger.error(tr("無法儲存自訂 Primer：{error}", error=error))
            self._message = (tr("無法儲存自訂 Primer：{error}", error=error), "warning")
            self._validate_live()
            return False
        self._custom = list(sets)
        self._needs_backup = False
        return True

    @staticmethod
    def _problems_text(store: CustomPrimers) -> str:
        """檔案有問題時顯示的訊息: 逐筆列出 (最多 MAX_PROBLEM_LINES 筆, 完整原因在 log)"""
        lines = [tr("自訂 Primer 檔有問題，以下沒有載入（檔案保留原狀）：")]
        lines += [tr("· {problem}", problem=p) for p in store.problems[:MAX_PROBLEM_LINES]]
        extra = len(store.problems) - MAX_PROBLEM_LINES
        if extra > 0:
            lines.append(tr("· 另有 {count} 筆，詳見 log", count=extra))
        return "\n".join(lines)

    def message_text(self) -> str:
        """「Primer 組合」下方目前的訊息 (檔案問題、找不到上次的組合、儲存或刪除的結果)"""
        return self._message[0]

    def tool_overrides(self) -> dict[str, str]:
        """手動指定的工具路徑 (與自動偵測相同或空白的不算)"""
        result: dict[str, str] = {}
        for name, edit in self.tool_fields.items():
            text = edit.path()
            auto = QDir.toNativeSeparators(self._auto_tools.get(name, ""))  # 欄位內是系統分隔符號
            if text and text != auto:
                result[name] = text
        return result

    def values(self) -> SettingsValues:
        """目前欄位的值 (需先通過驗證, 否則丟 ValueError)"""
        _forward, _reverse, quality, length = validate_config_values(
            self.forward_edit.text(),
            self.reverse_edit.text(),
            self.quality_edit.text(),
            self.length_edit.text(),
        )
        primer = self.primer_set()
        assert primer is not None  # 序列已通過驗證
        return SettingsValues(primer, quality, length, self.tool_overrides())

    # --- 驗證 ---

    def validate(self) -> dict[str, str]:
        """逐欄驗證, 回傳 {欄位: 錯誤訊息}; 其他欄位用預設值代入, 所以每個訊息只對應一個欄位

        名稱只影響「儲存」, 不擋「確定」, 所以不在這裡。
        """
        d = self._defaults
        dp = d.primer_set
        fwd, rev = self.forward_edit.text(), self.reverse_edit.text()
        quality, length = self.quality_edit.text(), self.length_edit.text()
        probes = {
            "forward": (fwd, dp.reverse, str(d.quality_threshold), str(d.length_threshold)),
            "reverse": (dp.forward, rev, str(d.quality_threshold), str(d.length_threshold)),
            "quality": (dp.forward, dp.reverse, quality, str(d.length_threshold)),
            "length": (dp.forward, dp.reverse, str(d.quality_threshold), length),
        }
        problems: dict[str, str] = {}
        for key, args in probes.items():
            try:
                validate_config_values(*args)
            except ValueError as error:
                problems[key] = str(error)
        return problems

    def _validate_live(self) -> None:
        """輸入時即時檢查: 錯誤顯示在欄位下方、紅框, 有錯時「確定」停用"""
        problems = self.validate()
        edits = {
            "forward": self.forward_edit,
            "reverse": self.reverse_edit,
            "quality": self.quality_edit,
            "length": self.length_edit,
        }
        for key, edit in edits.items():
            self.rows[key].set_error(problems.get(key, ""))
            set_prop(edit, "error", key in problems)
        name_problem, warning = self._name_problem()
        self.rows["name"].set_error(name_problem, warning)
        set_prop(self.name_edit, "error", bool(name_problem) and not warning)
        text, role = self._message
        self.rows["mode"].set_note(text, role or "meta")
        self.save_button.setEnabled(self.can_save())
        self.ok_button.setEnabled(not problems)
        self._fit_height()

    def accept(self) -> None:
        """確定: 驗證通過才關閉 (確定鈕有錯時本來就停用, 這裡擋的是 Enter 鍵)"""
        if self.validate():
            return
        super().accept()

    def error_text(self, key: str) -> str:
        """欄位下方目前顯示的錯誤 (沒有則空字串)"""
        return self.rows[key].error.text()

    # --- 工具 ---

    def _update_tool_status(self, name: str) -> None:
        state = tool_state(self.tool_fields[name].path(), self._auto_tools.get(name, ""))
        self._tool_states[name] = state
        missing = state == TOOL_MISSING
        label = self.tool_icons[name]
        label.setPixmap(
            icons.pixmap(
                "xcircle" if missing else "check", tokens.ERROR if missing else tokens.SUCCESS
            )
        )
        label.setAccessibleDescription(self.tool_status_text(name))

    def tool_status_text(self, name: str) -> str:
        return {
            TOOL_AUTO: tr("自動偵測"),
            TOOL_MANUAL: tr("手動指定"),
            TOOL_MISSING: tr("找不到"),
        }[self._tool_states[name]]

    def _browse_tool(self, name: str) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self, tr("選擇 {name} 執行檔", name=name.capitalize()), self.tool_fields[name].path()
        )
        if path:
            self.tool_fields[name].set_path(path)

    # --- 高度 ---

    def _limit_height(self) -> int:
        """視窗最高多少 (含透明邊): 不超過舊螢幕可用高度 (SIZE["dialog_max_h"]), 也不超過目前螢幕的可用高度"""
        limit = SIZE["dialog_max_h"]
        screen = self.screen()
        if screen is not None:
            limit = min(limit, screen.availableGeometry().height())
        parent = self.parentWidget()
        if parent is not None:
            # 不頂到主視窗的邊: 上下各留 dialog_window_gap (超過時內容區捲動)
            limit = min(limit, parent.window().height() - 2 * SIZE["dialog_window_gap"])
        return limit

    def _fit_height(self) -> None:
        """內容放得下就不捲動; 超過上限時只有內容區捲動 (標題與按鈕固定)"""
        margin = SIZE["dialog_margin"]
        fixed = 2 * margin + self._title_bar.height() + self._footer.height()
        form_layout = self._form.layout()
        if form_layout is not None:
            form_layout.invalidate()
            form_layout.activate()  # 錯誤列剛顯示或隱藏: 先重排, 量到的高度才是新的
        wanted = self._form.sizeHint().height()
        shown = min(wanted, self._limit_height() - fixed)
        self._scroll.setMinimumHeight(shown)
        self.setMaximumHeight(self._limit_height())
        self.resize(self.width(), fixed + shown)  # 放得下就剛好, 放不下就卡在上限 (內容區捲動)
        self._reposition()

    def _reposition(self) -> None:
        """高度改變後仍置中於主視窗 (錯誤出現時對話框會變高)"""
        parent = self.parentWidget()
        if parent is not None and self.isVisible():
            window = parent.window()
            center = window.mapToGlobal(window.rect().center())
            self.move(center.x() - self.width() // 2, center.y() - self.height() // 2)

    # --- 外觀 ---

    def paintEvent(self, event: QPaintEvent) -> None:
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)
        m = SIZE["dialog_margin"]
        body = QRectF(m, m, self.width() - 2 * m, self.height() - 2 * m)
        paint.soft_shadow(
            p, body.x(), body.y(), body.width(), body.height(), RADIUS["dialog"],
            tokens.SHADOW["dialog"],
        )  # fmt: skip
        p.setPen(QPen(QColor(tokens.MENU_EDGE), B))
        p.setBrush(QColor(tokens.RAISED))
        p.drawRoundedRect(body.adjusted(0.5, 0.5, -0.5, -0.5), RADIUS["dialog"], RADIUS["dialog"])
        p.setPen(QPen(QColor(tokens.EDGE), B))
        title_bottom = m + self._title_bar.height()
        p.drawLine(int(body.left()) + B, title_bottom, int(body.right()) - B, title_bottom)
        footer_top = self.height() - m - self._footer.height()
        p.drawLine(int(body.left()) + B, footer_top, int(body.right()) - B, footer_top)

    def showEvent(self, event: QShowEvent) -> None:
        super().showEvent(event)
        parent = self.parentWidget()
        if parent is not None and self._scrim is None:
            window = parent.window()
            self._scrim = _Scrim(window)
            self._scrim.show()
            self._scrim.raise_()
            self.raise_()
        self._fit_height()

    def done(self, result: int) -> None:
        if self._scrim is not None:
            self._scrim.hide()
            self._scrim.deleteLater()
            self._scrim = None
        super().done(result)

    def mousePressEvent(self, event: QMouseEvent) -> None:
        """在標題列拖曳可移動對話框 (無框視窗沒有系統標題列)"""
        in_title = event.position().y() < SIZE["dialog_margin"] + SIZE["dialog_title_h"]
        handle = self.windowHandle()
        if in_title and handle is not None and event.button() == Qt.MouseButton.LeftButton:
            handle.startSystemMove()
            return
        super().mousePressEvent(event)

    def keyPressEvent(self, event: QKeyEvent) -> None:
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            if self.ok_button.isEnabled():
                self.accept()
            return
        super().keyPressEvent(event)
