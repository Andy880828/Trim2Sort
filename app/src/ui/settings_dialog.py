"""分析設定對話框 (NGS 與 Sanger 共用): Primer 組合與門檻、工具路徑

Analysis settings dialog (shared by NGS and Sanger): primer sets, thresholds and tool paths.

兩種分析的差異 (標題、門檻欄、工具清單、說明卡片) 只在 SettingsProfile; Sanger 沒有長度門檻。
門檻與工具只在這次執行有效; Primer 組合可以命名存檔 (ref/custom_primers.json, 讀寫在 src/primers.py),
頁面記住上次選的組合名稱。對話框不直接改 NGSConfig / SangerConfig, 確定後由頁面讀 values() 套用。
組合的新增、修改、改名、刪除都只改對話框裡的工作副本; 按「確定」才一次寫檔, 按「取消」或關閉
則檔案與目前設定都不變 (使用者決定: 取消要真的能反悔)。
驗證沿用 primers.normalize_sequence 與 ngs.parse_threshold, 輸入時即時檢查, 錯誤顯示在對應欄位下方, 有錯時「確定」停用。
外觀: 深色、無框、分組面板; 高度不超過舊螢幕可用高度 (SIZE["dialog_max_h"])。
"""

from collections.abc import Callable, Mapping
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

from src.ngs import NGS_TOOLS, NGSConfig, parse_threshold
from src.primers import (
    BUILTIN_SETS,
    FORWARD_LABEL,
    REVERSE_LABEL,
    CustomPrimers,
    PrimerSet,
    backup_path,
    check_name,
    find_builtin,
    load_custom_primers,
    name_key,
    normalize_sequence,
    save_custom_primers,
)
from src.sanger import SANGER_TOOLS, SangerConfig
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
NEW_NAME_HINT = N_("不填名稱就只用這一次，不儲存")  # 「新增自訂…」名稱欄的提示文字 (欄位空白時顯示)
# 檔案有問題時最多逐筆列出幾筆 (其餘寫「另有 n 筆」, 完整原因都在 log)
MAX_PROBLEM_LINES = 3
# 工具狀態
TOOL_AUTO = "auto"
TOOL_MANUAL = "manual"
TOOL_MISSING = "missing"
B = SIZE["border"]


@dataclass(frozen=True)
class SettingsValues:
    """對話框的值 (門檻已轉成整數); primer_set 的 name 為空表示未儲存的自訂組合; tool_overrides 只含手動指定的工具

    length_threshold 為 None 表示這種分析沒有長度門檻 (Sanger)。
    """

    primer_set: PrimerSet
    quality_threshold: int
    length_threshold: int | None
    tool_overrides: Mapping[str, str] = field(default_factory=dict)


def default_values() -> SettingsValues:
    """NGS 的預設設定 (NGSConfig 的預設值, 唯一決定點)"""
    config = NGSConfig()
    return SettingsValues(config.primer_set, config.quality_threshold, config.length_threshold)


def sanger_default_values() -> SettingsValues:
    """Sanger 的預設設定 (SangerConfig 的預設值, 唯一決定點); 沒有長度門檻"""
    config = SangerConfig()
    return SettingsValues(config.primer_set, config.quality_cutoff, None)


@dataclass(frozen=True)
class SettingsProfile:
    """一種分析的設定對話框: 標題、品質門檻欄的名稱與說明、工具、說明卡片 (文字都是 N_() 標記的原文)

    quality_label 是欄位左側的短名稱; quality_name 是錯誤訊息裡的完整名稱 (與 versions.txt 相同)。
    """

    title: str
    quality_label: str
    quality_name: str
    quality_hint: str
    tools: tuple[str, ...]
    primer_help: str  # help_cards.CARDS 的編號
    tools_help: str
    defaults: Callable[[], SettingsValues]
    has_length: bool


NGS_PROFILE = SettingsProfile(
    title=N_("NGS 設定"),
    quality_label=N_("品質門檻"),
    quality_name=N_("品質門檻"),
    quality_hint=N_("從第一個品質等於或低於此值的鹼基起截斷"),
    tools=NGS_TOOLS,
    primer_help="ngs-primer",
    tools_help="ngs-tools",
    defaults=default_values,
    has_length=True,
)
SANGER_PROFILE = SettingsProfile(
    title=N_("Sanger 設定"),
    quality_label=N_("品質修剪"),
    quality_name=N_("品質修剪門檻"),
    quality_hint=N_("從兩端修剪品質低於此值的鹼基"),
    tools=SANGER_TOOLS,
    primer_help="sanger-primer",
    tools_help="sanger-tools",
    defaults=sanger_default_values,
    has_length=False,
)


def values_from_config(config: NGSConfig, tool_overrides: Mapping[str, str]) -> SettingsValues:
    return SettingsValues(
        config.primer_set,
        config.quality_threshold,
        config.length_threshold,
        dict(tool_overrides),
    )


def values_from_sanger_config(
    config: SangerConfig, tool_overrides: Mapping[str, str]
) -> SettingsValues:
    return SettingsValues(config.primer_set, config.quality_cutoff, None, dict(tool_overrides))


def tool_state(text: str, auto_path: str) -> str:
    """工具路徑欄的狀態: 空白 → 用自動偵測 (沒有就是找不到); 與自動偵測相同 → 自動; 否則手動 (檔案不在則找不到)"""
    text, auto_path = QDir.toNativeSeparators(text), QDir.toNativeSeparators(auto_path)
    if not text:
        return TOOL_AUTO if auto_path else TOOL_MISSING
    if text == auto_path:
        return TOOL_AUTO
    return TOOL_MANUAL if Path(text).is_file() else TOOL_MISSING


@dataclass
class _Draft:
    """對話框裡的一組已儲存組合 (工作副本): 欄位上的文字與是否標記刪除; original 是檔案裡的樣子"""

    original: PrimerSet
    name: str
    forward: str
    reverse: str
    deleted: bool = False

    @classmethod
    def of(cls, primer_set: PrimerSet) -> "_Draft":
        return cls(primer_set, primer_set.name, primer_set.forward, primer_set.reverse)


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
        note_layout.addWidget(self.note, 1)
        # 訊息後面的連結 (目前只有刪除後的「復原」); 沒有時隱藏
        self.note_action = Button("", ButtonKind.LINK)
        self.note_action.hide()
        note_layout.addWidget(self.note_action, 0, Qt.AlignmentFlag.AlignTop)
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
    """分析設定 (Primer 組合與門檻、工具; 內容依 profile); 輸入時驗證, 有錯「確定」停用且錯誤顯示在欄位下方

    「Primer 組合」下拉: 內建組合、已儲存的自訂組合、最後一項「新增自訂…」。
    - 內建: 序列唯讀 (只是文字)。
    - 已儲存的自訂: 可改名稱與序列, 按「確定」後更新 (名稱改成另一個自訂組合的名稱時, 名稱下方先顯示
      「會取代既有的…」); 「刪除」只是標記, 清單裡立刻不見, 訊息旁有「復原」, 按「確定」才真的刪。
    - 新增自訂: 填了名稱, 按「確定」後存成這個名稱; 沒填名稱就只用這一次、不儲存。
    所有變更在按「確定」時一次寫檔 (有變才寫); 「取消」或關閉不寫任何東西。
    """

    def __init__(
        self,
        current: SettingsValues,
        auto_tools: Mapping[str, str],
        parent: QWidget | None = None,
        notice: str = "",
        profile: SettingsProfile = NGS_PROFILE,
    ) -> None:
        super().__init__(parent)
        self.profile = profile
        self.setObjectName("SettingsDialog")
        self.setWindowTitle(tr(profile.title))
        self.setModal(True)
        self.setWindowFlags(Qt.WindowType.Dialog | Qt.WindowType.FramelessWindowHint)
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground, True)
        margin = SIZE["dialog_margin"]
        self.setFixedWidth(SIZE["dialog_w"] + 2 * margin)
        self._auto_tools = dict(auto_tools)
        self._defaults = profile.defaults()
        self._scrim: _Scrim | None = None
        store = load_custom_primers()
        self._loaded: tuple[PrimerSet, ...] = store.sets  # 檔案裡的樣子 (比對有沒有變、還原預設)
        self._custom: list[_Draft] = [_Draft.of(s) for s in store.sets]
        self._needs_backup = store.needs_backup
        self._draft = ("", "", "")  # 「新增自訂…」的名稱與序列: 切到別的組合再切回來時還在
        self._deleted: list[_Draft] = []  # 標記刪除的順序 (「復原」從最後一筆起)
        self._initial = current.primer_set  # 刪掉選著的組合時改選它 (它也被刪了就選預設)
        # 檔案的問題一直顯示到對話框關閉 (按「確定」寫檔時原檔會先備份, 問題才算處理掉)
        self._problems = self._problems_text(store) if store.problems else ""
        # 一次性的訊息 (找不到上次的組合、寫檔失敗); 換組合時清掉
        self._message = (notice, "warning") if notice else ("", "")

        outer = self._outer = QVBoxLayout(self)
        outer.setContentsMargins(margin, margin, margin, margin)
        outer.setSpacing(0)

        # 標題列
        title_bar = QWidget()
        title_bar.setFixedHeight(SIZE["dialog_title_h"])
        title_row = QHBoxLayout(title_bar)
        title_row.setContentsMargins(SPACE["xl"], 0, SPACE["md"], 0)
        self.title_label = QLabel(tr(profile.title))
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
        self.delete_button = Button(tr("刪除"), ButtonKind.SMALL)
        self.delete_button.clicked.connect(self.delete_primer_set)
        mode_control = QWidget()
        mode_layout = QHBoxLayout(mode_control)
        mode_layout.setContentsMargins(0, 0, 0, 0)
        mode_layout.setSpacing(SPACE["sm"])
        mode_layout.addWidget(self.mode_combo, 1)
        mode_layout.addWidget(self.delete_button)
        self.name_edit = QLineEdit()
        self.name_edit.setFixedHeight(SIZE["field_h"])
        self.forward_edit = self._primer_edit()
        self.reverse_edit = self._primer_edit()
        self.quality_edit = self._number_edit()
        # 長度門檻只有 NGS 有 (Sanger 為 None, 不建這一列)
        self.length_edit = self._number_edit() if profile.has_length else None
        self.rows: dict[str, _FieldRow] = {
            "mode": _FieldRow(tr("Primer 組合"), mode_control),
            "name": _FieldRow(tr("名稱"), self.name_edit),
            "forward": _FieldRow(tr("正向 Primer"), self.forward_edit),
            "reverse": _FieldRow(tr("反向 Primer"), self.reverse_edit),
            "quality": _FieldRow(
                tr(profile.quality_label), self.quality_edit, tr(profile.quality_hint)
            ),
        }
        if self.length_edit is not None:
            self.rows["length"] = _FieldRow(
                tr("長度門檻"), self.length_edit, tr("bp，較短的序列捨棄")
            )
        root.addWidget(SectionHeader(tr("Primer 與門檻"), profile.primer_help))
        root.addSpacing(SIZE["section_gap"])
        card = GroupCard()
        for row in self.rows.values():
            card.add_row(row)
        self._primer_card = card
        root.addWidget(card)
        root.addSpacing(SIZE["dialog_group_gap"])
        root.addWidget(SectionHeader(tr("工具"), profile.tools_help))
        root.addSpacing(SIZE["section_gap"])
        tools = GroupCard()
        self.tool_fields: dict[str, PathField] = {}
        self.tool_icons: dict[str, QLabel] = {}
        self.tool_buttons: dict[str, Button] = {}
        self._tool_states: dict[str, str] = {}
        for name in profile.tools:
            tools.add_row(self._tool_row(name, current))
        root.addWidget(tools)
        root.addSpacing(SIZE["section_gap"])
        self.undo_button = self.rows["mode"].note_action
        self.undo_button.setText(tr("復原"))
        self.undo_button.clicked.connect(self.undo_delete)
        # 放不下時內容區捲動: 捲軸在對話框底色上要與頁面捲軸一樣看得見
        self._scroll.verticalScrollBar().setStyleSheet(
            f"QScrollBar::handle {{ background: {tokens.SCROLL_ON_RAISED}; }}"
        )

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
            *self._number_edits().values(),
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

    def _number_edits(self) -> dict[str, QLineEdit]:
        """門檻欄 (欄位代號 → 輸入框); Sanger 沒有長度門檻"""
        edits = {"quality": self.quality_edit}
        if self.length_edit is not None:
            edits["length"] = self.length_edit
        return edits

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
        if self.length_edit is not None:
            self.length_edit.setText(str(values.length_threshold))
        for name in self.profile.tools:
            self.tool_fields[name].set_path(
                values.tool_overrides.get(name) or self._auto_tools.get(name, "")
            )
            self._update_tool_status(name)
        self._validate_live()

    def restore_defaults(self) -> None:
        """還原預設: Primer 組合、門檻與工具回到預設, 並捨棄這次還沒確定的組合變更 (新增、修改、刪除)

        已儲存的組合不受影響 (檔案只在按「確定」時寫, 還原後沒有變更可寫)。
        """
        self._custom = [_Draft.of(s) for s in self._loaded]
        self._deleted = []
        self._draft = ("", "", "")
        self._message = ("", "")
        self.set_values(self._defaults)

    # --- Primer 組合 ---

    def _live(self) -> list[_Draft]:
        """下拉清單裡的自訂組合 (沒有標記刪除的)"""
        return [d for d in self._custom if not d.deleted]

    def entries(self) -> list[PrimerSet | None]:
        """下拉清單的內容, 與項目一一對應: 內建、自訂 (檔案裡的樣子)、None (新增自訂)"""
        return [*BUILTIN_SETS, *(d.original for d in self._live()), None]

    def selected(self) -> PrimerSet | None:
        """目前選的組合 (自訂組合回傳檔案裡的樣子; None: 新增自訂)"""
        index = self.mode_combo.currentIndex()
        entries = self.entries()
        return entries[index] if 0 <= index < len(entries) else None

    def _selected_draft(self) -> _Draft | None:
        """目前選的自訂組合的工作副本 (內建或新增自訂時 None)"""
        index = self.mode_combo.currentIndex() - len(BUILTIN_SETS)
        live = self._live()
        return live[index] if 0 <= index < len(live) else None

    def custom_sets(self) -> list[PrimerSet]:
        """按「確定」後檔案裡會有的組合 (目前欄位上的修改也算; 無效的修改照檔案原樣)"""
        return self._pending_sets()

    def _rebuild_combo(self, select: PrimerSet | _Draft | None) -> None:
        """重建下拉並選到 select (內建依名稱找, 自訂依工作副本找; 找不到或 None 時選「新增自訂…」)"""
        self.mode_combo.blockSignals(True)
        self.mode_combo.clear()
        for entry in self.entries():
            self.mode_combo.addItem(entry.name if entry is not None else tr(NEW_ITEM))
        index = len(self.entries()) - 1
        if isinstance(select, _Draft):
            live = self._live()
            if select in live:
                index = len(BUILTIN_SETS) + live.index(select)
        elif select is not None and select.saved:
            key = name_key(select.name)
            index = next(
                (i for i, e in enumerate(self.entries()) if e and name_key(e.name) == key), index
            )
        self.mode_combo.setCurrentIndex(index)
        self.mode_combo.blockSignals(False)
        self._load_selection()

    def _on_mode_changed(self) -> None:
        self._message = ("", "")
        self._load_selection()
        self._validate_live()

    def _load_selection(self) -> None:
        """依選到的組合填欄位 (自訂組合填工作副本上的文字) 與決定哪些可編輯"""
        entry = self.selected()
        draft = self._selected_draft()
        if entry is None:
            name, forward, reverse = self._draft
        elif draft is not None:
            name, forward, reverse = draft.name, draft.forward, draft.reverse
        else:
            name, forward, reverse = entry.name, entry.forward, entry.reverse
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
        self.name_edit.setPlaceholderText(tr(NEW_NAME_HINT) if entry is None else "")
        self.delete_button.setVisible(draft is not None)
        # 填法說明只在新增時顯示 (已儲存的組合是填好的; 省下的兩行讓 1040x660 不用捲動)
        self.rows["reverse"].set_note(tr(FILL_HINT) if entry is None else "")

    def _on_edited(self) -> None:
        texts = (self.name_edit.text(), self.forward_edit.text(), self.reverse_edit.text())
        draft = self._selected_draft()
        if self.selected() is None:
            self._draft = texts
        elif draft is not None:
            draft.name, draft.forward, draft.reverse = texts
        self._validate_live()

    @staticmethod
    def _sequences(forward: str, reverse: str) -> tuple[str, str] | None:
        """整理後的正反向序列; 任一無效時 None"""
        try:
            return (
                normalize_sequence(N_("正向 Primer"), forward),
                normalize_sequence(N_("反向 Primer"), reverse),
            )
        except ValueError:
            return None

    def _draft_set(self, draft: _Draft) -> PrimerSet | None:
        """工作副本組成的組合; 名稱或序列無效時 None。與檔案相同時回傳檔案裡的那一個"""
        sequences = self._sequences(draft.forward, draft.reverse)
        if sequences is None or self._name_error(draft.name, saved=True):
            return None
        edited = PrimerSet(check_name(draft.name), *sequences)
        return draft.original if edited == draft.original else edited

    def primer_set(self) -> PrimerSet | None:
        """按「確定」會用的組合: 內建原樣; 自訂與命名的新增組合有名稱; 沒填名稱的新增組合名稱空白"""
        entry = self.selected()
        if entry is not None and entry.builtin:
            return entry
        draft = self._selected_draft()
        if draft is not None:
            return self._draft_set(draft)
        name, forward, reverse = self._draft
        sequences = self._sequences(forward, reverse)
        if sequences is None or self._name_error(name, saved=False):
            return None
        return PrimerSet(check_name(name) if name.strip() else "", *sequences)

    def _name_error(self, text: str, saved: bool) -> str:
        """名稱的錯誤 (擋「確定」); saved: 已儲存的組合名稱不可空白 (新增時空白 = 只用這一次)"""
        if not text.strip() and not saved:
            return ""
        try:
            name = check_name(text)
        except ValueError as error:
            return str(error)
        if find_builtin(name) is not None:
            return tr("不可與內建組合同名")
        return ""

    def _name_problem(self) -> tuple[str, bool]:
        """名稱欄的訊息與是否只是提醒 (會取代既有組合)"""
        entry = self.selected()
        if entry is not None and entry.builtin:
            return "", False  # 內建組合沒有名稱欄
        draft = self._selected_draft()
        text = self.name_edit.text()
        error = self._name_error(text, saved=draft is not None)
        if error:
            return error, False
        if not text.strip():
            return "", False
        other = self._other_custom(check_name(text))
        if other is not None:
            return tr("會取代既有的「{name}」", name=other.name.strip()), True
        return "", False

    def _other_custom(self, name: str) -> _Draft | None:
        """名稱相同 (不分大小寫) 的另一個自訂組合 (不含目前正在編輯的那一個與標記刪除的)"""
        current = self._selected_draft()
        key = name_key(name)
        return next((d for d in self._live() if name_key(d.name) == key and d is not current), None)

    def _pending_sets(self) -> list[PrimerSet]:
        """按「確定」後要寫進檔案的組合 (依清單順序)

        修改過或新增的組合與另一個沒修改的同名時, 取代它 (新增的放在被取代者的位置)。
        修改無效的組合照檔案原樣 (確定前會先選到它並顯示錯誤, 不會走到這裡)。
        """
        items: list[tuple[PrimerSet, bool]] = []
        for draft in self._live():
            edited = self._draft_set(draft)
            items.append(
                (draft.original, False)
                if edited is None
                else (edited, edited is not draft.original)
            )
        if self.selected() is None:
            new = self.primer_set()
            if new is not None and new.saved:
                items.append((new, True))
        result: list[PrimerSet] = []
        index: dict[str, int] = {}
        for primer_set, changed in items:
            key = name_key(primer_set.name)
            if key in index:
                if changed:
                    result[index[key]] = primer_set
                continue
            index[key] = len(result)
            result.append(primer_set)
        return result

    def _dirty(self) -> bool:
        """這次有沒有要寫進檔案的變更"""
        return tuple(self._pending_sets()) != self._loaded

    def delete_primer_set(self) -> None:
        """刪除: 只標記 (清單裡立刻不見, 訊息旁有「復原」), 按「確定」才從檔案移除"""
        draft = self._selected_draft()
        if draft is None:
            return
        draft.deleted = True
        self._deleted.append(draft)
        self._message = ("", "")
        keep = self._initial
        if (
            keep.saved
            and not keep.builtin
            and not any(name_key(d.original.name) == name_key(keep.name) for d in self._live())
        ):
            keep = self._defaults.primer_set  # 開啟時選的組合也被刪了: 改選預設
        self._rebuild_combo(keep)
        self._validate_live()

    def undo_delete(self) -> None:
        """復原最後一筆標記刪除的組合並選到它"""
        if not self._deleted:
            return
        draft = self._deleted.pop()
        draft.deleted = False
        self._message = ("", "")
        self._rebuild_combo(draft)
        self._validate_live()

    def _write(self, sets: list[PrimerSet]) -> bool:
        """寫檔; 失敗時把原因顯示在組合下方並回傳 False (對話框不關)"""
        try:
            backup = save_custom_primers(sets, backup_first=self._needs_backup)
        except OSError as error:
            logger.error(tr("無法儲存自訂 Primer：{error}", error=error))
            self._message = (tr("無法儲存自訂 Primer：{error}", error=error), "warning")
            self._validate_live()
            self._scroll.ensureWidgetVisible(self.rows["mode"])  # 訊息在最上面: 捲下去時拉回來
            return False
        if backup is not None:
            logger.warning(tr("原檔有問題，已備份為 {file}", file=backup))
        return True

    @staticmethod
    def _problems_text(store: CustomPrimers) -> str:
        """檔案有問題時顯示的訊息: 逐筆列出 (最多 MAX_PROBLEM_LINES 筆, 完整原因在 log)"""
        lines = [tr("自訂 Primer 檔有問題，以下沒有載入（檔案保留原狀）：")]
        lines += [tr("· {problem}", problem=p) for p in store.problems[:MAX_PROBLEM_LINES]]
        extra = len(store.problems) - MAX_PROBLEM_LINES
        if extra > 0:
            lines.append(tr("· 另有 {count} 筆，詳見 Log", count=extra))
        return "\n".join(lines)

    def _compose_message(self) -> tuple[str, str]:
        """「Primer 組合」下方的訊息與樣式: 一次性訊息、檔案問題 (與寫入前會先備份)、標記刪除"""
        lines: list[str] = []
        warning = False
        text, role = self._message
        if text:
            lines.append(text)
            warning = role == "warning"
        if self._needs_backup:
            lines.append(self._problems)
            if self._dirty():
                lines.append(
                    tr("按「確定」會改寫檔案，原檔先備份為 {file}", file=backup_path().name)
                )
            warning = True
        if self._deleted:
            lines.append(
                tr("已刪除「{name}」，按「確定」後生效", name=self._deleted[-1].original.name)
            )
        return "\n".join(lines), ("warning" if warning else "meta")

    def message_text(self) -> str:
        """「Primer 組合」下方目前的訊息 (找不到上次的組合、寫檔失敗、檔案問題、標記刪除)"""
        return self._compose_message()[0]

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
        problems = self.validate()
        if problems:
            raise ValueError(next(iter(problems.values())))
        quality = parse_threshold(self.profile.quality_name, self.quality_edit.text())
        length = (
            parse_threshold(N_("長度門檻"), self.length_edit.text())
            if self.length_edit is not None
            else None
        )
        primer = self.primer_set()
        assert primer is not None  # 序列與名稱已通過驗證
        return SettingsValues(primer, quality, length, self.tool_overrides())

    # --- 驗證 ---

    def validate(self) -> dict[str, str]:
        """逐欄驗證, 回傳 {欄位: 錯誤訊息} (每個訊息只對應一個欄位)

        名稱的錯誤另外由 _name_problem 檢查 (也擋「確定」)。
        """
        checks: dict[str, Callable[[], object]] = {
            "forward": lambda: normalize_sequence(FORWARD_LABEL, self.forward_edit.text()),
            "reverse": lambda: normalize_sequence(REVERSE_LABEL, self.reverse_edit.text()),
            "quality": lambda: parse_threshold(self.profile.quality_name, self.quality_edit.text()),
        }
        length_edit = self.length_edit
        if length_edit is not None:
            checks["length"] = lambda: parse_threshold(N_("長度門檻"), length_edit.text())
        problems: dict[str, str] = {}
        for key, check in checks.items():
            try:
                check()
            except ValueError as error:
                problems[key] = str(error)
        return problems

    def _validate_live(self) -> None:
        """輸入時即時檢查: 錯誤顯示在欄位下方、紅框, 有錯時「確定」停用"""
        problems = self.validate()
        edits = {
            "forward": self.forward_edit,
            "reverse": self.reverse_edit,
            **self._number_edits(),
        }
        for key, edit in edits.items():
            self.rows[key].set_error(problems.get(key, ""))
            set_prop(edit, "error", key in problems)
        name_problem, warning = self._name_problem()
        self.rows["name"].set_error(name_problem, warning)
        name_blocks = bool(name_problem) and not warning
        set_prop(self.name_edit, "error", name_blocks)
        text, role = self._compose_message()
        self.rows["mode"].set_note(text, role)
        self.undo_button.setVisible(bool(self._deleted))
        self.ok_button.setEnabled(not problems and not name_blocks)
        self._fit_height()

    def accept(self) -> None:
        """確定: 驗證通過才寫檔 (有變更時) 並關閉; 寫檔失敗時不關, 原因顯示在組合下方

        沒選著、但修改後無效的自訂組合: 先選到它 (欄位顯示錯誤), 不寫也不關。
        """
        if self.validate() or (self._name_problem()[0] and not self._name_problem()[1]):
            return
        for draft in self._live():
            if draft is not self._selected_draft() and self._draft_set(draft) is None:
                self._rebuild_combo(draft)
                self._validate_live()
                self._scroll.ensureWidgetVisible(self.rows["mode"])
                return
        if self._dirty() and not self._write(self._pending_sets()):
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
