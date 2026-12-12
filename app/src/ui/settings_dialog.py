"""NGS 設定對話框: Primer 與門檻、工具路徑

NGS settings dialog: primers, thresholds and tool paths.

設定只在這次執行有效 (不記住)。對話框不直接改 NGSConfig, 確定後由頁面讀 values() 套用。
驗證沿用 ngs.validate_config_values, 輸入時即時檢查, 錯誤顯示在對應欄位下方, 有錯時「確定」停用。
外觀: 深色、無框、分組面板; 高度不超過舊螢幕可用高度 (SIZE["dialog_max_h"])。
"""

from collections.abc import Mapping
from dataclasses import dataclass, field
from pathlib import Path

from PySide6.QtCore import QDir, QRectF, Qt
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
from src.ui import icons, paint, tokens
from src.ui.tokens import RADIUS, SIZE, SPACE
from src.ui.widgets import Button, ButtonKind, GroupCard, IconButton, PathField, set_prop, set_role
from src.utils.i18n import tr

# primer_mode 的值 (NGSConfig.primer_mode): 內建 Primer 與自訂
PRIMER_MIFISH = "MiFish-U"
PRIMER_CUSTOM = "Manual"
# 工具狀態
TOOL_AUTO = "auto"
TOOL_MANUAL = "manual"
TOOL_MISSING = "missing"
B = SIZE["border"]


@dataclass(frozen=True)
class SettingsValues:
    """對話框的值 (Primer 已整理成大寫、門檻已轉成整數); tool_overrides 只含手動指定的工具"""

    primer_mode: str
    forward_primer: str
    reverse_primer: str
    quality_threshold: int
    length_threshold: int
    tool_overrides: Mapping[str, str] = field(default_factory=dict)


def default_values() -> SettingsValues:
    """預設設定 (NGSConfig 的預設值, 唯一決定點)"""
    config = NGSConfig()
    return SettingsValues(
        config.primer_mode,
        config.forward_primer,
        config.reverse_primer,
        config.quality_threshold,
        config.length_threshold,
    )


def values_from_config(config: NGSConfig, tool_overrides: Mapping[str, str]) -> SettingsValues:
    return SettingsValues(
        config.primer_mode,
        config.forward_primer,
        config.reverse_primer,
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

    def set_text(self, text: str) -> None:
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

    def set_error(self, text: str) -> None:
        self.error.set_text(text)
        self.error_holder.setVisible(bool(text))


class SettingsDialog(QDialog):
    """NGS 設定 (Primer 與門檻、工具); 輸入時驗證, 有錯「確定」停用且錯誤顯示在欄位下方"""

    def __init__(
        self,
        current: SettingsValues,
        auto_tools: Mapping[str, str],
        parent: QWidget | None = None,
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
        self._custom_primers = (current.forward_primer, current.reverse_primer)
        self._defaults = default_values()
        self._scrim: _Scrim | None = None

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
        self.mode_combo.addItem("MiFish-U", PRIMER_MIFISH)
        self.mode_combo.addItem(tr("自訂"), PRIMER_CUSTOM)
        self.mode_combo.setFixedHeight(SIZE["field_h"])
        self.forward_edit = self._primer_edit()
        self.reverse_edit = self._primer_edit()
        self.quality_edit = self._number_edit()
        self.length_edit = self._number_edit()
        self.rows: dict[str, _FieldRow] = {
            "mode": _FieldRow(tr("Primer 組合"), self.mode_combo),
            "forward": _FieldRow(tr("正向 Primer"), self.forward_edit),
            "reverse": _FieldRow(tr("反向 Primer"), self.reverse_edit),
            "quality": _FieldRow(
                tr("品質門檻"), self.quality_edit, tr("自第一個低於此品質的鹼基截斷")
            ),
            "length": _FieldRow(tr("長度門檻"), self.length_edit, tr("bp，較短的序列捨棄")),
        }
        root.addWidget(self._section(tr("Primer 與門檻")))
        root.addSpacing(SIZE["section_gap"])
        card = GroupCard()
        for row in self.rows.values():
            card.add_row(row)
        root.addWidget(card)
        root.addSpacing(SIZE["dialog_group_gap"])
        root.addWidget(self._section(tr("工具")))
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
        for edit in (self.forward_edit, self.reverse_edit, self.quality_edit, self.length_edit):
            edit.textChanged.connect(lambda _t: self._validate_live())
        self.set_values(current)

    # --- 建構輔助 ---

    def _section(self, text: str) -> QLabel:
        widget = QLabel(text)
        set_role(widget, "section")
        widget.setFixedHeight(SIZE["section_h"])
        return widget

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
        self._custom_primers = (values.forward_primer, values.reverse_primer)
        index = self.mode_combo.findData(values.primer_mode)
        self.mode_combo.blockSignals(True)
        self.mode_combo.setCurrentIndex(max(index, 0))
        self.mode_combo.blockSignals(False)
        self.forward_edit.setText(values.forward_primer)
        self.reverse_edit.setText(values.reverse_primer)
        self.quality_edit.setText(str(values.quality_threshold))
        self.length_edit.setText(str(values.length_threshold))
        self._apply_mode_lock()
        for name in NGS_TOOLS:
            self.tool_fields[name].set_path(
                values.tool_overrides.get(name) or self._auto_tools.get(name, "")
            )
            self._update_tool_status(name)
        self._validate_live()

    def restore_defaults(self) -> None:
        """還原預設 (只改對話框內的欄位, 按確定才生效)"""
        self.set_values(self._defaults)

    def primer_mode(self) -> str:
        data = self.mode_combo.currentData()
        return data if isinstance(data, str) else PRIMER_MIFISH

    def _on_mode_changed(self) -> None:
        if self.primer_mode() == PRIMER_MIFISH:
            # 離開自訂前記住使用者輸入, 切回來時還在
            self._custom_primers = (self.forward_edit.text(), self.reverse_edit.text())
            self.forward_edit.setText(self._defaults.forward_primer)
            self.reverse_edit.setText(self._defaults.reverse_primer)
        else:
            self.forward_edit.setText(self._custom_primers[0])
            self.reverse_edit.setText(self._custom_primers[1])
        self._apply_mode_lock()
        self._validate_live()

    def _apply_mode_lock(self) -> None:
        locked = self.primer_mode() == PRIMER_MIFISH
        for edit in (self.forward_edit, self.reverse_edit):
            edit.setReadOnly(locked)
            set_prop(edit, "plain", locked)  # 固定的 Primer 只是文字, 不畫欄位框
            edit.setFocusPolicy(Qt.FocusPolicy.NoFocus if locked else Qt.FocusPolicy.StrongFocus)
        if locked:
            self.forward_edit.setText(self._defaults.forward_primer)
            self.reverse_edit.setText(self._defaults.reverse_primer)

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
        forward, reverse, quality, length = validate_config_values(
            self.forward_edit.text(),
            self.reverse_edit.text(),
            self.quality_edit.text(),
            self.length_edit.text(),
        )
        return SettingsValues(
            self.primer_mode(), forward, reverse, quality, length, self.tool_overrides()
        )

    # --- 驗證 ---

    def validate(self) -> dict[str, str]:
        """逐欄驗證, 回傳 {欄位: 錯誤訊息}; 其他欄位用預設值代入, 所以每個訊息只對應一個欄位"""
        d = self._defaults
        fwd, rev = self.forward_edit.text(), self.reverse_edit.text()
        quality, length = self.quality_edit.text(), self.length_edit.text()
        probes = {
            "forward": (fwd, d.reverse_primer, str(d.quality_threshold), str(d.length_threshold)),
            "reverse": (d.forward_primer, rev, str(d.quality_threshold), str(d.length_threshold)),
            "quality": (d.forward_primer, d.reverse_primer, quality, str(d.length_threshold)),
            "length": (d.forward_primer, d.reverse_primer, str(d.quality_threshold), length),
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
