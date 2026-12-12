"""NGS 設定對話框: Primer 與門檻、工具路徑

NGS settings dialog: primers, thresholds and tool paths.

設定只在這次執行有效 (不記住)。對話框不直接改 NGSConfig, 確定後由頁面讀 values() 套用。
驗證沿用 ngs.validate_config_values, 錯誤顯示在對應欄位下方, 有錯時「確定」不關閉。
"""

from collections.abc import Mapping
from dataclasses import dataclass, field
from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QComboBox,
    QDialog,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QScrollArea,
    QVBoxLayout,
    QWidget,
)

from src.ngs import NGS_TOOLS, NGSConfig, validate_config_values
from src.ui.tokens import ANALYSIS_SIZE, SIZE, SPACE
from src.ui.widgets import PathField, divider, label, secondary_button, set_prop, set_role
from src.utils.i18n import tr

# primer_mode 的值 (NGSConfig.primer_mode): 內建 Primer 與自訂
PRIMER_MIFISH = "MiFish-U"
PRIMER_CUSTOM = "Manual"
# 工具狀態
TOOL_AUTO = "auto"
TOOL_MANUAL = "manual"
TOOL_MISSING = "missing"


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
    if not text:
        return TOOL_AUTO if auto_path else TOOL_MISSING
    if text == auto_path:
        return TOOL_AUTO
    return TOOL_MANUAL if Path(text).is_file() else TOOL_MISSING


class SettingsDialog(QDialog):
    """NGS 設定 (Primer 與門檻、工具); 確定時驗證, 有錯不關閉"""

    def __init__(
        self,
        current: SettingsValues,
        auto_tools: Mapping[str, str],
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle(tr("NGS 設定"))
        self.setModal(True)
        self.setFixedWidth(ANALYSIS_SIZE["dialog_w"])
        self._auto_tools = dict(auto_tools)
        self._custom_primers = (current.forward_primer, current.reverse_primer)
        self._defaults = default_values()

        outer = self._outer = QVBoxLayout(self)
        outer.setContentsMargins(SPACE["xxl"], SPACE["xxl"], SPACE["xxl"], SPACE["xxl"])
        outer.setSpacing(SPACE["md"])
        # 表單放進捲動區, 按鈕列固定貼底: 螢幕可用高度不夠時只有表單捲動, 「確定」一定看得到
        self._scroll = QScrollArea()
        self._scroll.setWidgetResizable(True)
        self._scroll.setFrameShape(QFrame.Shape.NoFrame)
        self._scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarPolicy.ScrollBarAlwaysOff)
        form = QWidget()
        form.setObjectName("WorkArea")
        self._form = form
        root = QVBoxLayout(form)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(SPACE["md"])
        self._scroll.setWidget(form)
        outer.addWidget(self._scroll, 1)

        root.addWidget(label(tr("Primer 與門檻"), "section"))
        grid = QGridLayout()
        grid.setHorizontalSpacing(SPACE["md"])
        grid.setVerticalSpacing(SPACE["xs"])
        grid.setColumnMinimumWidth(0, ANALYSIS_SIZE["dialog_label_w"])
        grid.setColumnStretch(1, 1)
        root.addLayout(grid)

        self.mode_combo = QComboBox()
        self.mode_combo.addItem("MiFish-U", PRIMER_MIFISH)
        self.mode_combo.addItem(tr("自訂"), PRIMER_CUSTOM)
        self.forward_edit = self._primer_edit()
        self.reverse_edit = self._primer_edit()
        self.quality_edit = self._number_edit()
        self.length_edit = self._number_edit()
        self.errors: dict[str, QLabel] = {}
        row = 0
        row = self._add_field(grid, row, "mode", tr("Primer 組合"), self.mode_combo)
        row = self._add_field(grid, row, "forward", tr("正向 Primer"), self.forward_edit)
        row = self._add_field(grid, row, "reverse", tr("反向 Primer"), self.reverse_edit)
        row = self._add_field(
            grid,
            row,
            "quality",
            tr("品質門檻"),
            self.quality_edit,
            tr("自第一個低於此品質的鹼基截斷"),
        )
        row = self._add_field(
            grid,
            row,
            "length",
            tr("長度門檻"),
            self.length_edit,
            tr("bp, 較短的序列捨棄"),
        )

        root.addSpacing(SPACE["sm"])
        root.addWidget(divider())
        root.addSpacing(SPACE["sm"])
        root.addWidget(label(tr("工具"), "section"))
        tools = QGridLayout()
        tools.setHorizontalSpacing(SPACE["md"])
        tools.setVerticalSpacing(SPACE["xs"])
        tools.setColumnMinimumWidth(0, ANALYSIS_SIZE["dialog_label_w"])
        tools.setColumnStretch(1, 1)
        root.addLayout(tools)
        self.tool_fields: dict[str, PathField] = {}
        self.tool_status: dict[str, QLabel] = {}
        self.tool_buttons: dict[str, QPushButton] = {}
        for index, name in enumerate(NGS_TOOLS):
            edit = PathField(tr("找不到"))
            edit.set_path(current.tool_overrides.get(name) or self._auto_tools.get(name, ""))
            edit.setCursorPosition(len(edit.text()))  # 路徑有意義的是結尾 (執行檔名)
            edit.textChanged.connect(lambda _t, n=name: self._update_tool_status(n))
            button = secondary_button(tr("選擇"))
            button.setFixedWidth(SIZE["browse_w"])
            button.clicked.connect(lambda _c=False, n=name: self._browse_tool(n))
            status = label("", "small")
            self.tool_fields[name] = edit
            self.tool_status[name] = status
            self.tool_buttons[name] = button
            tools.addWidget(label(name.capitalize()), index * 2, 0)
            holder = QHBoxLayout()
            holder.setSpacing(SPACE["sm"])
            holder.addWidget(edit, 1)
            holder.addWidget(button)
            tools.addLayout(holder, index * 2, 1)
            tools.addWidget(status, index * 2 + 1, 1)
            self._update_tool_status(name)

        buttons = QHBoxLayout()
        buttons.setSpacing(SPACE["sm"])
        self.restore_button = secondary_button(tr("還原預設"))
        self.restore_button.setAutoDefault(False)
        self.restore_button.clicked.connect(self.restore_defaults)
        self.cancel_button = secondary_button(tr("取消"))
        self.cancel_button.setAutoDefault(False)
        self.cancel_button.clicked.connect(self.reject)
        self.ok_button = secondary_button(tr("確定"))
        self.ok_button.setDefault(True)
        self.ok_button.clicked.connect(self.accept)
        buttons.addWidget(self.restore_button)
        buttons.addStretch(1)
        buttons.addWidget(self.cancel_button)
        buttons.addWidget(self.ok_button)
        outer.addLayout(buttons)

        self.mode_combo.currentIndexChanged.connect(self._on_mode_changed)
        self.set_values(current)
        self._fit_height()

    def _fit_height(self) -> None:
        """表單全部放得下就不捲動; 超過螢幕可用高度 (比照主視窗取 screen_fraction_pct) 才捲動"""
        screen = self.screen()
        limit = (
            screen.availableGeometry().height() * SIZE["screen_fraction_pct"] // 100
            if screen is not None
            else 0
        )
        margins, spacing = self._outer.contentsMargins(), self._outer.spacing()
        fixed = margins.top() + margins.bottom() + spacing + self.ok_button.sizeHint().height()
        # 多留一點: 顯示後的排版可能比顯示前量到的高 1 px, 會讓捲軸為了 1 px 冒出來
        wanted = self._form.sizeHint().height() + 2 * SIZE["border"]
        room = limit - fixed if limit else wanted
        self._scroll.setMinimumHeight(min(wanted, room))
        if limit:
            self.setMaximumHeight(limit)
        self.adjustSize()

    # --- 建構輔助 ---

    def _primer_edit(self) -> QLineEdit:
        edit = QLineEdit()
        set_role(edit, "mono")  # 等寬字型由 QSS 指定 (widget 字型會被 app 樣式表蓋掉)
        return edit

    def _number_edit(self) -> QLineEdit:
        edit = QLineEdit()
        edit.setFixedWidth(ANALYSIS_SIZE["number_field_w"])
        return edit

    def _add_field(
        self,
        grid: QGridLayout,
        row: int,
        key: str,
        title: str,
        widget: QWidget,
        hint: str = "",
    ) -> int:
        grid.addWidget(label(title), row, 0)
        if hint:
            holder = QHBoxLayout()
            holder.setSpacing(SPACE["md"])
            holder.addWidget(widget)
            holder.addWidget(label(hint, "small"), 1)
            grid.addLayout(holder, row, 1)
        else:
            grid.addWidget(widget, row, 1)
        error = label("", "error", wrap=True)
        error.hide()
        self.errors[key] = error
        grid.addWidget(error, row + 1, 1)
        return row + 2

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
            self.tool_fields[name].setCursorPosition(len(self.tool_fields[name].text()))
            self._update_tool_status(name)
        self._clear_errors()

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
        self._clear_errors()

    def _apply_mode_lock(self) -> None:
        locked = self.primer_mode() == PRIMER_MIFISH
        for edit in (self.forward_edit, self.reverse_edit):
            edit.setReadOnly(locked)
            edit.setToolTip(tr("MiFish-U 的 Primer 固定, 要修改請選「自訂」") if locked else "")
        if locked:
            self.forward_edit.setText(self._defaults.forward_primer)
            self.reverse_edit.setText(self._defaults.reverse_primer)

    def tool_overrides(self) -> dict[str, str]:
        """手動指定的工具路徑 (與自動偵測相同或空白的不算)"""
        result: dict[str, str] = {}
        for name, edit in self.tool_fields.items():
            text = edit.path()
            if text and text != self._auto_tools.get(name, ""):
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

    def _clear_errors(self) -> None:
        for error in self.errors.values():
            error.setText("")
            error.hide()
        for edit in (self.forward_edit, self.reverse_edit, self.quality_edit, self.length_edit):
            set_prop(edit, "error", False)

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

    def _show_errors(self, problems: Mapping[str, str]) -> None:
        self._clear_errors()
        edits = {
            "forward": self.forward_edit,
            "reverse": self.reverse_edit,
            "quality": self.quality_edit,
            "length": self.length_edit,
        }
        for key, message in problems.items():
            self.errors[key].setText(message)
            self.errors[key].show()
            set_prop(edits[key], "error", True)
        first = next(iter(problems))
        edits[first].setFocus()
        self._fit_height()

    def accept(self) -> None:
        """確定: 驗證通過才關閉; 錯誤顯示在欄位下方"""
        problems = self.validate()
        if problems:
            self._show_errors(problems)
            return
        super().accept()

    # --- 工具 ---

    def _update_tool_status(self, name: str) -> None:
        state = tool_state(self.tool_fields[name].path(), self._auto_tools.get(name, ""))
        text = {
            TOOL_AUTO: tr("自動偵測"),
            TOOL_MANUAL: tr("手動指定"),
            TOOL_MISSING: tr("找不到"),
        }[state]
        status = self.tool_status[name]
        status.setText(text)
        set_role(status, "error" if state == TOOL_MISSING else "small")
        # 「自動偵測」是正常狀態, 不佔一行: 改放在路徑欄的 tooltip; 只有手動指定與找不到才顯示狀態列
        path = self.tool_fields[name].path()
        status.setVisible(state != TOOL_AUTO)
        self.tool_fields[name].setToolTip(
            tr("自動偵測: {path}", path=path) if state == TOOL_AUTO else path
        )

    def tool_status_text(self, name: str) -> str:
        return self.tool_status[name].text()

    def _browse_tool(self, name: str) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self, tr("選擇 {name} 執行檔", name=name.capitalize()), self.tool_fields[name].path()
        )
        if path:
            self.tool_fields[name].set_path(path)
            self.tool_fields[name].setCursorPosition(len(self.tool_fields[name].text()))
