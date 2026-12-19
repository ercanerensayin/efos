"""EFOS-Ofis Komut Paleti — Ctrl+K / Ctrl+Shift+P (B1).

Türkçe duyarlı arama ile tüm geçerli komutları tek yerden çalıştırır; Esc ile
önceki belge/hücre odağına kayıpsız geri döner.
"""

from __future__ import annotations

from typing import Optional

from PyQt6.QtCore import QEvent, Qt
from PyQt6.QtWidgets import (
    QApplication,
    QDialog,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QVBoxLayout,
    QWidget,
)

from ui.action_registry import ActionRegistry, ActionSpec
from ui import icons


class CommandPaletteDialog(QDialog):
    """Klavye odaklı hızlı komut paleti."""

    def __init__(
        self,
        registry: ActionRegistry,
        active_scope: str,
        parent: Optional[QWidget] = None,
    ) -> None:
        super().__init__(parent)
        self.registry = registry
        self.active_scope = active_scope
        self._previous_focus: Optional[QWidget] = QApplication.focusWidget()
        self._executed_action_id: Optional[str] = None

        self.setObjectName("commandPalette")
        self.setWindowTitle("Komut Paleti")
        self.setWindowFlags(
            Qt.WindowType.Dialog | Qt.WindowType.FramelessWindowHint
        )
        self.setModal(True)
        self.setMinimumWidth(540)
        self.resize(580, 400)

        root = QVBoxLayout(self)
        root.setContentsMargins(12, 12, 12, 10)
        root.setSpacing(8)

        self.search_input = QLineEdit()
        self.search_input.setObjectName("paletteSearch")
        self.search_input.setPlaceholderText(
            "Komut ara… (ör. kaydet, tema, tablo, şablon, pdf, yoğunluk)"
        )
        self.search_input.textChanged.connect(self._refresh_results)
        self.search_input.installEventFilter(self)
        root.addWidget(self.search_input)

        self.results_list = QListWidget()
        self.results_list.setObjectName("paletteList")
        self.results_list.setUniformItemSizes(False)
        self.results_list.itemActivated.connect(self._execute_current)
        self.results_list.itemClicked.connect(self._execute_current)
        root.addWidget(self.results_list, 1)

        footer = QHBoxLayout()
        footer.setContentsMargins(4, 0, 4, 0)
        self.hint_label = QLabel("↑↓ Gezin  ·  Enter Çalıştır  ·  Esc Kapat")
        self.hint_label.setObjectName("mutedLabel")
        footer.addWidget(self.hint_label)
        footer.addStretch(1)
        self.count_label = QLabel("")
        self.count_label.setObjectName("mutedLabel")
        footer.addWidget(self.count_label)
        root.addLayout(footer)

        self._refresh_results("")
        self._center_over_parent()

    def _center_over_parent(self) -> None:
        parent = self.parentWidget()
        if parent is None:
            return
        geo = parent.frameGeometry()
        x = geo.x() + (geo.width() - self.width()) // 2
        y = geo.y() + max(56, int(geo.height() * 0.14))
        self.move(x, y)

    def showEvent(self, event) -> None:
        super().showEvent(event)
        self.search_input.setFocus(Qt.FocusReason.PopupFocusReason)
        self.search_input.selectAll()

    def eventFilter(self, watched, event) -> bool:
        if watched is self.search_input and event.type() == QEvent.Type.KeyPress:
            key = event.key()
            if key == Qt.Key.Key_Down:
                self._move_selection(1)
                return True
            if key == Qt.Key.Key_Up:
                self._move_selection(-1)
                return True
            if key in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
                self._execute_current()
                return True
            if key == Qt.Key.Key_Escape:
                self.reject()
                return True
        return super().eventFilter(watched, event)

    def keyPressEvent(self, event) -> None:
        if event.key() == Qt.Key.Key_Escape:
            self.reject()
            return
        if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
            self._execute_current()
            return
        super().keyPressEvent(event)

    def _move_selection(self, delta: int) -> None:
        count = self.results_list.count()
        if count == 0:
            return
        cur = self.results_list.currentRow()
        nxt = (cur + delta) % count
        self.results_list.setCurrentRow(nxt)

    def _refresh_results(self, query: str) -> None:
        self.results_list.clear()
        matches = self.registry.search(query, self.active_scope, include_disabled=False)
        for spec in matches:
            self._add_action_row(spec)
        if matches:
            self.results_list.setCurrentRow(0)
        self.count_label.setText(f"{len(matches)} komut")

    def _add_action_row(self, spec: ActionSpec) -> None:
        item = QListWidgetItem()
        item.setData(Qt.ItemDataRole.UserRole, spec.id)

        row_widget = QWidget()
        row_layout = QHBoxLayout(row_widget)
        row_layout.setContentsMargins(10, 6, 10, 6)
        row_layout.setSpacing(8)

        ico_lbl = QLabel()
        ico_lbl.setFixedWidth(18)
        if spec.icon_name:
            ico_lbl.setPixmap(icons.pixmap(spec.icon_name, 16))
        row_layout.addWidget(ico_lbl)

        cat_lbl = QLabel(spec.category)
        cat_lbl.setObjectName("mutedLabel")
        cat_lbl.setMinimumWidth(68)
        row_layout.addWidget(cat_lbl)

        title_lbl = QLabel(spec.title)
        title_lbl.setObjectName("paletteTitle")
        row_layout.addWidget(title_lbl, 1)

        if spec.shortcut:
            sc_lbl = QLabel(spec.shortcut)
            sc_lbl.setObjectName("shortcutBadge")
            row_layout.addWidget(sc_lbl)

        row_widget.ensurePolished()
        min_h = row_widget.fontMetrics().height() + 18
        hint = row_widget.sizeHint()
        hint.setHeight(max(hint.height(), min_h, 34))
        item.setSizeHint(hint)
        self.results_list.addItem(item)
        self.results_list.setItemWidget(item, row_widget)

    def _restore_focus(self) -> None:
        if self._previous_focus is None:
            return
        try:
            if self._previous_focus.isVisible():
                self._previous_focus.setFocus(Qt.FocusReason.OtherFocusReason)
        except RuntimeError:
            pass

    def reject(self) -> None:
        super().reject()
        self._restore_focus()

    def _execute_current(self, _item=None) -> None:
        item = self.results_list.currentItem()
        if item is None:
            return
        action_id = item.data(Qt.ItemDataRole.UserRole)
        if not action_id:
            return
        self._executed_action_id = action_id
        self.accept()
        self._restore_focus()
        self.registry.trigger(action_id, active_scope=self.active_scope)

    @property
    def executed_action_id(self) -> Optional[str]:
        return self._executed_action_id
