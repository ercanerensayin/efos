"""EFOS-Ofis güven ve kurtarma pencereleri (B3 Ajan Günlüğü/Geri Alma + B4 Yedek Zaman Çizgisi & Çökme Kurtarma)."""

from __future__ import annotations

import os
from typing import Any, Callable, Dict, Iterable, List, Optional

from PyQt6.QtCore import Qt
from PyQt6.QtWidgets import (
    QAbstractItemView,
    QDialog,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core.agent_journal import AgentJournal, AgentLogEntry
from core.backup_manager import BackupEntry, BackupManager, DEFAULT_RETENTION_DAYS, RecoveryDraft


def _human_size(num_bytes: int) -> str:
    if num_bytes < 1024:
        return f"{num_bytes} B"
    if num_bytes < 1024 * 1024:
        return f"{num_bytes / 1024:.1f} KB"
    return f"{num_bytes / (1024 * 1024):.1f} MB"


def _format_counts(counts: Dict[str, int]) -> str:
    if not counts:
        return "—"
    return ", ".join(f"{k}={v}" for k, v in counts.items())


def confirm_and_undo_agent_action(
    parent: Optional[QWidget],
    journal: AgentJournal,
    *,
    entry: Optional[AgentLogEntry] = None,
    reload_callback: Optional[Callable[[str], None]] = None,
) -> Optional[Dict[str, Any]]:
    """Son ajan işlemini dosya/saat önizlemesi ve SHA-256 çakışma uyarısıyla geri alır (B3)."""
    target_entry = entry or journal.latest_undoable()
    if target_entry is None:
        QMessageBox.information(parent, "Ajan İşlemini Geri Al", "Geri alınacak bir ajan işlemi bulunamadı.")
        return None

    ts_display = target_entry.timestamp.replace("T", " ")
    action_desc = (
        "Önceki yedek kopyasına geri döndürülecek."
        if target_entry.existed_before
        else "Ajan tarafından yeni oluşturulan bu dosya güvenlik yedeği alınıp kaldırılacak."
    )
    reply = QMessageBox.question(
        parent,
        "Son Ajan İşlemini Geri Al",
        f"Aşağıdaki ajan işlemi geri alınacak:\n\n"
        f"• Dosya: {target_entry.target_name}\n"
        f"• Konum: {target_entry.target_path}\n"
        f"• Araç: {target_entry.tool}\n"
        f"• Dönülecek an: {ts_display} öncesi\n\n"
        f"{action_desc}\n\nDevam etmek istiyor musunuz?",
        QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.Cancel,
        QMessageBox.StandardButton.Cancel,
    )
    if reply != QMessageBox.StandardButton.Yes:
        return None

    res = journal.undo_last(entry_id=target_entry.id, force=False)
    if res.get("status") == "conflict":
        exp_short = (res.get("expected_sha256") or "")[:12]
        cur_short = (res.get("current_sha256") or "silinmiş")[:12]
        box = QMessageBox(parent)
        box.setIcon(QMessageBox.Icon.Warning)
        box.setWindowTitle("Elle Düzenleme Çakışması (SHA-256 Uyuşmazlığı)")
        box.setText(
            f"<b>{target_entry.target_name}</b> dosyası, ajan işleminden ({ts_display}) sonra "
            "elle değiştirilmiş görünüyor."
        )
        box.setInformativeText(
            f"Beklenen özet: {exp_short}…  |  Diskteki özet: {cur_short}…\n\n"
            "Zorla geri alırsanız mevcut dosya önce güvenlik yedeğine kopyalanır, ardından "
            "ajan öncesi sürüme dönülür. Elle yaptığınız değişiklikler bu dosyadan kalkar."
        )
        force_btn = box.addButton("Yine de Zorla Geri Al", QMessageBox.ButtonRole.DestructiveRole)
        box.addButton("İptal", QMessageBox.ButtonRole.RejectRole)
        box.setDefaultButton(box.buttons()[-1])
        box.exec()
        if box.clickedButton() is not force_btn:
            return res
        res = journal.undo_last(entry_id=target_entry.id, force=True)

    if res.get("status") == "undone":
        if reload_callback and res.get("target_path"):
            reload_callback(res["target_path"])
        QMessageBox.information(
            parent,
            "Geri Alma Tamamlandı",
            f"'{target_entry.target_name}' dosyası {ts_display} öncesi durumuna döndürüldü.",
        )
    else:
        QMessageBox.warning(
            parent,
            "Geri Alma Yapılamadı",
            str(res.get("message") or "İşlem geri alınamadı."),
        )
    return res


class AgentJournalDialog(QDialog):
    """MCP ajan işlem günlüğü ve güvenli geri alma penceresi (B3)."""

    def __init__(
        self,
        journal: AgentJournal,
        parent: Optional[QWidget] = None,
        *,
        reload_callback: Optional[Callable[[str], None]] = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Ajan İşlem Günlüğü (MCP)")
        self.resize(780, 440)
        self.journal = journal
        self.reload_callback = reload_callback
        self._entries: List[AgentLogEntry] = []

        lay = QVBoxLayout(self)
        lay.setSpacing(10)

        info = QLabel(
            "MCP araçlarının yaptığı son yazma ve geri alma işlemleri özet olarak listelenir "
            "(belge içeriği günlüğe yazılmaz)."
        )
        info.setObjectName("mutedLabel")
        info.setWordWrap(True)
        lay.addWidget(info)

        self.table = QTableWidget(0, 5)
        self.table.setHorizontalHeaderLabels(["Tarih / Saat", "Araç", "Dosya", "Özet", "Durum"])
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        hdr = self.table.horizontalHeader()
        hdr.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        hdr.setSectionResizeMode(3, QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(4, QHeaderView.ResizeMode.ResizeToContents)
        lay.addWidget(self.table, 1)

        btns = QHBoxLayout()
        self.undo_btn = QPushButton("Son İşlemi Geri Al…")
        self.undo_btn.setObjectName("primaryBtn")
        self.undo_btn.clicked.connect(self._on_undo_latest)
        btns.addWidget(self.undo_btn)

        refresh_btn = QPushButton("Yenile")
        refresh_btn.clicked.connect(self.refresh)
        btns.addWidget(refresh_btn)

        btns.addStretch(1)
        close_btn = QPushButton("Kapat")
        close_btn.clicked.connect(self.accept)
        btns.addWidget(close_btn)
        lay.addLayout(btns)

        self.refresh()

    def refresh(self) -> None:
        self._entries = self.journal.read_entries(limit=100)
        self.table.setRowCount(len(self._entries))
        for r, ent in enumerate(self._entries):
            if ent.kind == "undo":
                status = "Geri alma kaydı"
            elif ent.undone:
                status = "Geri alındı"
            else:
                status = "Geri alınabilir"
            vals = [
                ent.timestamp.replace("T", " "),
                ent.tool,
                ent.target_name,
                _format_counts(ent.counts),
                status,
            ]
            for c, txt in enumerate(vals):
                item = QTableWidgetItem(txt)
                if c == 2:
                    item.setToolTip(ent.target_path)
                self.table.setItem(r, c, item)
        self.undo_btn.setEnabled(self.journal.latest_undoable() is not None)

    def _on_undo_latest(self) -> None:
        confirm_and_undo_agent_action(self, self.journal, reload_callback=self.reload_callback)
        self.refresh()


class BackupTimelineDialog(QDialog):
    """Aktif belgenin yedek zaman çizelgesi, tek tıkla geri dönme ve temizlik (B4)."""

    def __init__(
        self,
        filepath: Optional[str],
        backups: BackupManager,
        tracked_dirs: Iterable[str],
        recovery_dir: str,
        parent: Optional[QWidget] = None,
        *,
        reload_callback: Optional[Callable[[str], None]] = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("Yedek Zaman Çizelgesi")
        self.resize(700, 420)
        self.filepath = filepath
        self.backups = backups
        self.tracked_dirs = list(tracked_dirs)
        self.recovery_dir = recovery_dir
        self.reload_callback = reload_callback
        self._entries: List[BackupEntry] = []

        lay = QVBoxLayout(self)
        lay.setSpacing(10)

        target_lbl = os.path.basename(filepath) if filepath else "(Kayıtlı belge seçili değil)"
        self.header_lbl = QLabel(f"Belge: {target_lbl}")
        self.header_lbl.setObjectName("sectionTitle")
        lay.addWidget(self.header_lbl)

        note = QLabel(
            "Bir yedeğe geri dönmeden önce mevcut belgeniz otomatik olarak ayrıca yedeklenir. "
            f"Otomatik temizlik yalnızca EFOS'un kendi .efos-yedek.* dosyalarını ({DEFAULT_RETENTION_DAYS} günden eski) siler."
        )
        note.setObjectName("mutedLabel")
        note.setWordWrap(True)
        lay.addWidget(note)

        self.table = QTableWidget(0, 3)
        self.table.setHorizontalHeaderLabels(["Tarih / Saat", "Boyut", "Yedek Dosyası"])
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        hdr = self.table.horizontalHeader()
        hdr.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        hdr.setSectionResizeMode(2, QHeaderView.ResizeMode.Stretch)
        lay.addWidget(self.table, 1)

        btns = QHBoxLayout()
        self.restore_btn = QPushButton("Seçili Yedeğe Geri Dön")
        self.restore_btn.setObjectName("primaryBtn")
        self.restore_btn.clicked.connect(self._on_restore)
        btns.addWidget(self.restore_btn)

        cleanup_old_btn = QPushButton(f"{DEFAULT_RETENTION_DAYS}+ Günlükleri Temizle")
        cleanup_old_btn.clicked.connect(self._on_cleanup_expired)
        btns.addWidget(cleanup_old_btn)

        cleanup_all_btn = QPushButton("Yedekleri Temizle…")
        cleanup_all_btn.clicked.connect(self._on_cleanup_all)
        btns.addWidget(cleanup_all_btn)

        btns.addStretch(1)
        close_btn = QPushButton("Kapat")
        close_btn.clicked.connect(self.accept)
        btns.addWidget(close_btn)
        lay.addLayout(btns)

        self.refresh()

    def refresh(self) -> None:
        self._entries = self.backups.list_backups(self.filepath) if self.filepath else []
        self.table.setRowCount(len(self._entries))
        for r, ent in enumerate(self._entries):
            self.table.setItem(r, 0, QTableWidgetItem(ent.created_label))
            self.table.setItem(r, 1, QTableWidgetItem(_human_size(ent.size_bytes)))
            name_item = QTableWidgetItem(os.path.basename(ent.path))
            name_item.setToolTip(ent.path)
            self.table.setItem(r, 2, name_item)
        if self._entries:
            self.table.selectRow(0)
        self.restore_btn.setEnabled(bool(self._entries) and bool(self.filepath))

    def _on_restore(self) -> None:
        row = self.table.currentRow()
        if not self.filepath or row < 0 or row >= len(self._entries):
            return
        ent = self._entries[row]
        reply = QMessageBox.question(
            self,
            "Yedekten Geri Dön",
            f"'{os.path.basename(self.filepath)}' dosyası şu yedeğe döndürülecek:\n\n"
            f"• Zaman: {ent.created_label}\n"
            f"• Yedek: {os.path.basename(ent.path)}\n\n"
            "Mevcut dosyanız önce otomatik olarak yedeklenecektir. Devam edilsin mi?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.Cancel,
            QMessageBox.StandardButton.Cancel,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return
        try:
            restored_path, _safety = self.backups.restore_backup(self.filepath, ent.path)
        except Exception as exc:
            QMessageBox.critical(self, "Geri Yükleme Hatası", str(exc))
            return
        if self.reload_callback:
            self.reload_callback(restored_path)
        self.refresh()
        QMessageBox.information(
            self,
            "Yedek Geri Yüklendi",
            f"Belge {ent.created_label} tarihli yedeğe döndürüldü.",
        )

    def _on_cleanup_expired(self) -> None:
        res = self.backups.cleanup_expired_backups(
            self.tracked_dirs,
            recovery_dir=self.recovery_dir,
            max_age_days=DEFAULT_RETENTION_DAYS,
        )
        self.refresh()
        QMessageBox.information(
            self,
            "Eski Yedek Temizliği",
            f"{DEFAULT_RETENTION_DAYS} günden eski {res['deleted_count']} EFOS yedek dosyası temizlendi "
            f"({_human_size(res['freed_bytes'])}).",
        )

    def _on_cleanup_all(self) -> None:
        reply = QMessageBox.question(
            self,
            "Yedekleri Temizle",
            "İzlenen klasörlerdeki tüm EFOS yedek dosyaları (.efos-yedek.*) kalıcı olarak silinecek.\n"
            "Asıl belgelerinize dokunulmaz.\n\nDevam etmek istiyor musunuz?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.Cancel,
            QMessageBox.StandardButton.Cancel,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return
        res = self.backups.cleanup_all_backups(self.tracked_dirs, recovery_dir=None)
        self.refresh()
        QMessageBox.information(
            self,
            "Yedekler Temizlendi",
            f"{res['deleted_count']} EFOS yedek dosyası kaldırıldı ({_human_size(res['freed_bytes'])}).",
        )


class CrashRecoveryDialog(QDialog):
    """Beklenmedik kapanıştan kalan kurtarma taslaklarını sunan pencere (B4)."""

    def __init__(self, drafts: List[RecoveryDraft], parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.setWindowTitle("Çökme Sonrası Kurtarma — EFOS-Ofis")
        self.resize(560, 340)
        self.drafts = list(drafts)
        self.selected_drafts: List[RecoveryDraft] = []

        lay = QVBoxLayout(self)
        lay.setSpacing(10)

        title = QLabel("Önceki oturum beklenmedik biçimde kapandı.")
        title.setObjectName("sectionTitle")
        lay.addWidget(title)

        sub = QLabel(
            "Aşağıdaki kaydedilmemiş taslaklar bulundu. Kurtarmak istediklerinizi seçin:"
        )
        sub.setObjectName("mutedLabel")
        sub.setWordWrap(True)
        lay.addWidget(sub)

        self.list_widget = QListWidget()
        for draft in self.drafts:
            orig = f"  —  {draft.original_path}" if draft.original_path else "  —  (Yeni belge)"
            item = QListWidgetItem(f"{draft.title}  ({draft.updated_at}){orig}")
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            item.setCheckState(Qt.CheckState.Checked)
            item.setData(Qt.ItemDataRole.UserRole, draft.slot_id)
            self.list_widget.addItem(item)
        lay.addWidget(self.list_widget, 1)

        btns = QHBoxLayout()
        discard_btn = QPushButton("Yoksay ve Temizle")
        discard_btn.clicked.connect(self.reject)
        btns.addWidget(discard_btn)
        btns.addStretch(1)
        recover_btn = QPushButton("Seçilenleri Kurtar")
        recover_btn.setObjectName("primaryBtn")
        recover_btn.clicked.connect(self._on_recover)
        btns.addWidget(recover_btn)
        lay.addLayout(btns)

    def _on_recover(self) -> None:
        chosen_ids = set()
        for i in range(self.list_widget.count()):
            it = self.list_widget.item(i)
            if it.checkState() == Qt.CheckState.Checked:
                chosen_ids.add(it.data(Qt.ItemDataRole.UserRole))
        self.selected_drafts = [d for d in self.drafts if d.slot_id in chosen_ids]
        self.accept()
