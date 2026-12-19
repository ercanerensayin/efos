"""EFOS-Ofis ajan işlem günlüğü ve SHA-256 doğrulamalı güvenli geri alma (B3).

Gizlilik ilkesi: Günlüğe belge içeriği, hücre değeri, paragraf metni veya
kişisel veri ASLA yazılmaz; yalnızca özet üstveri (tarih, araç, dosya yolu,
yedek yolu, SHA-256 ve sayısal sayaçlar) saklanır. UI bağımlılığı yoktur.
"""

from __future__ import annotations

import hashlib
import json
import os
import shutil
import tempfile
import uuid
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

from core.backup_manager import BackupManager, default_backup_manager
from core.workspace_store import default_app_data_dir


_FALLBACK_JOURNAL_CACHE: Optional[str] = None


def _can_write_dir(directory: str) -> bool:
    try:
        os.makedirs(directory, exist_ok=True)
        probe = os.path.join(directory, f".efos-probe-{os.getpid()}")
        with open(probe, "w", encoding="utf-8") as f:
            f.write("")
        os.remove(probe)
        return True
    except OSError:
        return False


def default_journal_path(state_dir: Optional[str] = None) -> str:
    global _FALLBACK_JOURNAL_CACHE
    env_override = os.environ.get("EFOS_AGENT_JOURNAL", "").strip()
    if env_override and state_dir is None:
        return os.path.abspath(env_override)
    if state_dir is not None:
        return os.path.join(os.path.abspath(state_dir), "agent_journal.jsonl")
    if _FALLBACK_JOURNAL_CACHE is not None:
        return _FALLBACK_JOURNAL_CACHE
    base = default_app_data_dir()
    if _can_write_dir(base):
        _FALLBACK_JOURNAL_CACHE = os.path.join(base, "agent_journal.jsonl")
    else:
        _FALLBACK_JOURNAL_CACHE = os.path.join(
            tempfile.gettempdir(), "EFOS-Ofis", "agent_journal.jsonl"
        )
    return _FALLBACK_JOURNAL_CACHE


def file_sha256(filepath: Optional[str]) -> Optional[str]:
    if not filepath or not os.path.isfile(filepath):
        return None
    h = hashlib.sha256()
    with open(filepath, "rb") as f:
        for chunk in iter(lambda: f.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()


def _sanitize_counts(counts: Optional[Dict[str, Any]]) -> Dict[str, int]:
    """Günlüğe yalnızca saf tamsayı sayaçların yazılmasını güvenceye alır."""
    safe: Dict[str, int] = {}
    if not isinstance(counts, dict):
        return safe
    for k, v in counts.items():
        if isinstance(v, bool):
            continue
        if isinstance(v, int):
            safe[str(k)] = v
    return safe


@dataclass
class AgentLogEntry:
    id: str
    timestamp: str
    kind: str  # "write" | "undo"
    tool: str
    target_path: str
    target_name: str
    existed_before: bool
    backup_path: Optional[str]
    pre_sha256: Optional[str]
    post_sha256: Optional[str]
    counts: Dict[str, int]
    undone: bool = False
    reverted_entry_id: Optional[str] = None

    @property
    def time_hhmm(self) -> str:
        # "2026-12-19T23:55:10" -> "23:55"
        if "T" in self.timestamp and len(self.timestamp) >= 16:
            return self.timestamp[11:16]
        return self.timestamp[-8:-3] if len(self.timestamp) >= 8 else self.timestamp

    def to_dict(self) -> Dict[str, Any]:
        return {
            "id": self.id,
            "timestamp": self.timestamp,
            "kind": self.kind,
            "tool": self.tool,
            "target_path": self.target_path,
            "target_name": self.target_name,
            "existed_before": self.existed_before,
            "backup_path": self.backup_path,
            "pre_sha256": self.pre_sha256,
            "post_sha256": self.post_sha256,
            "counts": dict(self.counts),
            "undone": self.undone,
            "reverted_entry_id": self.reverted_entry_id,
        }


class AgentJournal:
    """MCP yazma ve geri alma işlemlerinin gizlilik korumalı JSONL günlüğü."""

    def __init__(
        self,
        journal_path: Optional[str] = None,
        *,
        state_dir: Optional[str] = None,
        backup_manager: Optional[BackupManager] = None,
    ) -> None:
        self.journal_path = os.path.abspath(journal_path or default_journal_path(state_dir))
        self.backups = backup_manager or default_backup_manager()

    def _append_record(self, record: Dict[str, Any]) -> None:
        parent = os.path.dirname(self.journal_path)
        if parent:
            os.makedirs(parent, exist_ok=True)
        line = json.dumps(record, ensure_ascii=False, separators=(",", ":"))
        with open(self.journal_path, "a", encoding="utf-8") as f:
            f.write(line + "\n")

    def record_write(
        self,
        *,
        tool: str,
        target_path: str,
        existed_before: bool,
        backup_path: Optional[str] = None,
        pre_sha256: Optional[str] = None,
        post_sha256: Optional[str] = None,
        counts: Optional[Dict[str, Any]] = None,
    ) -> AgentLogEntry:
        """Bir MCP yazma işlemini belge içeriği olmadan günlüğe ekler."""
        abs_target = os.path.abspath(target_path) if target_path else ""
        if post_sha256 is None and abs_target and os.path.isfile(abs_target):
            post_sha256 = file_sha256(abs_target)
        entry = AgentLogEntry(
            id=uuid.uuid4().hex[:12],
            timestamp=datetime.now().strftime("%Y-%m-%dT%H:%M:%S"),
            kind="write",
            tool=str(tool),
            target_path=abs_target,
            target_name=os.path.basename(abs_target),
            existed_before=bool(existed_before),
            backup_path=os.path.abspath(backup_path) if backup_path else None,
            pre_sha256=pre_sha256,
            post_sha256=post_sha256,
            counts=_sanitize_counts(counts),
            undone=False,
            reverted_entry_id=None,
        )
        self._append_record(entry.to_dict())
        return entry

    def record_undo(
        self,
        *,
        reverted_entry: AgentLogEntry,
        safety_backup: Optional[str] = None,
    ) -> AgentLogEntry:
        entry = AgentLogEntry(
            id=uuid.uuid4().hex[:12],
            timestamp=datetime.now().strftime("%Y-%m-%dT%H:%M:%S"),
            kind="undo",
            tool="undo_last",
            target_path=reverted_entry.target_path,
            target_name=reverted_entry.target_name,
            existed_before=True,
            backup_path=os.path.abspath(safety_backup) if safety_backup else None,
            pre_sha256=None,
            post_sha256=file_sha256(reverted_entry.target_path),
            counts={},
            undone=False,
            reverted_entry_id=reverted_entry.id,
        )
        self._append_record(entry.to_dict())
        return entry

    def read_entries(self, limit: Optional[int] = None) -> List[AgentLogEntry]:
        """Günlük kayıtlarını en yeniden en eskiye döndürür (geri alınmış durumlar çözümlenir)."""
        if not os.path.isfile(self.journal_path):
            return []
        raw_entries: List[AgentLogEntry] = []
        reverted_ids = set()
        try:
            lines = Path(self.journal_path).read_text(encoding="utf-8", errors="replace").splitlines()
        except OSError:
            return []

        for ln in lines:
            s = ln.strip()
            if not s:
                continue
            try:
                d = json.loads(s)
                if not isinstance(d, dict):
                    continue
                ent = AgentLogEntry(
                    id=str(d.get("id") or ""),
                    timestamp=str(d.get("timestamp") or ""),
                    kind=str(d.get("kind") or "write"),
                    tool=str(d.get("tool") or ""),
                    target_path=str(d.get("target_path") or ""),
                    target_name=str(d.get("target_name") or os.path.basename(str(d.get("target_path") or ""))),
                    existed_before=bool(d.get("existed_before", False)),
                    backup_path=d.get("backup_path"),
                    pre_sha256=d.get("pre_sha256"),
                    post_sha256=d.get("post_sha256"),
                    counts=_sanitize_counts(d.get("counts")),
                    undone=bool(d.get("undone", False)),
                    reverted_entry_id=d.get("reverted_entry_id"),
                )
                if ent.kind == "undo" and ent.reverted_entry_id:
                    reverted_ids.add(ent.reverted_entry_id)
                raw_entries.append(ent)
            except Exception:
                continue

        for ent in raw_entries:
            if ent.id in reverted_ids:
                ent.undone = True

        raw_entries.reverse()
        if limit is not None and limit > 0:
            return raw_entries[:limit]
        return raw_entries

    def latest_undoable(self) -> Optional[AgentLogEntry]:
        """Geri alınabilir en son ajan yazma işlemini döndürür."""
        for ent in self.read_entries():
            if ent.kind != "write" or ent.undone:
                continue
            if not ent.target_path:
                continue
            # Dizin bazlı çoklu çıktı araçları (pdf_to_images, zip_extract) tekil dosya yedeğine sahip değil
            if os.path.isdir(ent.target_path):
                continue
            return ent
        return None

    def undo_last(
        self,
        *,
        entry_id: Optional[str] = None,
        force: bool = False,
    ) -> Dict[str, Any]:
        """Son ajan yazma işlemini SHA-256 çakışma denetimiyle güvenli biçimde geri alır."""
        target_entry: Optional[AgentLogEntry] = None
        if entry_id:
            for ent in self.read_entries():
                if ent.id == entry_id and ent.kind == "write":
                    target_entry = ent
                    break
            if target_entry is None:
                return {"status": "not_found", "message": f"Kayıt bulunamadı: {entry_id}"}
            if target_entry.undone:
                return {"status": "already_undone", "message": "Bu ajan işlemi daha önce geri alınmış."}
        else:
            target_entry = self.latest_undoable()
            if target_entry is None:
                return {"status": "noop", "message": "Geri alınacak ajan işlemi bulunamadı."}

        target_path = target_entry.target_path
        current_sha = file_sha256(target_path)

        # Elle düzenleme çakışma denetimi (SHA-256 uyuşmazlığı)
        if not force and target_entry.post_sha256 and current_sha != target_entry.post_sha256:
            return {
                "status": "conflict",
                "requires_force": True,
                "entry_id": target_entry.id,
                "tool": target_entry.tool,
                "target_path": target_path,
                "target_name": target_entry.target_name,
                "timestamp": target_entry.timestamp,
                "expected_sha256": target_entry.post_sha256,
                "current_sha256": current_sha,
                "message": (
                    f"'{target_entry.target_name}' dosyası ajan işleminden ({target_entry.timestamp}) "
                    "sonra elle değiştirilmiş görünüyor. Geri alma işlemini zorlamak için açık onay (force=True) gerekir."
                ),
            }

        safety_backup: Optional[str] = None
        if target_entry.existed_before:
            if not target_entry.backup_path or not os.path.isfile(target_entry.backup_path):
                return {
                    "status": "missing_backup",
                    "entry_id": target_entry.id,
                    "target_path": target_path,
                    "backup_path": target_entry.backup_path,
                    "message": "Önceki yedek dosyası diskte bulunamadığı için geri alma yapılamadı.",
                }
            # Mevcut dosyayı önce güvenlik yedeğine al, sonra atomik geri yükle
            if os.path.isfile(target_path):
                sb = self.backups.create_backup(target_path)
                safety_backup = sb.path if sb else None
            tmp = f"{target_path}.efos-undo-tmp"
            try:
                shutil.copy2(target_entry.backup_path, tmp)
                os.replace(tmp, target_path)
            finally:
                if os.path.exists(tmp):
                    try:
                        os.remove(tmp)
                    except OSError:
                        pass
            self.backups.invalidate(os.path.dirname(target_path))
            action_taken = "restored_backup"
        else:
            # Ajan yeni dosya oluşturmuştu: önce güvenlik yedeği alıp hedef dosyayı kaldır
            if os.path.isfile(target_path):
                sb = self.backups.create_backup(target_path)
                safety_backup = sb.path if sb else None
                os.remove(target_path)
                self.backups.invalidate(os.path.dirname(target_path))
            action_taken = "removed_created_file"

        undo_rec = self.record_undo(reverted_entry=target_entry, safety_backup=safety_backup)
        return {
            "status": "undone",
            "action": action_taken,
            "entry_id": target_entry.id,
            "undo_entry_id": undo_rec.id,
            "tool": target_entry.tool,
            "target_path": target_path,
            "target_name": target_entry.target_name,
            "reverted_timestamp": target_entry.timestamp,
            "restored_from": target_entry.backup_path,
            "safety_backup": safety_backup,
            "forced": bool(force),
        }
