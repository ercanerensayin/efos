"""EFOS-Ofis önbellekli yedek zaman çizgisi, 14 gün temizlik ve çökme kurtarma (B4).

- Yedek dosyaları yalnızca EFOS'un kendi ``.efos-yedek.*`` şablonuyla oluşturulur.
- Dizin bazlı mtime önbelleği sayesinde durum çubuğu her güncellemede klasör listelemez.
- Çökme kurtarma taslakları yalnızca ``%APPDATA%\\EFOS-Ofis\\Kurtarma`` altına yazılır;
  kullanıcının belge klasörüne kesinlikle dokunulmaz.
- UI bağımlılığı yoktur.
"""

from __future__ import annotations

import json
import os
import re
import shutil
import time
from dataclasses import dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple


DEFAULT_RETENTION_DAYS = 14
DEFAULT_AUTOSAVE_INTERVAL_MS = 180_000  # 3 dakika
DESKTOP_BACKUP_MAX_PER_FILE = 5
DESKTOP_BACKUP_COOLDOWN_SECONDS = 600  # 10 dakika

# Zaman damgalı EFOS yedeği: belge.docx.efos-yedek.20261219-235501[.2]
_TIMESTAMPED_BACKUP_RE = re.compile(r"^(.+)\.efos-yedek\.(\d{8}-\d{6})(?:\.(\d+))?$")
# Eski tekil EFOS yedeği: belge.efos-yedek.docx veya belge.efos-yedek
_LEGACY_BACKUP_RE = re.compile(r"^(.+)\.efos-yedek(\.[^.\\/]+)?$", re.IGNORECASE)

_RECOVERY_META_PREFIX = "efos-kurtarma-"
_RECOVERY_META_SUFFIX = ".meta.json"
_RECOVERY_DRAFT_MARKER = ".efos-kurtarma."


def is_efos_backup_filename(filename: str) -> bool:
    """Yalnızca EFOS'un ürettiği .efos-yedek.* dosya adlarını True döndürür."""
    if not filename:
        return False
    return bool(_TIMESTAMPED_BACKUP_RE.match(filename) or _LEGACY_BACKUP_RE.match(filename))


def backup_target_basename(filename: str) -> Optional[str]:
    """Bir EFOS yedek dosyasının ait olduğu asıl belgenin taban adını döndürür."""
    m = _TIMESTAMPED_BACKUP_RE.match(filename)
    if m:
        return m.group(1)
    m = _LEGACY_BACKUP_RE.match(filename)
    if m:
        return f"{m.group(1)}{m.group(2) or ''}"
    return None


def is_efos_recovery_filename(filename: str) -> bool:
    """Yalnızca EFOS'un Kurtarma klasöründe ürettiği taslak/meta dosyalarını tanır."""
    if not filename:
        return False
    if filename.startswith(_RECOVERY_META_PREFIX) and filename.endswith(_RECOVERY_META_SUFFIX):
        return True
    return _RECOVERY_DRAFT_MARKER in filename


@dataclass
class BackupEntry:
    path: str
    target_name: str
    created_ts: float
    created_label: str
    size_bytes: int


class BackupManager:
    """Dizin mtime önbellekli EFOS yedek yönetimi, geri yükleme ve 14 gün temizlik."""

    def __init__(self) -> None:
        # dir_key -> (mtime_ns, {normcase(target_base): [BackupEntry, ...]})
        self._dir_cache: Dict[str, Tuple[int, Dict[str, List[BackupEntry]]]] = {}
        self.scan_count: int = 0  # testlerde önbellek isabetini doğrulamak için sayaç

    @staticmethod
    def _dir_key(path: str) -> str:
        return os.path.normcase(os.path.abspath(path))

    def invalidate(self, filepath_or_dir: Optional[str] = None) -> None:
        if filepath_or_dir is None:
            self._dir_cache.clear()
            return
        abs_p = os.path.abspath(filepath_or_dir)
        d = abs_p if os.path.isdir(abs_p) else os.path.dirname(abs_p)
        if d:
            self._dir_cache.pop(self._dir_key(d), None)

    def _scan_dir_cached(
        self, parent_dir: str, *, force: bool = False
    ) -> Tuple[Dict[str, List[BackupEntry]], int]:
        if not parent_dir or not os.path.isdir(parent_dir):
            return {}, 0
        key = self._dir_key(parent_dir)
        try:
            st_dir = os.stat(parent_dir)
        except OSError:
            return {}, 0
        mtime_ns = st_dir.st_mtime_ns
        if not force:
            cached = self._dir_cache.get(key)
            if cached is not None and cached[0] == mtime_ns:
                return cached[1], mtime_ns

        self.scan_count += 1
        grouped: Dict[str, List[BackupEntry]] = {}
        try:
            names = os.listdir(parent_dir)
        except OSError:
            return {}, mtime_ns

        for fn in names:
            target_base = backup_target_basename(fn)
            if not target_base:
                continue
            full = os.path.join(parent_dir, fn)
            if not os.path.isfile(full):
                continue
            try:
                st = os.stat(full)
            except OSError:
                continue
            entry = BackupEntry(
                path=os.path.abspath(full),
                target_name=target_base,
                created_ts=st.st_mtime,
                created_label=datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
                size_bytes=st.st_size,
            )
            grouped.setdefault(os.path.normcase(target_base), []).append(entry)

        for entries in grouped.values():
            entries.sort(key=lambda e: (e.created_ts, e.path), reverse=True)

        self._dir_cache[key] = (mtime_ns, grouped)
        return grouped, mtime_ns

    def list_backups(self, filepath: Optional[str]) -> List[BackupEntry]:
        if not filepath:
            return []
        abs_fp = os.path.abspath(filepath)
        parent = os.path.dirname(abs_fp)
        base = os.path.normcase(os.path.basename(abs_fp))
        grouped, mtime_ns = self._scan_dir_cached(parent)
        found = grouped.get(base)
        # Windows NTFS dizin mtime'ı ~15.6 ms'lik kaba adımlarla güncellenir:
        # dizin son 100 ms içinde değiştiyse ve henüz yedek görünmüyorsa aynı tick'te
        # dışarıdan eklenen yedeği kaçırmamak için bir kez taze tara (racy-clean kuralı).
        if not found and mtime_ns and abs(time.time_ns() - mtime_ns) < 100_000_000:
            grouped, _ = self._scan_dir_cached(parent, force=True)
            found = grouped.get(base)
        return list(found or ())

    def has_backup_for(self, filepath: Optional[str]) -> bool:
        return bool(self.list_backups(filepath))

    def backup_count(self, filepath: Optional[str]) -> int:
        return len(self.list_backups(filepath))

    def create_backup(
        self,
        filepath: str,
        *,
        min_interval_seconds: Optional[float] = None,
        max_per_file: Optional[int] = None,
        now: Optional[float] = None,
    ) -> Optional[BackupEntry]:
        """Var olan dosyanın üzerine yazmadan önce zaman damgalı EFOS yedeği alır.

        Masaüstü kayıtları için ``min_interval_seconds`` (örn. 600 sn) ve
        ``max_per_file`` (örn. 5) verilebilir; MCP yazmaları bu sınırlardan muaftır.
        """
        if not filepath or not os.path.isfile(filepath):
            return None
        abs_fp = os.path.abspath(filepath)
        parent = os.path.dirname(abs_fp)
        ref_now = now if now is not None else time.time()

        if min_interval_seconds is not None and min_interval_seconds > 0:
            existing = self.list_backups(abs_fp)
            if existing and (ref_now - existing[0].created_ts) < min_interval_seconds:
                return None

        stamp = datetime.fromtimestamp(ref_now).strftime("%Y%m%d-%H%M%S")
        candidate = f"{abs_fp}.efos-yedek.{stamp}"
        counter = 2
        while os.path.exists(candidate):
            candidate = f"{abs_fp}.efos-yedek.{stamp}.{counter}"
            counter += 1
        shutil.copy2(abs_fp, candidate)
        # Yedeğin zaman damgası yedeğin alındığı anı göstersin (soğuma ve sıra doğrulaması için)
        try:
            os.utime(candidate, (ref_now, ref_now))
        except OSError:
            pass
        self.invalidate(parent)

        if max_per_file is not None and max_per_file > 0:
            all_for_file = self.list_backups(abs_fp)
            removed_any = False
            for old_entry in all_for_file[max_per_file:]:
                if is_efos_backup_filename(os.path.basename(old_entry.path)) and os.path.isfile(old_entry.path):
                    try:
                        os.remove(old_entry.path)
                        removed_any = True
                    except OSError:
                        pass
            if removed_any:
                self.invalidate(parent)

        st = os.stat(candidate)
        return BackupEntry(
            path=os.path.abspath(candidate),
            target_name=os.path.basename(abs_fp),
            created_ts=st.st_mtime,
            created_label=datetime.fromtimestamp(st.st_mtime).strftime("%Y-%m-%d %H:%M:%S"),
            size_bytes=st.st_size,
        )

    def restore_backup(
        self, target_path: str, backup_path: str
    ) -> Tuple[str, Optional[str]]:
        """Seçili yedeği atomik biçimde geri yükler; mevcut durumu önce yedekler."""
        if not backup_path or not os.path.isfile(backup_path):
            raise FileNotFoundError(f"Yedek dosyası bulunamadı: {backup_path}")
        if not is_efos_backup_filename(os.path.basename(backup_path)):
            raise ValueError("Yalnızca EFOS-Ofis yedek dosyalarından geri yükleme yapılabilir.")

        abs_target = os.path.abspath(target_path)
        parent = os.path.dirname(abs_target)
        if parent:
            os.makedirs(parent, exist_ok=True)

        safety = self.create_backup(abs_target) if os.path.isfile(abs_target) else None
        tmp = f"{abs_target}.efos-restore-tmp"
        try:
            shutil.copy2(backup_path, tmp)
            os.replace(tmp, abs_target)
        finally:
            if os.path.exists(tmp):
                try:
                    os.remove(tmp)
                except OSError:
                    pass
        self.invalidate(parent)
        return abs_target, (safety.path if safety else None)

    def cleanup_expired_backups(
        self,
        directories: Iterable[str],
        *,
        recovery_dir: Optional[str] = None,
        max_age_days: int = DEFAULT_RETENTION_DAYS,
        now: Optional[float] = None,
    ) -> Dict[str, Any]:
        """Saklama süresini (varsayılan 14 gün) aşan YALNIZCA EFOS yedek/kurtarma dosyalarını siler."""
        cutoff = (now if now is not None else time.time()) - (max(0, int(max_age_days)) * 86400.0)
        return self._cleanup_impl(directories, recovery_dir=recovery_dir, cutoff_ts=cutoff)

    def cleanup_all_backups(
        self,
        directories: Iterable[str],
        *,
        recovery_dir: Optional[str] = None,
    ) -> Dict[str, Any]:
        """Onay sonrası izlenen klasörlerdeki YALNIZCA EFOS yedek/kurtarma dosyalarını siler."""
        return self._cleanup_impl(directories, recovery_dir=recovery_dir, cutoff_ts=None)

    def _cleanup_impl(
        self,
        directories: Iterable[str],
        *,
        recovery_dir: Optional[str],
        cutoff_ts: Optional[float],
    ) -> Dict[str, Any]:
        deleted_paths: List[str] = []
        freed_bytes = 0
        seen_dirs = set()

        for raw_dir in directories:
            if not raw_dir:
                continue
            abs_d = os.path.abspath(raw_dir)
            dk = self._dir_key(abs_d)
            if dk in seen_dirs or not os.path.isdir(abs_d):
                continue
            seen_dirs.add(dk)
            removed_any = False
            try:
                names = os.listdir(abs_d)
            except OSError:
                continue
            for fn in names:
                if not is_efos_backup_filename(fn):
                    continue
                full = os.path.join(abs_d, fn)
                if not os.path.isfile(full):
                    continue
                try:
                    st = os.stat(full)
                    if cutoff_ts is not None and st.st_mtime >= cutoff_ts:
                        continue
                    os.remove(full)
                    deleted_paths.append(os.path.abspath(full))
                    freed_bytes += st.st_size
                    removed_any = True
                except OSError:
                    continue
            if removed_any:
                self.invalidate(abs_d)

        if recovery_dir and os.path.isdir(recovery_dir):
            abs_rec = os.path.abspath(recovery_dir)
            try:
                names = os.listdir(abs_rec)
            except OSError:
                names = []
            for fn in names:
                if not is_efos_recovery_filename(fn):
                    continue
                full = os.path.join(abs_rec, fn)
                if not os.path.isfile(full):
                    continue
                try:
                    st = os.stat(full)
                    if cutoff_ts is not None and st.st_mtime >= cutoff_ts:
                        continue
                    os.remove(full)
                    deleted_paths.append(os.path.abspath(full))
                    freed_bytes += st.st_size
                except OSError:
                    continue

        return {
            "deleted_count": len(deleted_paths),
            "freed_bytes": freed_bytes,
            "deleted_paths": deleted_paths,
        }


@dataclass
class RecoveryDraft:
    slot_id: str
    kind: str  # "doc", "sheet", "slide", "notes"
    title: str
    original_path: Optional[str]
    draft_path: str
    updated_at: str
    meta_path: str


class RecoveryManager:
    """Çökme kurtarma taslaklarını %APPDATA%\\EFOS-Ofis\\Kurtarma altında yönetir."""

    def __init__(self, state_dir: str) -> None:
        self.state_dir = os.path.abspath(state_dir)
        self.recovery_dir = os.path.join(self.state_dir, "Kurtarma")

    def ensure_dir(self) -> str:
        os.makedirs(self.recovery_dir, exist_ok=True)
        return self.recovery_dir

    def _safe_slot(self, slot_id: str) -> str:
        cleaned = re.sub(r"[^A-Za-z0-9_-]", "", str(slot_id or ""))
        return cleaned or "slot"

    def draft_path_for(self, slot_id: str, ext: str) -> str:
        self.ensure_dir()
        safe = self._safe_slot(slot_id)
        ext_norm = ext if ext.startswith(".") else f".{ext}"
        return os.path.join(self.recovery_dir, f"{safe}{_RECOVERY_DRAFT_MARKER}{ext_norm.lstrip('.')}")

    def meta_path_for(self, slot_id: str) -> str:
        self.ensure_dir()
        safe = self._safe_slot(slot_id)
        return os.path.join(self.recovery_dir, f"{_RECOVERY_META_PREFIX}{safe}{_RECOVERY_META_SUFFIX}")

    def write_meta(
        self,
        slot_id: str,
        *,
        kind: str,
        title: str,
        original_path: Optional[str],
        draft_path: str,
    ) -> RecoveryDraft:
        """Taslak üstverisini atomik olarak yazar (belge metni/hücre değeri içermez)."""
        self.ensure_dir()
        meta_path = self.meta_path_for(slot_id)
        now_label = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        payload = {
            "slot_id": self._safe_slot(slot_id),
            "kind": kind,
            "title": os.path.basename(title) if title else "Adsız",
            "original_path": os.path.abspath(original_path) if original_path else None,
            "draft_path": os.path.abspath(draft_path),
            "updated_at": now_label,
            "pid": os.getpid(),
        }
        tmp = meta_path + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
        os.replace(tmp, meta_path)
        return RecoveryDraft(
            slot_id=payload["slot_id"],
            kind=payload["kind"],
            title=payload["title"],
            original_path=payload["original_path"],
            draft_path=payload["draft_path"],
            updated_at=now_label,
            meta_path=meta_path,
        )

    def clear_slot(self, slot_id: str) -> None:
        """Başarılı kayıt veya normal sekme kapanışında o sekmenin kurtarma taslağını siler."""
        if not os.path.isdir(self.recovery_dir):
            return
        safe = self._safe_slot(slot_id)
        meta_name = f"{_RECOVERY_META_PREFIX}{safe}{_RECOVERY_META_SUFFIX}"
        draft_prefix = f"{safe}{_RECOVERY_DRAFT_MARKER}"
        try:
            names = os.listdir(self.recovery_dir)
        except OSError:
            return
        for fn in names:
            if fn == meta_name or fn.startswith(draft_prefix):
                full = os.path.join(self.recovery_dir, fn)
                if os.path.isfile(full):
                    try:
                        os.remove(full)
                    except OSError:
                        pass

    def clear_all(self) -> int:
        """Normal kapanışta veya kullanıcı yoksaydığında tüm EFOS kurtarma taslaklarını siler."""
        if not os.path.isdir(self.recovery_dir):
            return 0
        removed = 0
        try:
            names = os.listdir(self.recovery_dir)
        except OSError:
            return 0
        for fn in names:
            if not is_efos_recovery_filename(fn):
                continue
            full = os.path.join(self.recovery_dir, fn)
            if os.path.isfile(full):
                try:
                    os.remove(full)
                    removed += 1
                except OSError:
                    pass
        return removed

    def list_recoverable(self) -> List[RecoveryDraft]:
        """Önceki çökmeden kalan geçerli kurtarma taslaklarını döndürür."""
        if not os.path.isdir(self.recovery_dir):
            return []
        out: List[RecoveryDraft] = []
        try:
            names = os.listdir(self.recovery_dir)
        except OSError:
            return []
        for fn in names:
            if not (fn.startswith(_RECOVERY_META_PREFIX) and fn.endswith(_RECOVERY_META_SUFFIX)):
                continue
            meta_full = os.path.join(self.recovery_dir, fn)
            try:
                data = json.loads(Path(meta_full).read_text(encoding="utf-8"))
                if not isinstance(data, dict):
                    continue
                draft_path = str(data.get("draft_path") or "")
                if not draft_path or not os.path.isfile(draft_path):
                    continue
                out.append(
                    RecoveryDraft(
                        slot_id=str(data.get("slot_id") or ""),
                        kind=str(data.get("kind") or ""),
                        title=str(data.get("title") or os.path.basename(draft_path)),
                        original_path=data.get("original_path"),
                        draft_path=draft_path,
                        updated_at=str(data.get("updated_at") or ""),
                        meta_path=meta_full,
                    )
                )
            except Exception:
                continue
        out.sort(key=lambda d: d.updated_at, reverse=True)
        return out


_DEFAULT_MANAGER = BackupManager()


def default_backup_manager() -> BackupManager:
    return _DEFAULT_MANAGER
