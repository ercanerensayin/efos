"""EFOS-Ofis çalışma alanı durumu: son dosyalar, sabitleme, oturum ve tercihler (B2).

Veriler saf JSON olarak kullanıcı uygulama dizininde atomik yazma ile saklanır;
bozuk JSON dosyası uygulamayı çökertmez.
"""

from __future__ import annotations

import json
import os
from dataclasses import asdict, dataclass
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from core.text_tr import tr_matches


def default_app_data_dir() -> str:
    """Kullanıcıya özel EFOS-Ofis veri klasörünü döndürür."""
    appdata = os.environ.get("APPDATA")
    if appdata:
        return os.path.join(appdata, "EFOS-Ofis")
    return os.path.join(str(Path.home()), ".config", "EFOS-Ofis")


def _norm_key(path: str) -> str:
    return os.path.normcase(os.path.abspath(path))


def detect_file_kind(filepath: str) -> str:
    ext = os.path.splitext(filepath)[1].lower()
    if ext == ".docx":
        return "doc"
    if ext in (".xlsx", ".xlsm", ".csv"):
        return "sheet"
    if ext == ".pptx":
        return "slide"
    if ext == ".pdf":
        return "pdf"
    if ext in (".md", ".txt"):
        return "notes"
    return "other"


def has_backup_for(filepath: Optional[str]) -> bool:
    """Belirtilen dosya için yanında .efos-yedek.* kopyası olup olmadığını denetler."""
    if not filepath:
        return False
    parent = os.path.dirname(os.path.abspath(filepath))
    base = os.path.basename(filepath)
    if not parent or not os.path.isdir(parent):
        return False
    prefix = f"{base}.efos-yedek."
    try:
        for name in os.listdir(parent):
            if name.startswith(prefix):
                return True
    except OSError:
        return False
    return False


@dataclass
class RecentFileEntry:
    path: str
    name: str
    kind: str
    last_opened: str
    pinned: bool = False

    def exists(self) -> bool:
        return os.path.isfile(self.path)


class WorkspaceStore:
    """Son dosyalar, sabitlenenler, oturum geri yükleme ve görünüm tercihleri."""

    MAX_RECENT = 25

    def __init__(self, state_dir: Optional[str] = None) -> None:
        self.state_dir = os.path.abspath(state_dir or default_app_data_dir())
        self.state_file = os.path.join(self.state_dir, "workspace_state.json")
        self._data: Dict[str, Any] = self._default_state()
        self.load()

    def _default_state(self) -> Dict[str, Any]:
        return {
            "version": 1,
            "recent_files": [],
            "session_restore_enabled": True,
            "last_session_files": [],
            "dark_mode": False,
            "density": "comfortable",
            "template_dir": os.path.join(self.state_dir, "Sablonlar"),
        }

    def load(self) -> None:
        self._data = self._default_state()
        if not os.path.isfile(self.state_file):
            return
        try:
            raw = json.loads(Path(self.state_file).read_text(encoding="utf-8"))
            if not isinstance(raw, dict):
                return
            for key in (
                "session_restore_enabled",
                "dark_mode",
                "density",
                "template_dir",
            ):
                if key in raw:
                    self._data[key] = raw[key]
            if self._data["density"] not in ("comfortable", "compact"):
                self._data["density"] = "comfortable"
            if isinstance(raw.get("last_session_files"), list):
                self._data["last_session_files"] = [
                    str(p) for p in raw["last_session_files"] if isinstance(p, str) and p.strip()
                ]
            if isinstance(raw.get("recent_files"), list):
                cleaned = []
                seen = set()
                for item in raw["recent_files"]:
                    if not isinstance(item, dict) or not item.get("path"):
                        continue
                    abs_p = os.path.abspath(str(item["path"]))
                    k = _norm_key(abs_p)
                    if k in seen:
                        continue
                    seen.add(k)
                    cleaned.append(
                        {
                            "path": abs_p,
                            "name": str(item.get("name") or os.path.basename(abs_p)),
                            "kind": str(item.get("kind") or detect_file_kind(abs_p)),
                            "last_opened": str(item.get("last_opened") or ""),
                            "pinned": bool(item.get("pinned", False)),
                        }
                    )
                self._data["recent_files"] = cleaned
        except Exception:
            # Bozuk durum dosyası uygulamayı çökertmez
            self._data = self._default_state()

    def save(self) -> None:
        os.makedirs(self.state_dir, exist_ok=True)
        tmp = self.state_file + ".tmp"
        payload = json.dumps(self._data, ensure_ascii=False, indent=2)
        with open(tmp, "w", encoding="utf-8") as f:
            f.write(payload)
        os.replace(tmp, self.state_file)

    # ---- Tercihler ----

    @property
    def dark_mode(self) -> bool:
        return bool(self._data.get("dark_mode", False))

    @dark_mode.setter
    def dark_mode(self, value: bool) -> None:
        self._data["dark_mode"] = bool(value)
        self.save()

    @property
    def density(self) -> str:
        val = str(self._data.get("density", "comfortable"))
        return val if val in ("comfortable", "compact") else "comfortable"

    @density.setter
    def density(self, value: str) -> None:
        if value in ("comfortable", "compact"):
            self._data["density"] = value
            self.save()

    @property
    def session_restore_enabled(self) -> bool:
        return bool(self._data.get("session_restore_enabled", True))

    @session_restore_enabled.setter
    def session_restore_enabled(self, value: bool) -> None:
        self._data["session_restore_enabled"] = bool(value)
        self.save()

    @property
    def template_dir(self) -> str:
        return str(self._data.get("template_dir") or os.path.join(self.state_dir, "Sablonlar"))

    @template_dir.setter
    def template_dir(self, path: str) -> None:
        if path and path.strip():
            self._data["template_dir"] = os.path.abspath(path.strip())
            self.save()

    # ---- Son Dosyalar & Sabitleme ----

    def record_recent(self, filepath: str) -> RecentFileEntry:
        abs_p = os.path.abspath(filepath)
        key = _norm_key(abs_p)
        existing_pinned = False
        kept = []
        for item in self._data["recent_files"]:
            if _norm_key(item["path"]) == key:
                existing_pinned = bool(item.get("pinned", False))
            else:
                kept.append(item)

        now = datetime.now().strftime("%Y-%m-%d %H:%M")
        entry = RecentFileEntry(
            path=abs_p,
            name=os.path.basename(abs_p),
            kind=detect_file_kind(abs_p),
            last_opened=now,
            pinned=existing_pinned,
        )
        kept.insert(0, asdict(entry))

        # Sabitlenenler korunur, sabitlenmeyenler MAX_RECENT sınırına kırpılır
        pinned_items = [i for i in kept if i.get("pinned")]
        unpinned_items = [i for i in kept if not i.get("pinned")]
        max_unpinned = max(0, self.MAX_RECENT - len(pinned_items))
        self._data["recent_files"] = pinned_items + unpinned_items[:max_unpinned]
        self.save()
        return entry

    def toggle_pin(self, filepath: str) -> bool:
        key = _norm_key(filepath)
        new_state = False
        for item in self._data["recent_files"]:
            if _norm_key(item["path"]) == key:
                new_state = not bool(item.get("pinned", False))
                item["pinned"] = new_state
                break
        self.save()
        return new_state

    def remove_recent(self, filepath: str) -> bool:
        key = _norm_key(filepath)
        before = len(self._data["recent_files"])
        self._data["recent_files"] = [
            i for i in self._data["recent_files"] if _norm_key(i["path"]) != key
        ]
        changed = len(self._data["recent_files"]) != before
        if changed:
            self.save()
        return changed

    def get_recent_files(self, query: str = "") -> List[RecentFileEntry]:
        entries = [
            RecentFileEntry(
                path=item["path"],
                name=item["name"],
                kind=item["kind"],
                last_opened=item.get("last_opened", ""),
                pinned=bool(item.get("pinned", False)),
            )
            for item in self._data["recent_files"]
        ]
        entries.sort(key=lambda e: (0 if e.pinned else 1, e.last_opened), reverse=False)
        # Pinned üstte, her grup içinde en yeni (last_opened azalan) üstte
        pinned = sorted(
            [e for e in entries if e.pinned],
            key=lambda e: e.last_opened,
            reverse=True,
        )
        regular = sorted(
            [e for e in entries if not e.pinned],
            key=lambda e: e.last_opened,
            reverse=True,
        )
        ordered = pinned + regular
        q = query.strip()
        if not q:
            return ordered
        return [e for e in ordered if tr_matches(q, f"{e.name} {e.path}")]

    # ---- Oturum Geri Yükleme ----

    def save_session(self, filepaths: List[str]) -> None:
        unique: List[str] = []
        seen = set()
        for p in filepaths:
            if not p:
                continue
            abs_p = os.path.abspath(p)
            k = _norm_key(abs_p)
            if k not in seen:
                seen.add(k)
                unique.append(abs_p)
        self._data["last_session_files"] = unique
        self.save()

    def get_restorable_session(self) -> Tuple[List[str], List[str]]:
        """Oturum geri yükleme açıksa (mevcut_dosyalar, eksik_dosyalar) döndürür."""
        if not self.session_restore_enabled:
            return [], []
        existing: List[str] = []
        missing: List[str] = []
        for p in self._data.get("last_session_files", []):
            if os.path.isfile(p):
                existing.append(p)
            else:
                missing.append(p)
        return existing, missing
