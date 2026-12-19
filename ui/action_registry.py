"""EFOS-Ofis merkezi eylem kayıt defteri (B1).

Menü çubuğu, araç çubuğu ve Ctrl+K komut paleti aynı ActionRegistry üzerinden
çalışır; tek kaynak ilkesiyle eylem çakışması ve tekrarlı kod önlenir.
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Any, Callable, Dict, List, Optional, Sequence, Tuple

from core.text_tr import tr_ascii_fold, tr_fold, tr_matches

__all__ = [
    "ActionSpec",
    "ActionRegistry",
    "iter_scope_names",
    "tr_fold",
    "tr_ascii_fold",
    "tr_matches",
]


@dataclass
class ActionSpec:
    id: str
    title: str
    category: str
    handler: Callable[[], Any]
    shortcut: str = ""
    icon_name: str = ""
    scopes: Tuple[str, ...] = ("global",)
    keywords: Tuple[str, ...] = ()
    is_enabled: Optional[Callable[[], bool]] = None
    tooltip: str = ""

    def applies_to(self, active_scope: str) -> bool:
        return "global" in self.scopes or active_scope in self.scopes

    def enabled_for(self, active_scope: str) -> bool:
        if not self.applies_to(active_scope):
            return False
        if self.is_enabled is not None:
            try:
                return bool(self.is_enabled())
            except Exception:
                return False
        return True

    def searchable_blob(self) -> str:
        parts = [self.title, self.category, self.shortcut, *self.keywords]
        return " ".join(p for p in parts if p)


class ActionRegistry:
    """Tüm masaüstü komutlarının tek kaynaklı kayıt defteri."""

    MAX_RECENT = 5

    def __init__(self) -> None:
        self._actions: Dict[str, ActionSpec] = {}
        self._order: List[str] = []
        self._recent_ids: List[str] = []
        self._qactions: Dict[str, List[Any]] = {}
        self._buttons: Dict[str, List[Any]] = {}

    def register(self, spec: ActionSpec) -> ActionSpec:
        if spec.id not in self._actions:
            self._order.append(spec.id)
        self._actions[spec.id] = spec
        return spec

    def get(self, action_id: str) -> Optional[ActionSpec]:
        return self._actions.get(action_id)

    def all_actions(self) -> List[ActionSpec]:
        return [self._actions[aid] for aid in self._order]

    @property
    def recent_ids(self) -> List[str]:
        return list(self._recent_ids)

    def available_actions(
        self, active_scope: str, include_disabled: bool = False
    ) -> List[ActionSpec]:
        out: List[ActionSpec] = []
        for spec in self.all_actions():
            if not spec.applies_to(active_scope):
                continue
            if include_disabled or spec.enabled_for(active_scope):
                out.append(spec)
        return out

    def search(
        self,
        query: str,
        active_scope: str,
        include_disabled: bool = False,
    ) -> List[ActionSpec]:
        """Aktif sekmeye uygun eylemleri Türkçe duyarlı arar ve puanlar."""
        candidates = self.available_actions(active_scope, include_disabled=include_disabled)
        q = query.strip()
        if not q:
            recent_rank = {aid: idx for idx, aid in enumerate(self._recent_ids)}
            return sorted(
                candidates,
                key=lambda s: (
                    0 if s.id in recent_rank else 1,
                    recent_rank.get(s.id, 999),
                    self._order.index(s.id),
                ),
            )

        q_tr = tr_fold(q)
        tokens = [tok for tok in q.split() if tok]
        scored: List[Tuple[int, int, ActionSpec]] = []

        for idx, spec in enumerate(candidates):
            blob = spec.searchable_blob()
            if not all(tr_matches(tok, blob) for tok in tokens):
                continue
            title_tr = tr_fold(spec.title)
            if title_tr == q_tr:
                rank = 0
            elif title_tr.startswith(q_tr):
                rank = 1
            elif q_tr in title_tr:
                rank = 2
            elif tr_matches(q, spec.title):
                rank = 3
            else:
                rank = 4
            if spec.id in self._recent_ids:
                rank = max(0, rank - 1)
            scored.append((rank, idx, spec))

        scored.sort(key=lambda item: (item[0], item[1]))
        return [spec for _, _, spec in scored]

    def trigger(self, action_id: str, active_scope: Optional[str] = None) -> bool:
        spec = self._actions.get(action_id)
        if spec is None:
            return False
        if active_scope is not None and not spec.enabled_for(active_scope):
            return False
        if active_scope is None and spec.is_enabled is not None and not spec.is_enabled():
            return False

        if action_id in self._recent_ids:
            self._recent_ids.remove(action_id)
        self._recent_ids.insert(0, action_id)
        self._recent_ids = self._recent_ids[: self.MAX_RECENT]

        spec.handler()
        return True

    def create_qaction(
        self,
        action_id: str,
        parent: Any,
        *,
        bind_shortcut: bool = True,
        text_override: Optional[str] = None,
    ):
        """Kayıtlı eylemden menü/pencere QAction'ı oluşturur ve kayıt defterine bağlar."""
        from PyQt6.QtGui import QAction, QKeySequence

        spec = self._actions[action_id]
        qa = QAction(text_override or spec.title, parent)
        if bind_shortcut and spec.shortcut:
            qa.setShortcut(QKeySequence(spec.shortcut))
        if spec.tooltip:
            qa.setToolTip(spec.tooltip)
        qa.triggered.connect(lambda _checked=False, aid=action_id: self.trigger(aid))
        self._qactions.setdefault(action_id, []).append(qa)
        return qa

    def create_tool_button(
        self,
        action_id: str,
        *,
        label: Optional[str] = None,
        show_text: bool = False,
        primary: bool = False,
    ):
        """Kayıtlı eylemden Lucide simgeli QToolButton oluşturur."""
        from ui.icons import tool_button

        spec = self._actions[action_id]
        tip = spec.tooltip or spec.title
        if spec.shortcut and spec.shortcut not in tip:
            tip = f"{tip} ({spec.shortcut})"
        btn = tool_button(
            label or spec.title,
            spec.icon_name or "command",
            tip,
            lambda _checked=False, aid=action_id: self.trigger(aid),
            show_text=show_text,
            primary=primary,
        )
        self._buttons.setdefault(action_id, []).append(btn)
        return btn

    def sync_widgets(self, active_scope: str) -> None:
        """Aktif sekmeye göre tüm bağlı QAction ve QToolButton'ların etkin durumunu günceller."""
        for aid, spec in self._actions.items():
            enabled = spec.enabled_for(active_scope)
            for qa in list(self._qactions.get(aid, ())):
                try:
                    qa.setEnabled(enabled)
                except RuntimeError:
                    pass
            for btn in list(self._buttons.get(aid, ())):
                try:
                    btn.setEnabled(enabled)
                except RuntimeError:
                    pass


def iter_scope_names() -> Sequence[str]:
    return ("global", "home", "doc", "sheet", "slide", "pdf", "notes", "denk")
