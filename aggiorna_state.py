"""
aggiorna_state.py — punto di ripresa delle voci A (AGGIORNA) e P (PRIMO UTILIZZO).

Ogni passo completato viene annotato in db_config/aggiorna_state.json insieme
all'impronta dei file indicati dall'utente:
    voce A: nome del file Excel + foglio CONFIG precedente + foglio CONFIG aggiornato
    voce P: nome del file Excel + foglio CONFIG
Se l'utente interrompe e rilancia la stessa voce con i medesimi file, l'impronta
coincide e il programma riprende dal primo passo non completato (per esempio non
cancella di nuovo i riferimenti di pagina già controllati e corretti a mano).
Lo stato viene cancellato quando la voce termina con successo.
"""
from __future__ import annotations

import hashlib
import json
import os
from datetime import datetime
from pathlib import Path

import config as cfg


def state_file() -> Path:
    return Path(cfg.CONFIG_DB_FILE).parent / "aggiorna_state.json"


def _codes(table: dict | None) -> list:
    if not table:
        return []
    return sorted([d.get("doc_id", ""), d.get("category", ""), sorted((d.get("codes") or {}).items())]
                  for d in table.get("docs", []))


def fingerprint(phase: str, excel: Path | str, old: dict | None, new: dict | None) -> str:
    """Impronta dei file della voce: stessa voce + stessi file = stesso valore."""
    data = json.dumps([phase, Path(str(excel)).name.lower(), _codes(old), _codes(new)],
                      ensure_ascii=False, sort_keys=True, default=str)
    return hashlib.sha1(data.encode("utf-8")).hexdigest()


class State:
    """Passi completati e dati da conservare tra un'esecuzione e l'altra."""

    def __init__(self, phase: str, key: str, data: dict | None = None):
        self.phase = phase
        self.key = key
        self.data = data or {"phase": phase, "key": key, "steps": {}, "values": {},
                             "created": datetime.now().isoformat(timespec="seconds")}

    # passi --------------------------------------------------------------
    def done(self, step: str) -> bool:
        return step in self.data["steps"]

    def when(self, step: str) -> str:
        return self.data["steps"].get(step, "")

    def mark(self, step: str, **values) -> None:
        self.data["steps"][step] = datetime.now().isoformat(timespec="seconds")
        self.data["values"].update(values)
        self.save()

    def unmark(self, *steps: str) -> None:
        for s in steps:
            self.data["steps"].pop(s, None)
        self.save()

    def completed(self) -> list[str]:
        return list(self.data["steps"])

    # valori -------------------------------------------------------------
    def get(self, name: str, default=None):
        return self.data["values"].get(name, default)

    def set(self, **values) -> None:
        self.data["values"].update(values)
        self.save()

    # file ---------------------------------------------------------------
    def save(self) -> None:
        p = state_file()
        p.parent.mkdir(parents=True, exist_ok=True)
        self.data["updated"] = datetime.now().isoformat(timespec="seconds")
        tmp = p.with_suffix(".tmp")
        tmp.write_text(json.dumps(self.data, ensure_ascii=False, indent=1, default=str), encoding="utf-8")
        os.replace(tmp, p)

    def clear(self) -> None:
        try:
            state_file().unlink()
        except FileNotFoundError:
            pass


def pending() -> dict | None:
    """Stato dell'ultima voce A/P interrotta (None se non c'è)."""
    try:
        data = json.loads(state_file().read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    return data if isinstance(data, dict) and data.get("key") else None


def find(phase: str, key: str) -> State | None:
    """Stato salvato della stessa voce con gli stessi file, se esiste."""
    data = pending()
    if data and data.get("phase") == phase and data.get("key") == key:
        data.setdefault("steps", {})
        data.setdefault("values", {})
        return State(phase, key, data)
    return None


def start(phase: str, key: str, **values) -> State:
    """Nuovo stato (sostituisce quello di un'altra voce o di altri file)."""
    st = State(phase, key)
    st.data["values"].update(values)
    st.save()
    return st
